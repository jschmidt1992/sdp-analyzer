
"""Structural Design Project Analyzer graphical user interface."""

import multiprocessing as mp
import queue
import threading
import time
import tkinter as tk

from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from config import (
    APP_TITLE,
    WINDOW_SIZE,
    WORKBOOK_SUFFIX,
    GUI_COLUMNS,
    QUEUE_POLL_INTERVAL_MS,
    INVENTORY_BATCH_SIZE,
    INVENTORY_BATCH_DELAY_MS,
    PROCESS_SHUTDOWN_TIMEOUT,
    PROGRESS_HSG_END,
)

from analysis_worker import run_analysis
from workbook_generator import create_design_workbook


class App:

    def __init__(self, root):

        self.root = root

        self.root.title(APP_TITLE)
        self.root.geometry(WINDOW_SIZE)
        self.root.minsize(800, 450)

        self.path = None

        self.rows = []
        self.findings = []
        self.setup = []
        self.issues = []

        # Use Windows-compatible process creation.

        self.context = mp.get_context("spawn")

        self.process = None
        self.result_queue = None
        self.cancel_event = None

        # A local thread receives process messages without
        # blocking the Tkinter event loop.

        self.inbox = None
        self.receiver = None
        self.receiver_stop = None

        self.busy = False
        self.closing = False
        self.cancelling = False

        self.cancel_started = None
        self.analysis_started = None
        self.dead_since = None
        self.terminal_message = None

        self.render_index = 0
        self.render_generation = 0

        self.status = tk.StringVar(
            value="Select a project ZIP to begin."
        )

        self.stage = tk.StringVar(value="Ready")
        self.detail = tk.StringVar(value="")
        self.progress = tk.DoubleVar(value=0)
        self.percent_text = tk.StringVar(value="0%")
        self.elapsed = tk.StringVar(value="Elapsed: 00:00")

        self.create_toolbar()
        self.create_progress_panel()
        self.create_inventory_table()
        self.create_status_bar()

        self.root.protocol(
            "WM_DELETE_WINDOW",
            self.on_close,
        )

        self.set_busy(False)

    # ========================================================
    # TOOLBAR
    # ========================================================

    def create_toolbar(self):

        top = ttk.Frame(
            self.root,
            padding=12,
        )

        top.pack(fill="x")

        self.label = ttk.Label(
            top,
            text="No project selected",
        )

        self.label.pack(
            side="left",
            fill="x",
            expand=True,
        )

        self.select_btn = ttk.Button(
            top,
            text="Select ZIP",
            command=self.select,
        )

        self.select_btn.pack(
            side="left",
            padx=5,
        )

        self.scan_btn = ttk.Button(
            top,
            text="Analyze Project",
            command=self.scan,
        )

        self.scan_btn.pack(
            side="left",
            padx=5,
        )

        self.export_btn = ttk.Button(
            top,
            text="Export Excel",
            command=self.export,
        )

        self.export_btn.pack(
            side="left",
            padx=5,
        )

        self.cancel_btn = ttk.Button(
            top,
            text="Cancel Analysis",
            command=self.cancel_analysis,
            state="disabled",
        )

        self.cancel_btn.pack(
            side="left",
            padx=5,
        )

    # ========================================================
    # ANALYSIS PROGRESS PANEL
    # ========================================================

    def create_progress_panel(self):

        panel = ttk.LabelFrame(
            self.root,
            text="Analysis Progress",
            padding=12,
        )

        panel.pack(
            fill="x",
            padx=12,
            pady=(0, 8),
        )

        heading = ttk.Frame(panel)
        heading.pack(fill="x")

        ttk.Label(
            heading,
            textvariable=self.stage,
            font=("Segoe UI", 10, "bold"),
        ).pack(side="left")

        ttk.Label(
            heading,
            textvariable=self.elapsed,
        ).pack(side="right")

        progress_row = ttk.Frame(panel)

        progress_row.pack(
            fill="x",
            pady=(8, 4),
        )

        self.progress_bar = ttk.Progressbar(
            progress_row,
            orient="horizontal",
            mode="determinate",
            maximum=100,
            variable=self.progress,
        )

        self.progress_bar.pack(
            side="left",
            fill="x",
            expand=True,
        )

        ttk.Label(
            progress_row,
            textvariable=self.percent_text,
            width=7,
            anchor="e",
        ).pack(side="right")

        self.activity_bar = ttk.Progressbar(
            panel,
            orient="horizontal",
            mode="indeterminate",
        )

        self.detail_label = ttk.Label(
            panel,
            textvariable=self.detail,
            wraplength=1050,
        )

        self.detail_label.pack(
            fill="x",
            pady=(3, 0),
        )

        panel.bind(
            "<Configure>",
            lambda event: self.detail_label.configure(
                wraplength=max(200, event.width - 30)
            ),
        )

    # ========================================================
    # DOCUMENT INVENTORY TABLE
    # ========================================================

    def create_inventory_table(self):

        frame = ttk.Frame(
            self.root,
            padding=(12, 0, 12, 12),
        )

        frame.pack(
            fill="both",
            expand=True,
        )

        self.tree = ttk.Treeview(
            frame,
            columns=GUI_COLUMNS,
            show="headings",
        )

        for column in GUI_COLUMNS:

            self.tree.heading(
                column,
                text=column,
            )

            self.tree.column(
                column,
                width=(
                    155
                    if column != "Filename"
                    else 260
                ),
                minwidth=95,
            )

        vertical_scrollbar = ttk.Scrollbar(
            frame,
            orient="vertical",
            command=self.tree.yview,
        )

        horizontal_scrollbar = ttk.Scrollbar(
            frame,
            orient="horizontal",
            command=self.tree.xview,
        )

        self.tree.configure(
            yscrollcommand=vertical_scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set,
        )

        vertical_scrollbar.pack(
            side="right",
            fill="y",
        )

        horizontal_scrollbar.pack(
            side="bottom",
            fill="x",
        )

        self.tree.pack(
            fill="both",
            expand=True,
        )

    # ========================================================
    # STATUS BAR
    # ========================================================

    def create_status_bar(self):

        ttk.Label(
            self.root,
            textvariable=self.status,
            padding=8,
        ).pack(fill="x")

    # ========================================================
    # INTERFACE UTILITIES
    # ========================================================

    def clear_inventory(self):

        self.tree.delete(
            *self.tree.get_children()
        )

    def reset_analysis(self):

        self.render_generation += 1

        self.rows = []
        self.findings = []
        self.setup = []
        self.issues = []

        self.render_index = 0

        self.clear_inventory()

    
    def set_busy(self, busy):

        self.busy = busy

        state = "disabled" if busy else "normal"

        self.select_btn.configure(state=state)

        self.scan_btn.configure(
            state=(
                "normal"
                if not busy and self.path
                else "disabled"
            )
        )

        self.export_btn.configure(
            state=(
                "normal"
                if not busy and self.rows
                else "disabled"
            )
        )

        self.cancel_btn.configure(
            state="normal" if busy else "disabled"
        )

        if busy:

            # Display the animated activity indicator.
            self.activity_bar.pack(
                fill="x",
                pady=(3, 5),
                before=self.detail_label,
            )

            self.activity_bar.start(15)

        else:

            # Stop and hide the activity indicator.
            self.activity_bar.stop()
            self.activity_bar.configure(value=0)
            self.activity_bar.pack_forget()

    def update_progress(
        self,
        percent,
        stage=None,
        detail=None,
    ):

        percent = max(
            0,
            min(100, float(percent)),
        )

        self.progress.set(percent)

        self.percent_text.set(
            f"{int(percent)}%"
        )

        if stage is not None:
            self.stage.set(stage)

        if detail is not None:
            self.detail.set(detail)

    def update_elapsed(self):

        if self.analysis_started is None:
            return

        seconds = int(
            time.monotonic()
            - self.analysis_started
        )

        hours, remainder = divmod(seconds, 3600)
        minutes, seconds = divmod(remainder, 60)

        if hours:

            display = (
                f"{hours:02d}:"
                f"{minutes:02d}:"
                f"{seconds:02d}"
            )

        else:

            display = f"{minutes:02d}:{seconds:02d}"

        self.elapsed.set(
            f"Elapsed: {display}"
        )

    # ========================================================
    # SELECT PROJECT ZIP
    # ========================================================

    def select(self):

        if self.busy:
            return

        path = filedialog.askopenfilename(
            filetypes=[
                ("ZIP archives", "*.zip"),
            ],
        )

        if not path:
            return

        self.path = Path(path)

        self.reset_analysis()

        self.label.configure(
            text=str(self.path)
        )

        self.update_progress(
            0,
            "Ready",
            "Select Analyze Project to begin.",
        )

        self.elapsed.set("Elapsed: 00:00")

        self.status.set(
            "Ready to analyze."
        )

        self.set_busy(False)

    # ========================================================
    # PROCESS MESSAGE RECEIVER
    # ========================================================

    @staticmethod
    def receive_messages(
        process_queue,
        inbox,
        stop_event,
    ):
        """
        Transfer process messages to a local thread-safe queue.

        This thread never calls Tkinter.
        """

        try:

            while not stop_event.is_set():

                try:

                    message = process_queue.get(
                        timeout=0.1
                    )

                except queue.Empty:

                    continue

                except (EOFError, OSError, ValueError):

                    break

                inbox.put(message)

                if message.get("type") in (
                    "complete",
                    "cancelled",
                    "error",
                ):

                    break

        finally:

            try:
                process_queue.close()
            except (OSError, ValueError):
                pass

    # ========================================================
    # START ANALYSIS
    # ========================================================

    def scan(self):

        if self.busy:
            return

        if not self.path:

            messagebox.showwarning(
                "Select ZIP",
                "Select a project ZIP first.",
            )

            return

        self.reset_analysis()

        self.cancelling = False
        self.cancel_started = None
        self.dead_since = None
        self.terminal_message = None

        self.analysis_started = time.monotonic()

        self.elapsed.set("Elapsed: 00:00")

        self.update_progress(
            0,
            "Initializing analysis",
            "Starting background process...",
        )

        self.status.set(
            "Analysis in progress."
        )

        self.set_busy(True)

        try:

            self.result_queue = self.context.Queue()

            self.cancel_event = self.context.Event()

            self.inbox = queue.Queue()

            self.receiver_stop = threading.Event()

            self.process = self.context.Process(
                target=run_analysis,
                args=(
                    str(self.path),
                    self.result_queue,
                    self.cancel_event,
                ),
                daemon=True,
            )

            self.process.start()

            self.receiver = threading.Thread(
                target=self.receive_messages,
                args=(
                    self.result_queue,
                    self.inbox,
                    self.receiver_stop,
                ),
                daemon=True,
            )

            self.receiver.start()

        except Exception as exc:

            if (
                self.process is not None
                and self.process.pid is not None
                and self.process.is_alive()
            ):

                self.process.terminate()

                self.terminal_message = {
                    "type": "error",
                    "message": str(exc),
                }

                self.root.after(
                    QUEUE_POLL_INTERVAL_MS,
                    self.poll_analysis,
                )

            else:

                self.cleanup_worker()
                self.finish_error(str(exc))

            return

        self.root.after(
            QUEUE_POLL_INTERVAL_MS,
            self.poll_analysis,
        )

    # ========================================================
    # POLL PROCESS MESSAGES
    # ========================================================

    def poll_analysis(self):

        if self.process is None:
            return

        self.update_elapsed()

        # Receive only a bounded number of messages per poll.

        if self.inbox is not None:

            for _ in range(100):

                try:

                    message = self.inbox.get_nowait()

                except queue.Empty:

                    break

                message_type = message.get("type")

                if message_type == "progress":

                    if not self.cancelling:

                        self.update_progress(
                            message["percent"],
                            message["stage"],
                            message["detail"],
                        )

                elif message_type in (
                    "complete",
                    "cancelled",
                    "error",
                ):

                    self.terminal_message = message

        alive = self.process.is_alive()

        # Cooperative cancellation with forced termination
        # if the worker cannot respond promptly.

        if self.cancelling and alive:

            elapsed = (
                time.monotonic()
                - self.cancel_started
            )

            if elapsed >= PROCESS_SHUTDOWN_TIMEOUT * 2:

                self.process.kill()

            elif elapsed >= PROCESS_SHUTDOWN_TIMEOUT:

                self.process.terminate()

        if not alive:

            if self.dead_since is None:

                self.dead_since = time.monotonic()

            # Give the receiver time to deliver the last message.

            receiver_finished = (
                self.receiver is None
                or not self.receiver.is_alive()
            )

            receiver_grace_expired = (
                time.monotonic() - self.dead_since >= 2
            )

            if (
                self.terminal_message is not None
                or receiver_finished
                or (
                    self.cancelling
                    and receiver_grace_expired
                )
            ):

                # When the receiver has exited, any final
                # message is already in the local inbox.
                # Drain it before deciding the result.

                if self.inbox is not None:

                    while True:

                        try:

                            message = self.inbox.get_nowait()

                        except queue.Empty:

                            break

                        if message.get("type") in (
                            "complete",
                            "cancelled",
                            "error",
                        ):

                            self.terminal_message = message

                exit_code = self.process.exitcode

                result = self.terminal_message

                cancelled = self.cancelling

                self.cleanup_worker()

                if self.closing:

                    self.root.destroy()
                    return

                if cancelled:

                    self.finish_cancelled()

                elif result is None:

                    self.finish_error(
                        "The analysis process exited without "
                        f"returning results. Exit code: {exit_code}"
                    )

                elif result["type"] == "complete":

                    self.finish_analysis(result)

                elif result["type"] == "cancelled":

                    self.finish_cancelled()

                else:

                    self.finish_error(
                        result.get(
                            "message",
                            "Unknown analysis error.",
                        )
                    )

                return

        self.root.after(
            QUEUE_POLL_INTERVAL_MS,
            self.poll_analysis,
        )

    # ========================================================
    # CANCEL ANALYSIS
    # ========================================================

    def cancel_analysis(self):

        if not self.busy or self.cancelling:
            return

        self.cancelling = True

        self.cancel_started = time.monotonic()

        self.cancel_btn.configure(state="disabled")

        self.stage.set(
            "Cancelling analysis..."
        )

        self.detail.set(
            "Stopping the background operation."
        )

        if self.process is not None:

            if self.cancel_event is not None:

                self.cancel_event.set()

        else:

            # Analysis results are currently being rendered.

            self.finish_cancelled()

    # ========================================================
    # WORKER CLEANUP
    # ========================================================

    def cleanup_worker(self):

        if self.receiver_stop is not None:

            self.receiver_stop.set()

        if self.process is not None:

            if self.process.pid is not None:

                if not self.process.is_alive():

                    self.process.join(timeout=0)

            try:
                self.process.close()
            except (ValueError, OSError):
                pass

        # The receiving thread normally closes the process
        # queue itself. If startup failed before that thread
        # started, close it here.

        if (
            self.receiver is None
            and self.result_queue is not None
        ):

            try:
                self.result_queue.close()
            except (OSError, ValueError):
                pass

        self.process = None
        self.result_queue = None
        self.cancel_event = None
        self.receiver = None
        self.receiver_stop = None
        self.inbox = None

        self.dead_since = None
        self.terminal_message = None

    # ========================================================
    # FINISH ANALYSIS
    # ========================================================

    def finish_analysis(self, result):

        self.rows = result.get("rows", [])
        self.findings = result.get("findings", [])
        self.setup = result.get("setup", [])
        self.issues = result.get("issues", [])

        self.render_index = 0

        self.update_progress(
            PROGRESS_HSG_END,
            "Populating document inventory",
            f"Loading {len(self.rows)} documents...",
        )

        self.render_generation += 1

        generation = self.render_generation

        self.populate_inventory_batch(generation)

    # ========================================================
    # BATCHED INVENTORY POPULATION
    # ========================================================

    def populate_inventory_batch(self, generation):

        if generation != self.render_generation:
            return

        if self.cancelling or self.closing:
            return

        self.update_elapsed()

        total = len(self.rows)

        end = min(
            self.render_index + INVENTORY_BATCH_SIZE,
            total,
        )

        for row in self.rows[self.render_index:end]:

            self.tree.insert(
                "",
                "end",
                values=[
                    row.get(column, "")
                    for column in GUI_COLUMNS
                ],
            )

        self.render_index = end

        fraction = end / max(1, total)

        percent = (
            PROGRESS_HSG_END
            + fraction * (100 - PROGRESS_HSG_END)
        )

        self.update_progress(
            percent,
            "Populating document inventory",
            f"Loaded {end}/{total} documents.",
        )

        if end < total:

            self.root.after(
                INVENTORY_BATCH_DELAY_MS,
                lambda: self.populate_inventory_batch(
                    generation
                ),
            )

            return

        self.complete_analysis()

    # ========================================================
    # SUCCESSFUL COMPLETION
    # ========================================================

    def complete_analysis(self):

        self.update_elapsed()

        self.update_progress(
            100,
            "Analysis complete",
            f"{len(self.rows)} documents analyzed. "
            "Review extracted information before use.",
        )

        self.status.set(
            f"{len(self.rows)} files; "
            f"{len(self.setup)} setup candidates; "
            f"{len(self.findings)} secondary findings; "
            f"{len(self.issues)} review warnings."
        )

        self.cancelling = False

        self.set_busy(False)

    # ========================================================
    # CANCELLED COMPLETION
    # ========================================================

    def finish_cancelled(self):

        self.update_elapsed()

        self.reset_analysis()

        self.cancelling = False

        self.update_progress(
            0,
            "Analysis cancelled",
            "Partial analysis results were discarded.",
        )

        self.status.set(
            "Analysis cancelled. Ready to try again."
        )

        self.set_busy(False)

    # ========================================================
    # ERROR COMPLETION
    # ========================================================

    def finish_error(self, error):

        self.update_elapsed()

        self.reset_analysis()

        self.cancelling = False

        self.update_progress(
            0,
            "Analysis failed",
            error,
        )

        self.status.set(
            "Analysis failed."
        )

        self.set_busy(False)

        messagebox.showerror(
            "Analysis error",
            error,
        )

    # ========================================================
    # EXPORT EXCEL WORKBOOK
    # ========================================================

    def export(self):

        if self.busy:
            return

        if not self.rows:

            messagebox.showwarning(
                "No inventory",
                "Analyze a ZIP first.",
            )

            return

        output = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=(
                self.path.stem
                + WORKBOOK_SUFFIX
            ),
            filetypes=[
                ("Excel workbook", "*.xlsx"),
            ],
        )

        if not output:
            return

        try:

            create_design_workbook(
                self.rows,
                output,
                self.path.name,
                self.findings,
                self.issues,
                self.setup,
            )

            self.status.set(
                "Exported: " + output
            )

            messagebox.showinfo(
                "Export complete",
                output,
            )

        except Exception as exc:

            messagebox.showerror(
                "Export error",
                str(exc),
            )

    # ========================================================
    # APPLICATION SHUTDOWN
    # ========================================================

    def on_close(self):

        if self.closing:
            return

        if self.busy:

            confirmed = messagebox.askyesno(
                "Close application",
                "An analysis is currently running. "
                "Cancel the analysis and exit?",
            )

            if not confirmed:
                return

        self.closing = True

        if self.process is not None:

            self.cancel_analysis()

        else:

            self.render_generation += 1

            self.activity_bar.stop()

            self.root.destroy()
