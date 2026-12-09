
"""Structural Design Project Analyzer graphical user interface."""

import threading
import tkinter as tk

from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from config import (
    APP_TITLE,
    WINDOW_SIZE,
    WORKBOOK_SUFFIX,
    GUI_COLUMNS,
)

from zip_processor import analyze_zip
from hsg_extractor import extract_hsg
from workbook_generator import create_design_workbook


class App:

    def __init__(self, root):

        self.root = root

        self.root.title(APP_TITLE)
        self.root.geometry(WINDOW_SIZE)

        self.path = None

        self.rows = []
        self.findings = []
        self.setup = []
        self.issues = []

        self.status = tk.StringVar(
            value="Select a project ZIP to begin."
        )

        self.create_toolbar()
        self.create_inventory_table()
        self.create_status_bar()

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

        self.rows = []
        self.findings = []
        self.setup = []
        self.issues = []

        self.clear_inventory()

    def set_busy(self, busy):

        state = "disabled" if busy else "normal"

        self.select_btn.configure(state=state)
        self.scan_btn.configure(state=state)
        self.export_btn.configure(state=state)

    def populate_inventory(self):

        self.clear_inventory()

        for row in self.rows:

            self.tree.insert(
                "",
                "end",
                values=[
                    row[column]
                    for column in GUI_COLUMNS
                ],
            )

    # ========================================================
    # SELECT PROJECT ZIP
    # ========================================================

    def select(self):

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

        self.status.set(
            "Ready to analyze."
        )

    # ========================================================
    # ANALYZE PROJECT
    # ========================================================

    def scan(self):

        if not self.path:

            messagebox.showwarning(
                "Select ZIP",
                "Select a project ZIP first.",
            )

            return

        self.reset_analysis()

        self.set_busy(True)

        self.status.set(
            "Scanning archive and checking duplicates..."
        )

        # Capture the selected project path for this analysis.

        project_path = self.path

        def worker():

            try:

                # Step 1: Generate the document inventory.

                rows = analyze_zip(project_path)

                # Step 2: Extract HSG information.

                findings, issues, setup = extract_hsg(
                    project_path,
                    rows,
                )

                # Step 3: Return results to the interface.

                self.root.after(
                    0,
                    lambda: self.finish(
                        rows,
                        None,
                        findings,
                        issues,
                        setup,
                    ),
                )

            except Exception as exc:

                message = str(exc)

                self.root.after(
                    0,
                    lambda msg=message: self.finish(
                        None,
                        msg,
                    ),
                )

        threading.Thread(
            target=worker,
            daemon=True,
        ).start()

    # ========================================================
    # FINISH PROJECT ANALYSIS
    # ========================================================

    def finish(
        self,
        rows,
        error,
        findings=None,
        issues=None,
        setup=None,
    ):

        self.set_busy(False)

        if error:

            self.status.set(
                "Analysis failed."
            )

            messagebox.showerror(
                "Analysis error",
                error,
            )

            return

        self.rows = rows or []
        self.findings = findings or []
        self.setup = setup or []
        self.issues = issues or []

        self.populate_inventory()

        self.status.set(
            f"{len(self.rows)} files; "
            f"{len(self.setup)} setup candidates; "
            f"{len(self.findings)} secondary findings. "
            "Review required."
        )

    # ========================================================
    # EXPORT EXCEL WORKBOOK
    # ========================================================

    def export(self):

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
