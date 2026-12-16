"""Tkinter interface for mixed document imports and background analysis."""

import multiprocessing as mp
import os
from pathlib import Path
import queue
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from config import (APP_TITLE, WINDOW_SIZE, WORKBOOK_SUFFIX, GUI_COLUMNS,
                    QUEUE_POLL_INTERVAL_MS, INVENTORY_BATCH_SIZE,
                    INVENTORY_BATCH_DELAY_MS, PROCESS_SHUTDOWN_TIMEOUT, PROGRESS_HSG_END)
from analysis_worker import run_analysis
from document_source import normalize_sources
from primary_document import primary_document_type, MIXED_WARNING
from project_naming import suggest_project_name, safe_filename_component, is_generated_workbook
from workbook_generator import create_design_workbook


class App:
    def __init__(self, root):
        self.root = root
        root.title(APP_TITLE)
        root.geometry(WINDOW_SIZE)
        root.minsize(850, 550)
        root.protocol('WM_DELETE_WINDOW', self.on_close)

        self.sources = []
        self.excluded_ids = set()
        self.rows, self.findings, self.setup, self.issues = [], [], [], []
        self.auto_project_name = ''
        self.project_name = tk.StringVar(value='')
        self.source_summary = tk.StringVar(value='0 sources selected')
        self.status = tk.StringVar(value='Add a ZIP, individual files or a project folder.')
        self.stage = tk.StringVar(value='Ready')
        self.detail = tk.StringVar(value='')
        self.progress = tk.DoubleVar(value=0)
        self.percent_text = tk.StringVar(value='0%')
        self.elapsed = tk.StringVar(value='Elapsed: 00:00')

        self.context = mp.get_context('spawn')
        self.process = None
        self.cancel_event = None
        self.receiver = None
        self.inbox = None
        self.receiver_done = False
        self.terminal_message = None
        self.busy = False
        self.closing = False
        self.cancelling = False
        self.cancel_started = None
        self.analysis_started = None
        self.dead_since = None
        self.render_index = 0
        self.render_generation = 0

        self.create_toolbar()
        self.create_sources_panel()
        self.create_progress_panel()
        self.create_inventory_table()
        ttk.Label(root, textvariable=self.status, padding=8).pack(fill='x')
        self.root.update_idletasks()
        self.root.minsize(max(850, self.toolbar.winfo_reqwidth()), 550)
        self.set_busy(False)
        self.project_name.trace_add('write', lambda *_: self.update_buttons())

    def create_toolbar(self):
        toolbar = self.toolbar = ttk.Frame(self.root, padding=(12, 10))
        toolbar.pack(fill='x')
        self.zip_btn = ttk.Button(toolbar, text='Select ZIP', command=self.select_zip)
        self.files_btn = ttk.Button(toolbar, text='Select Files', command=self.select_files)
        self.folder_btn = ttk.Button(toolbar, text='Select Folder', command=self.select_folder)
        self.remove_btn = ttk.Button(toolbar, text='Remove Selected', command=self.remove_selected_sources)
        self.clear_btn = ttk.Button(toolbar, text='Clear Project', command=self.clear_project)
        self.scan_btn = ttk.Button(toolbar, text='Analyze Project', command=self.scan)
        self.export_btn = ttk.Button(toolbar, text='Export Excel', command=self.export)
        self.cancel_btn = ttk.Button(toolbar, text='Cancel Analysis', command=self.cancel_analysis)
        self.import_buttons = (self.zip_btn, self.files_btn, self.folder_btn)
        for button in (*self.import_buttons, self.remove_btn, self.clear_btn):
            button.pack(side='left', padx=(0, 5))
        for button in (self.cancel_btn, self.export_btn, self.scan_btn):
            button.pack(side='right', padx=(5, 0))

    def create_sources_panel(self):
        panel = ttk.LabelFrame(self.root, text='Project Sources', padding=8)
        panel.pack(fill='x', padx=12, pady=(0, 8))
        top = ttk.Frame(panel)
        top.pack(fill='x', pady=(0, 6))
        ttk.Label(top, text='Project number / name:').pack(side='left')
        self.project_entry = ttk.Entry(top, textvariable=self.project_name, width=30)
        self.project_entry.pack(side='left', padx=(6, 12))
        ttk.Label(top, textvariable=self.source_summary).pack(side='left')
        ttk.Label(top, text='Ctrl / Shift to select multiple sources').pack(side='right')

        frame = ttk.Frame(panel)
        frame.pack(fill='x')
        self.source_tree = ttk.Treeview(frame, columns=('Kind', 'Path'),
                                       show='headings', selectmode='extended', height=4)
        self.source_tree.heading('Kind', text='Source type')
        self.source_tree.heading('Path', text='Selected path')
        self.source_tree.column('Kind', width=110, minwidth=80, stretch=False)
        self.source_tree.column('Path', width=1000, minwidth=300)
        scroll = ttk.Scrollbar(frame, orient='vertical', command=self.source_tree.yview)
        self.source_tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right', fill='y')
        horizontal = ttk.Scrollbar(frame, orient='horizontal', command=self.source_tree.xview)
        self.source_tree.configure(xscrollcommand=horizontal.set)
        horizontal.pack(side='bottom', fill='x')
        self.source_tree.pack(fill='both', expand=True)
        self.source_tree.bind('<<TreeviewSelect>>', lambda event: self.update_buttons())
        self.source_tree.bind('<Delete>', lambda event: self.remove_selected_sources())

    def create_progress_panel(self):
        panel = ttk.LabelFrame(self.root, text='Analysis Progress', padding=10)
        panel.pack(fill='x', padx=12, pady=(0, 8))
        heading = ttk.Frame(panel)
        heading.pack(fill='x')
        ttk.Label(heading, textvariable=self.stage, font=('Segoe UI', 10, 'bold')).pack(side='left')
        ttk.Label(heading, textvariable=self.elapsed).pack(side='right')
        progress_row = ttk.Frame(panel)
        progress_row.pack(fill='x', pady=(6, 4))
        self.progress_bar = ttk.Progressbar(progress_row, mode='determinate',
                                             maximum=100, variable=self.progress)
        self.progress_bar.pack(side='left', fill='x', expand=True)
        ttk.Label(progress_row, textvariable=self.percent_text, width=7,
                  anchor='e').pack(side='right')
        # Only show the ping-pong bar while work is active.
        self.activity_bar = ttk.Progressbar(panel, mode='indeterminate')
        self.detail_label = ttk.Label(panel, textvariable=self.detail, wraplength=1050)
        self.detail_label.pack(fill='x', pady=(3, 0))
        panel.bind('<Configure>', lambda event: self.detail_label.configure(
            wraplength=max(200, event.width - 30)))

    def create_inventory_table(self):
        panel = ttk.LabelFrame(self.root, text='Document Inventory', padding=8)
        panel.pack(fill='both', expand=True, padx=12, pady=(0, 4))
        actions = ttk.Frame(panel)
        actions.pack(fill='x', pady=(0, 6))
        self.exclude_btn = ttk.Button(actions, text='Exclude Selected Documents',
                                      command=self.exclude_selected_documents)
        self.restore_btn = ttk.Button(actions, text='Restore Excluded', command=self.restore_excluded)
        self.exclude_btn.pack(side='left', padx=(0, 5))
        self.restore_btn.pack(side='left')
        ttk.Label(actions, text='Excluding a document requires reanalysis.').pack(side='left', padx=10)
        frame = ttk.Frame(panel)
        frame.pack(fill='both', expand=True)
        self.tree = ttk.Treeview(frame, columns=GUI_COLUMNS, show='headings', selectmode='extended')
        for column in GUI_COLUMNS:
            self.tree.heading(column, text=column)
            width = {'Filename': 260, 'Source Location': 420, 'Source Type': 110}.get(column, 155)
            self.tree.column(column, width=width, minwidth=95, stretch=False)
        sy = ttk.Scrollbar(frame, orient='vertical', command=self.tree.yview)
        sx = ttk.Scrollbar(frame, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sy.pack(side='right', fill='y')
        sx.pack(side='bottom', fill='x')
        self.tree.pack(fill='both', expand=True)
        self.tree.bind('<<TreeviewSelect>>', lambda event: self.update_buttons())
        self.tree.bind('<Delete>', lambda event: self.exclude_selected_documents())

    def update_buttons(self):
        idle = not self.busy and not self.closing
        state = 'normal' if idle else 'disabled'
        for button in self.import_buttons:
            button.configure(state=state)
        self.project_entry.configure(state=state)
        for button, enabled in (
            (self.remove_btn, idle and bool(self.source_tree.selection())),
            (self.clear_btn, idle and bool(self.sources or self.excluded_ids or self.project_name.get())),
            (self.scan_btn, idle and bool(self.sources)),
            (self.export_btn, idle and bool(self.rows)),
            (self.exclude_btn, idle and bool(self.rows) and bool(self.tree.selection())),
            (self.restore_btn, idle and bool(self.excluded_ids)),
            (self.cancel_btn, self.busy and not self.cancelling and not self.closing),
        ):
            button.configure(state='normal' if enabled else 'disabled')

    def set_busy(self, busy):
        self.busy = busy
        self.update_buttons()
        if busy:
            self.activity_bar.pack(fill='x', pady=(3, 5), before=self.detail_label)
            self.activity_bar.start(15)
        else:
            self.activity_bar.stop()
            self.activity_bar.configure(value=0)
            self.activity_bar.pack_forget()

    def update_progress(self, percent, stage=None, detail=None):
        percent = max(0, min(100, float(percent)))
        self.progress.set(percent)
        self.percent_text.set(f'{int(percent)}%')
        if stage is not None:
            self.stage.set(stage)
        if detail is not None:
            self.detail.set(detail)

    def update_elapsed(self):
        if self.analysis_started is None:
            return
        seconds = int(time.monotonic() - self.analysis_started)
        hours, remainder = divmod(seconds, 3600)
        minutes, seconds = divmod(remainder, 60)
        display = f'{hours:02d}:{minutes:02d}:{seconds:02d}' if hours else f'{minutes:02d}:{seconds:02d}'
        self.elapsed.set(f'Elapsed: {display}')

    def clear_inventory(self):
        children = self.tree.get_children()
        if children:
            self.tree.delete(*children)

    def reset_analysis(self):
        self.render_generation += 1
        self.rows, self.findings, self.setup, self.issues = [], [], [], []
        self.render_index = 0
        self.clear_inventory()

    def refresh_sources(self):
        children = self.source_tree.get_children()
        if children:
            self.source_tree.delete(*children)
        names = {'zip': 'ZIP archive', 'file': 'File', 'folder': 'Folder'}
        for index, source in enumerate(self.sources):
            self.source_tree.insert('', 'end', iid=str(index),
                                    values=(names[source['kind']], source['path']))
        self.source_summary.set(f'{len(self.sources)} sources selected | {len(self.excluded_ids)} excluded')

    def update_project_suggestion(self, rows=()):
        current = self.project_name.get().strip()
        suggested = suggest_project_name(self.sources, rows, self.setup)
        # Never overwrite a manually supplied project number/name.
        if not current or current == self.auto_project_name:
            self.project_name.set(suggested)
            self.auto_project_name = suggested

    def invalidate_results(self, detail='Sources changed. Select Analyze Project to continue.'):
        self.reset_analysis()
        self.refresh_sources()
        self.update_project_suggestion()
        self.analysis_started = None
        self.elapsed.set('Elapsed: 00:00')
        self.update_progress(0, 'Ready', detail)
        self.status.set(detail)
        self.set_busy(False)

    def add_sources(self, new_sources):
        if self.busy or not new_sources:
            return
        try:
            combined = normalize_sources(self.sources + list(new_sources))
        except (OSError, ValueError) as exc:
            messagebox.showerror('Import error', str(exc))
            return
        if combined == self.sources:
            self.status.set('The selected sources are already included.')
            return
        self.sources = combined
        self.invalidate_results()

    def select_zip(self):
        if self.busy:
            return
        paths = filedialog.askopenfilenames(filetypes=[('ZIP archives', '*.zip')])
        self.add_sources([{'kind': 'zip', 'path': path} for path in paths])

    def select_files(self):
        if self.busy:
            return
        paths = filedialog.askopenfilenames(filetypes=[
            ('All files', '*.*'), ('Excel workbooks', ('*.xlsx', '*.xlsm')),
            ('PDF documents', '*.pdf'), ('ZIP archives', '*.zip'),
        ])
        self.add_sources([{'kind': 'file', 'path': path} for path in paths])

    def select_folder(self):
        if self.busy:
            return
        path = filedialog.askdirectory(mustexist=True)
        if path:
            self.add_sources([{'kind': 'folder', 'path': path}])

    def remove_selected_sources(self):
        if self.busy:
            return
        selected = {int(index) for index in self.source_tree.selection()}
        if not selected:
            return
        self.sources = [source for index, source in enumerate(self.sources) if index not in selected]
        # Exclusions are cleared when all sources are removed; otherwise retained.
        if not self.sources:
            self.excluded_ids.clear()
        self.invalidate_results('Selected sources removed. Reanalyze remaining sources.')

    def clear_project(self):
        if self.busy:
            return
        self.sources = []
        self.excluded_ids.clear()
        self.project_name.set('')
        self.auto_project_name = ''
        self.invalidate_results('Add a ZIP, individual files or a project folder.')

    def exclude_selected_documents(self):
        if self.busy or not self.rows:
            return
        ids = {self.rows[int(index)]['_source_id'] for index in self.tree.selection()
               if self.rows[int(index)].get('_source_id')}
        if not ids:
            return
        self.excluded_ids.update(ids)
        self.invalidate_results(f'{len(ids)} documents excluded. Reanalyze to refresh results and primary document findings.')

    def restore_excluded(self):
        if self.busy or not self.excluded_ids:
            return
        self.excluded_ids.clear()
        self.invalidate_results('Exclusions cleared. Reanalyze to restore documents.')

    @staticmethod
    def receive_messages(connection, inbox):
        """Receive potentially large results off the Tkinter thread."""
        try:
            while True:
                message = connection.recv()
                inbox.put(message)
                if message.get('type') in ('complete', 'cancelled', 'error'):
                    break
        except (EOFError, OSError, ValueError):
            pass
        finally:
            connection.close()
            inbox.put({'type': 'receiver_done'})

    def scan(self):
        if self.busy:
            return
        if not self.sources:
            messagebox.showwarning('No sources', 'Select at least one document source first.')
            return
        self.reset_analysis()
        self.cancelling = False
        self.cancel_started = None
        self.dead_since = None
        self.terminal_message = None
        self.receiver_done = False
        self.analysis_started = time.monotonic()
        self.elapsed.set('Elapsed: 00:00')
        self.update_progress(0, 'Initializing analysis', 'Starting background process...')
        self.status.set('Analysis in progress.')
        self.set_busy(True)
        receive_conn = send_conn = None
        try:
            receive_conn, send_conn = self.context.Pipe(duplex=False)
            self.cancel_event = self.context.Event()
            self.inbox = queue.Queue()
            self.process = self.context.Process(
                target=run_analysis,
                args=(list(self.sources), send_conn, self.cancel_event, tuple(self.excluded_ids)),
                daemon=True,
            )
            self.process.start()
            # Critical: only the child keeps a writer; a killed child causes EOF.
            send_conn.close()
            send_conn = None
            self.receiver = threading.Thread(target=self.receive_messages,
                                             args=(receive_conn, self.inbox), daemon=True)
            self.receiver.start()
            receive_conn = None  # Receiver owns the connection now.
        except Exception as exc:
            for connection in (receive_conn, send_conn):
                if connection is not None:
                    connection.close()
            self.terminal_message = {'type': 'error', 'message': str(exc)}
            self.receiver_done = True
            if self.process is not None and self.process.pid is not None and self.process.is_alive():
                self.process.terminate()
                self.root.after(QUEUE_POLL_INTERVAL_MS, self.poll_analysis)
            else:
                self.cleanup_worker()
                self.finish_error(str(exc))
            return
        self.root.after(QUEUE_POLL_INTERVAL_MS, self.poll_analysis)

    def drain_messages(self):
        if self.inbox is None:
            return
        for _ in range(100):
            try:
                message = self.inbox.get_nowait()
            except queue.Empty:
                break
            kind = message.get('type')
            if kind == 'progress' and not self.cancelling:
                self.update_progress(message['percent'], message['stage'], message['detail'])
            elif kind == 'receiver_done':
                self.receiver_done = True
            elif kind in ('complete', 'cancelled', 'error'):
                self.terminal_message = message

    def poll_analysis(self):
        if self.process is None:
            return
        self.update_elapsed()
        self.drain_messages()
        alive = self.process.is_alive()
        if self.cancelling and alive:
            elapsed = time.monotonic() - self.cancel_started
            if elapsed >= PROCESS_SHUTDOWN_TIMEOUT * 2:
                self.process.kill()
            elif elapsed >= PROCESS_SHUTDOWN_TIMEOUT:
                self.process.terminate()
        if not alive:
            if self.dead_since is None:
                self.dead_since = time.monotonic()
            # Drain messages already in flight; no GUI-thread blocking joins.
            self.drain_messages()
            if (self.receiver_done or self.terminal_message is not None
                    or (self.cancelling and time.monotonic() - self.dead_since >= 2)):
                result = self.terminal_message
                exit_code = self.process.exitcode
                cancelled = self.cancelling
                self.cleanup_worker()
                if self.closing:
                    self.root.destroy()
                elif cancelled or (result and result['type'] == 'cancelled'):
                    self.finish_cancelled()
                elif result is None:
                    self.finish_error(f'Analysis worker exited without results (exit code {exit_code}).')
                elif result['type'] == 'complete' and exit_code == 0:
                    self.finish_analysis(result)
                else:
                    self.finish_error(result.get('message', f'Worker exited with code {exit_code}.'))
                return
        self.root.after(QUEUE_POLL_INTERVAL_MS, self.poll_analysis)

    def cleanup_worker(self):
        if self.process is not None:
            if self.process.pid is not None and not self.process.is_alive():
                self.process.join(timeout=0)
            try:
                self.process.close()
            except (ValueError, OSError):
                pass
        self.process = self.cancel_event = self.receiver = self.inbox = None
        self.dead_since = self.terminal_message = None
        self.receiver_done = False

    def cancel_analysis(self):
        if not self.busy or self.cancelling:
            return
        self.cancelling = True
        self.cancel_started = time.monotonic()
        self.update_buttons()
        self.stage.set('Cancelling analysis...')
        self.detail.set('Stopping the background operation.')
        if self.process is not None:
            if self.cancel_event is not None:
                self.cancel_event.set()
        else:
            self.finish_cancelled()

    def finish_analysis(self, result):
        self.rows = result.get('rows', [])
        self.findings = result.get('findings', [])
        self.setup = result.get('setup', [])
        self.issues = result.get('issues', [])
        if primary_document_type(self.rows) == 'Conflict':
            messagebox.showwarning('Select one primary document type', MIXED_WARNING)
        self.update_project_suggestion(self.rows)
        self.render_index = 0
        self.render_generation += 1
        self.update_progress(PROGRESS_HSG_END, 'Populating document inventory',
                             f'Loading {len(self.rows)} documents...')
        self.populate_inventory_batch(self.render_generation)

    def populate_inventory_batch(self, generation):
        if generation != self.render_generation or self.cancelling or self.closing:
            return
        self.update_elapsed()
        total = len(self.rows)
        end = min(self.render_index + INVENTORY_BATCH_SIZE, total)
        for index in range(self.render_index, end):
            row = self.rows[index]
            self.tree.insert('', 'end', iid=str(index), values=[row.get(col, '') for col in GUI_COLUMNS])
        self.render_index = end
        percent = PROGRESS_HSG_END + (end / max(1, total)) * (100 - PROGRESS_HSG_END)
        self.update_progress(percent, 'Populating document inventory', f'Loaded {end}/{total} documents.')
        if end < total:
            self.root.after(INVENTORY_BATCH_DELAY_MS, lambda: self.populate_inventory_batch(generation))
            return
        self.update_elapsed()
        self.update_progress(100, 'Analysis complete',
                             f'{total} documents analyzed. Review extracted information before use.')
        self.status.set(f'{total} files; {len(self.setup)} mapped records; '
                        f'{len(self.findings)} secondary findings; {len(self.issues)} review warnings.')
        self.cancelling = False
        self.set_busy(False)

    def finish_cancelled(self):
        self.update_elapsed()
        self.reset_analysis()
        self.cancelling = False
        self.update_progress(0, 'Analysis cancelled', 'Partial results were discarded.')
        self.status.set('Analysis cancelled. Selected sources retained.')
        self.set_busy(False)
        if self.closing:
            self.root.destroy()

    def finish_error(self, error):
        self.update_elapsed()
        self.reset_analysis()
        self.cancelling = False
        self.update_progress(0, 'Analysis failed', error)
        self.status.set('Analysis failed. Selected sources retained.')
        self.set_busy(False)
        if not self.closing:
            messagebox.showerror('Analysis error', error)

    def export(self):
        if self.busy or not self.rows:
            return
        project_name = self.project_name.get().strip()
        if not project_name:
            messagebox.showwarning('Project name required',
                                   'Enter or confirm the project number/name before exporting.')
            self.project_entry.focus_set()
            return
        if project_name == self.auto_project_name and not messagebox.askyesno(
                'Confirm project name',
                f'Use the suggested project number/name {project_name!r} for this workbook?'):
            self.project_entry.focus_set()
            return
        output = filedialog.asksaveasfilename(defaultextension='.xlsx',
            initialfile=safe_filename_component(project_name) + WORKBOOK_SUFFIX,
            filetypes=[('Excel workbook', '*.xlsx')])
        if not output:
            return
        if primary_document_type(self.rows) == 'Conflict':
            messagebox.showerror('Export blocked', MIXED_WARNING)
            return
        # Do not overwrite any selected source workbook.
        destination = os.path.normcase(str(Path(output).resolve()))
        source_paths = [source['path'] for source in self.sources if source['kind'] != 'folder']
        source_paths.extend(row.get('Local File Path', '') for row in self.rows)
        # Also protect excluded or skipped files inside selected project folders.
        output_path = Path(output).resolve()
        for source in self.sources:
            if source['kind'] == 'folder':
                try:
                    output_path.relative_to(Path(source['path']).resolve())
                except ValueError:
                    continue
                if output_path.exists() and not is_generated_workbook(output_path):
                    messagebox.showerror('Export blocked', 'Choose a new filename or an output outside the source folder.')
                    return
        if any(path and os.path.normcase(str(Path(path).resolve())) == destination for path in source_paths):
            messagebox.showerror('Export blocked', 'Choose a new filename; the selected file is a project source.')
            return
        try:
            create_design_workbook(self.rows, output, project_name, self.findings, self.issues, self.setup)
            self.status.set('Exported: ' + output)
            messagebox.showinfo('Export complete', output)
        except Exception as exc:
            messagebox.showerror('Export error', str(exc))

    def on_close(self):
        if self.closing:
            return
        if self.busy and not messagebox.askyesno('Close application', 'Cancel analysis and exit?'):
            return
        self.closing = True
        if self.process is not None:
            self.cancel_analysis()
        else:
            self.render_generation += 1
            self.activity_bar.stop()
            self.root.destroy()
