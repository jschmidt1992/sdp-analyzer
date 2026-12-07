import os
import re
import zipfile
import tkinter as tk

from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

APP_NAME = "Wausau Homes Structural Design Project Analyzer"
APP_VERSION = "0.1"


class StructuralDesignAnalyzer:

    def __init__(self, root):

        self.root = root
        self.root.title(f"{APP_NAME} - v{APP_VERSION}")
        self.root.geometry("1100x650")
        self.root.minsize(850, 500)

        self.zip_path = None
        self.documents = []

        self.build_interface()

    # --------------------------------------------------
    # USER INTERFACE
    # --------------------------------------------------

    def build_interface(self):

        title = tk.Label(
            self.root,
            text="STRUCTURAL DESIGN PROJECT ANALYZER",
            font=("Segoe UI", 18, "bold"),
        )

        title.pack(pady=15)

        subtitle = tk.Label(
            self.root,
            text="Project Document Identification and Inventory",
            font=("Segoe UI", 11),
        )

        subtitle.pack(pady=5)

        # Project selection

        selection_frame = tk.Frame(self.root)
        selection_frame.pack(fill="x", padx=20, pady=15)

        self.project_label = tk.Label(
            selection_frame, text="No project selected", anchor="w"
        )

        self.project_label.pack(side="left", fill="x", expand=True)

        select_button = tk.Button(
            selection_frame,
            text="Select Project ZIP",
            command=self.select_project,
            width=20,
        )

        select_button.pack(side="right")

        # Action buttons

        button_frame = tk.Frame(self.root)
        button_frame.pack(pady=10)

        analyze_button = tk.Button(
            button_frame, text="Analyze Project", command=self.analyze_project, width=20
        )

        analyze_button.pack(side="left", padx=10)

        export_button = tk.Button(
            button_frame,
            text="Export Excel Inventory",
            command=self.export_excel,
            width=20,
        )

        export_button.pack(side="left", padx=10)

        # Document inventory

        columns = ("Category", "Filename", "Extension", "Folder", "Size")

        table_frame = tk.Frame(self.root)
        table_frame.pack(fill="both", expand=True, padx=20, pady=10)

        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings")

        widths = {
            "Category": 180,
            "Filename": 300,
            "Extension": 90,
            "Folder": 350,
            "Size": 100,
        }

        for column in columns:

            self.tree.heading(column, text=column)

            self.tree.column(column, width=widths[column], anchor="w")

        scrollbar = ttk.Scrollbar(
            table_frame, orient="vertical", command=self.tree.yview
        )

        self.tree.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")

        self.tree.pack(fill="both", expand=True)

        # Status bar

        self.status = tk.StringVar()
        self.status.set("Ready")

        status_label = tk.Label(
            self.root, textvariable=self.status, anchor="w", relief="sunken"
        )

        status_label.pack(fill="x", side="bottom")

    # --------------------------------------------------
    # PROJECT SELECTION
    # --------------------------------------------------

    def select_project(self):

        path = filedialog.askopenfilename(
            title="Select Project ZIP", filetypes=[("ZIP Archives", "*.zip")]
        )

        if not path:
            return

        self.zip_path = path
        self.documents = []

        self.tree.delete(*self.tree.get_children())

        self.project_label.config(text=os.path.basename(path))

        self.status.set("Project selected. Ready to analyze.")

    # --------------------------------------------------
    # DOCUMENT CLASSIFICATION
    # --------------------------------------------------

    def classify_document(self, filename):

        name = filename.lower()

        if "packing list" in name:
            return "Packing List"

        if "placement" in name and "drj" in name:
            return "DRJ Placement Diagram"

        if "hsg" in name:
            return "HSG"

        if "order" in name and "spec" in name:
            return "Order Specifications"

        if re.search(r"(?:^|[-_ ])c\.pdf$", name):
            return "C Plans"

        if "drj" in name or "sealed" in name or "unsealed" in name:
            return "DRJ / Engineering"

        if "check list" in name or "checklist" in name:
            return "Checklist"

        return "Other Document"

    # --------------------------------------------------
    # PROJECT ANALYSIS
    # --------------------------------------------------

    def analyze_project(self):

        if not self.zip_path:

            messagebox.showwarning("No Project", "Please select a project ZIP file.")

            return

        self.documents = []

        self.tree.delete(*self.tree.get_children())

        try:

            with zipfile.ZipFile(self.zip_path, "r") as archive:

                for item in archive.infolist():

                    if item.is_dir():
                        continue

                    full_path = item.filename.replace("\\", "/")

                    filename = full_path.rsplit("/", 1)[-1]

                    folder = (
                        full_path.rsplit("/", 1)[0]
                        if "/" in full_path
                        else "Project Root"
                    )

                    extension = Path(filename).suffix.lower()

                    category = self.classify_document(filename)

                    size_kb = round(item.file_size / 1024, 1)

                    document = {
                        "category": category,
                        "filename": filename,
                        "extension": extension,
                        "folder": folder,
                        "size": size_kb,
                        "path": full_path,
                    }

                    self.documents.append(document)

                    self.tree.insert(
                        "",
                        "end",
                        values=(category, filename, extension, folder, f"{size_kb} KB"),
                    )

            self.status.set(
                f"Analysis complete: {len(self.documents)} files identified."
            )

            messagebox.showinfo(
                "Analysis Complete", f"Identified {len(self.documents)} project files."
            )

        except (OSError, zipfile.BadZipFile) as error:

            self.status.set("Analysis failed.")

            messagebox.showerror("Error", f"Unable to analyze project:\n{error}")

    # --------------------------------------------------
    # EXCEL EXPORT
    # --------------------------------------------------

    def export_excel(self):

        if not self.documents:

            messagebox.showwarning("No Data", "Please analyze a project first.")

            return

        project_name = Path(self.zip_path).stem

        output_path = filedialog.asksaveasfilename(
            title="Save Project Inventory",
            defaultextension=".xlsx",
            initialfile=f"{project_name}_DocumentInventory.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )

        if not output_path:
            return

        try:

            workbook = Workbook()

            sheet = workbook.active
            sheet.title = "Document Inventory"

            headers = [
                "Category",
                "Filename",
                "Extension",
                "Folder",
                "Size (KB)",
                "Path Within ZIP",
            ]

            sheet.append(headers)

            for document in self.documents:

                sheet.append(
                    [
                        document["category"],
                        document["filename"],
                        document["extension"],
                        document["folder"],
                        document["size"],
                        document["path"],
                    ]
                )

            # Format header row

            header_fill = PatternFill(
                start_color="1F4E78", end_color="1F4E78", fill_type="solid"
            )

            for cell in sheet[1]:

                cell.fill = header_fill

                cell.font = Font(bold=True, color="FFFFFF")

                cell.alignment = Alignment(horizontal="center")

            # Column widths

            widths = {"A": 25, "B": 45, "C": 15, "D": 50, "E": 15, "F": 75}

            for column, width in widths.items():

                sheet.column_dimensions[column].width = width

            sheet.freeze_panes = "A2"

            sheet.auto_filter.ref = sheet.dimensions

            # Prevent spreadsheet formula injection from filenames
            for row in sheet.iter_rows(min_row=2):
                for cell in row:
                    if isinstance(cell.value, str):
                        cell.data_type = "s"

            workbook.save(output_path)

            self.status.set("Excel inventory exported successfully.")

            messagebox.showinfo(
                "Export Complete", f"Inventory saved to:\n{output_path}"
            )

        except Exception as error:

            messagebox.showerror("Export Error", str(error))


# --------------------------------------------------
# APPLICATION ENTRY POINT
# --------------------------------------------------

if __name__ == "__main__":

    root = tk.Tk()

    app = StructuralDesignAnalyzer(root)

    root.mainloop()
