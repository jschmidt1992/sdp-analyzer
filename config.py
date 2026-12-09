
"""Central configuration for the Structural Design Project Analyzer."""

VERSION = "0.7.0"

APP_NAME = "Structural Design Project Analyzer"
APP_TITLE = f"{APP_NAME} v{VERSION}"
WINDOW_SIZE = "1250x680"

VERSION_TAG = VERSION.replace(".", "")
WORKBOOK_SUFFIX = f"_StructuralDesignWorkbook_v{VERSION_TAG}.xlsx"

MAX_HSG_FILE_SIZE = 80 * 1024 * 1024
MAX_HSG_ROWS = 15000
MAX_HSG_COLUMNS = 60
MAX_HSG_FINDINGS = 3000

HEADERS = [
    "Category",
    "Level",
    "Stage",
    "Filename",
    "Folder",
    "Extension",
    "Size (KB)",
    "Document Status",
    "Duplicate Status",
    "SHA256",
    "Path Within ZIP",
]

VOID_PARTS = {
    "void",
    "superseded",
    "obsolete",
    "archive",
    "archived",
    "old",
}

GUI_COLUMNS = (
    "Category",
    "Level",
    "Stage",
    "Filename",
    "Folder",
    "Document Status",
    "Duplicate Status",
)

CHECKLIST_STATUSES = (
    "Not Started",
    "In Progress",
    "Complete",
    "Not Applicable",
)

HEADER_COLOR = "1F4E78"
LEVEL_PROGRESS_COLOR = "4F81BD"
MASTER_PROGRESS_COLOR = "00A86B"
