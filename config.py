
"""Central configuration for the Structural Design Project Analyzer."""

VERSION = "0.7.1"

APP_NAME = "Structural Design Project Analyzer"
APP_TITLE = f"{APP_NAME} v{VERSION}"
WINDOW_SIZE = "1250x680"

VERSION_TAG = VERSION.replace(".", "")
WORKBOOK_SUFFIX = f"_StructuralDesignWorkbook_v{VERSION_TAG}.xlsx"


# ============================================================
# PROCESSING SETTINGS
# ============================================================

HASH_BLOCK_SIZE = 1024 * 1024

QUEUE_POLL_INTERVAL_MS = 100
PROGRESS_UPDATE_INTERVAL = 0.15

INVENTORY_BATCH_SIZE = 150
INVENTORY_BATCH_DELAY_MS = 10

PROCESS_SHUTDOWN_TIMEOUT = 2.0

PROGRESS_ZIP_START = 5
PROGRESS_ZIP_END = 75
PROGRESS_HSG_END = 95

MAX_HSG_FILE_SIZE = 80 * 1024 * 1024
MAX_HSG_ROWS = 15000
MAX_HSG_COLUMNS = 60
MAX_HSG_FINDINGS = 3000


# ============================================================
# DOCUMENT INVENTORY
# ============================================================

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


# ============================================================
# WORKBOOK SETTINGS
# ============================================================

CHECKLIST_STATUSES = (
    "Not Started",
    "In Progress",
    "Complete",
    "Not Applicable",
)

HEADER_COLOR = "1F4E78"
LEVEL_PROGRESS_COLOR = "4F81BD"
MASTER_PROGRESS_COLOR = "00A86B"
