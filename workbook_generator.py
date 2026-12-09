
"""Excel inventory and structural design workbook generation."""

from collections import Counter

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import DataBarRule
from openpyxl.workbook.properties import CalcProperties

from config import (
    HEADERS,
    CHECKLIST_STATUSES,
    HEADER_COLOR,
    LEVEL_PROGRESS_COLOR,
    MASTER_PROGRESS_COLOR,
)

from checklist import (
    get_project_levels,
    get_tasks,
    get_setup_level,
)

from field_mappings import (
    HSG_HEADERS,
    SETUP_HEADERS,
)


# ============================================================
# EXCEL UTILITIES
# ============================================================

def set_safe_value(cell, value):
    """Write external information as literal data."""

    cell.value = value

    if isinstance(value, str):
        cell.data_type = "s"

    return cell


def append_safe_row(ws, values):
    """
    Append literal data without interpreting strings as formulas.

    Generated formulas must be written directly to their cells.
    """

    values = list(values)

    ws.append(values)

    row_number = ws.max_row

    for column_number, value in enumerate(values, 1):

        if isinstance(value, str):

            ws.cell(
                row=row_number,
                column=column_number,
            ).data_type = "s"


def enable_recalculation(wb):
    """Request automatic Excel recalculation."""

    wb.calculation = CalcProperties(
        calcMode="auto",
        fullCalcOnLoad=True,
        forceFullCalc=True,
    )


def format_header(ws, row_number=1, last_column=None):
    """Apply the standard header formatting."""

    cells = ws[row_number]

    if last_column is not None:
        cells = cells[:last_column]

    for cell in cells:

        cell.fill = PatternFill(
            "solid",
            fgColor=HEADER_COLOR,
        )

        cell.font = Font(
            bold=True,
            color="FFFFFF",
        )

        cell.alignment = Alignment(
            wrap_text=True,
        )


def format_sheet(ws, widths):
    """
    Apply formatting without modifying cell data types.

    Never convert formula cells to strings here.
    """

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    format_header(ws)

    for index, width in enumerate(widths, 1):

        ws.column_dimensions[
            get_column_letter(index)
        ].width = width


def add_progress_bar(ws, address, color):
    """Add a conditional-formatting progress bar."""

    ws.conditional_formatting.add(
        address,
        DataBarRule(
            start_type="num",
            start_value=0,
            end_type="num",
            end_value=1,
            color=color,
        ),
    )


# ============================================================
# DOCUMENT INVENTORY
# ============================================================

def populate_inventory(ws, rows, widths):
    """Populate a document inventory worksheet."""

    append_safe_row(ws, HEADERS)

    for row in rows:

        append_safe_row(
            ws,
            [row[header] for header in HEADERS],
        )

    format_sheet(ws, widths)


# ============================================================
# INVENTORY-ONLY WORKBOOK
# ============================================================

def export_workbook(
    rows,
    output,
    project_name,
    findings=None,
    issues=None,
    setup=None,
):
    """Generate the original inventory-oriented workbook."""

    wb = Workbook()

    enable_recalculation(wb)

    # Document Inventory

    inventory = wb.active
    inventory.title = "Document Inventory"

    populate_inventory(
        inventory,
        rows,
        [28, 14, 22, 55, 58, 14, 14, 33, 40, 68, 90],
    )

    # Project Summary

    summary = wb.create_sheet("Project Summary")

    append_safe_row(summary, ["Metric", "Value"])
    append_safe_row(summary, ["Project archive", project_name])
    append_safe_row(summary, ["Total files", len(rows)])

    append_safe_row(summary, [
        "Flagged void/superseded",
        sum(
            "void/superseded" in row["Document Status"]
            for row in rows
        ),
    ])

    append_safe_row(summary, [
        "Files with identical copies",
        sum(
            "Identical content" in row["Duplicate Status"]
            for row in rows
        ),
    ])

    append_safe_row(summary, [
        "Files with same-name conflicts",
        sum(
            "different content" in row["Duplicate Status"]
            for row in rows
        ),
    ])

    append_safe_row(summary, ["", ""])
    append_safe_row(summary, ["Category", "Files"])

    for name, count in sorted(
        Counter(row["Category"] for row in rows).items()
    ):

        append_safe_row(summary, [name, count])

    format_sheet(summary, [42, 70])

    # Structural Level Summary

    levels = wb.create_sheet("Level Summary")

    append_safe_row(
        levels,
        ["Level", "Files", "Categories"],
    )

    for level in sorted(
        set(row["Level"] for row in rows)
    ):

        subset = [
            row
            for row in rows
            if row["Level"] == level
        ]

        append_safe_row(levels, [
            level,
            len(subset),
            ", ".join(
                sorted(
                    set(row["Category"] for row in subset)
                )
            ),
        ])

    format_sheet(levels, [18, 15, 100])

    # Project Setup Information

    project_setup = wb.create_sheet(
        "Project Setup Information",
        0,
    )

    append_safe_row(project_setup, SETUP_HEADERS)

    for item in setup or []:

        append_safe_row(project_setup, item)

    format_sheet(
        project_setup,
        [23, 46, 60, 27, 16, 16, 36, 35, 85],
    )

    # HSG Findings

    hsg = wb.create_sheet("HSG Findings")

    append_safe_row(hsg, HSG_HEADERS)

    for finding in findings or []:

        append_safe_row(hsg, finding)

    format_sheet(
        hsg,
        [40, 27, 17, 48, 17, 58, 45, 90],
    )

    # Extraction Notes

    review = wb.create_sheet("Extraction Notes")

    append_safe_row(review, ["Review / Limitation"])

    for issue in (
        issues or ["No extraction warnings reported."]
    ):

        append_safe_row(review, [issue])

    append_safe_row(review, [
        "Critical Information uses nearby-cell candidates; "
        "verify every value and its source location."
    ])

    append_safe_row(review, [
        "HSG Findings contains secondary Production "
        "and Homebuyer Selection candidates."
    ])

    append_safe_row(review, [
        "Formula caches may be blank or stale; "
        "original HSG is not modified."
    ])

    append_safe_row(review, [
        "No PDF or visual plan interpretation."
    ])

    format_sheet(review, [110])

    wb.save(output)


# ============================================================
# DESIGN WORKBOOK PROJECT SUMMARY
# ============================================================

def create_project_summary(wb, rows, project_name, setup):
    """Create the design workbook project summary."""

    summary = wb.create_sheet("Project Summary")

    for row in [

        ("Field", "Value"),

        ("Project ZIP", project_name),

        ("Files scanned", len(rows)),

        ("HSG mapped fields", len(setup)),

        ("Design criteria", "Not verified"),

        (
            "Checklist",
            "CHECK LIST-2026 tasks (grouped by workstream); "
            "designer verification required",
        ),

    ]:

        append_safe_row(summary, row)

    format_sheet(summary, [34, 86])

    return summary


# ============================================================
# INDIVIDUAL CHECKLIST WORKSHEETS
# ============================================================

def add_status_validation(ws, first, last):
    """Add status dropdowns to checklist task rows."""

    status_list = ",".join(CHECKLIST_STATUSES)

    validation = DataValidation(
        type="list",
        formula1=f'"{status_list}"',
        allow_blank=False,
    )

    validation.showErrorMessage = True
    validation.errorStyle = "stop"

    validation.errorTitle = "Invalid checklist status"

    validation.error = (
        "Please select a status from the dropdown list."
    )

    validation.showInputMessage = True

    validation.promptTitle = "Checklist Status"

    validation.prompt = (
        "Select the current status of this task."
    )

    ws.add_data_validation(validation)

    validation.add(f"B{first}:B{last}")


def add_level_progress(ws, first, last):
    """Create formulas for the structural workstream."""

    ws["G1"] = "Complete"
    ws["H1"] = "Applicable"
    ws["I1"] = "Progress"

    # Assign formulas directly.
    # Do not use set_safe_value or append_safe_row.

    ws["G2"] = (
        f'=COUNTIF(B{first}:B{last},"Complete")'
    )

    ws["H2"] = (
        f'=COUNTA(A{first}:A{last})'
        f'-COUNTIF(B{first}:B{last},"Not Applicable")'
    )

    ws["I2"] = "=IF(H2=0,0,G2/H2)"

    ws["I2"].number_format = "0%"

    add_progress_bar(
        ws,
        "I2",
        LEVEL_PROGRESS_COLOR,
    )


def create_level_sheet(wb, level, setup):
    """Create a single design workstream checklist."""

    ws = wb.create_sheet(level)

    append_safe_row(ws, [
        "Project information",
        "Value",
        "Source document",
        "Source cell",
        "Review status",
    ])

    # Insert relevant project setup information.

    for row in setup:

        if (
            len(row) >= 9
            and get_setup_level(row[0]) == level
        ):

            append_safe_row(ws, [
                row[1],
                row[2],
                row[7] + " / " + row[3],
                row[5],
                row[6],
            ])

    append_safe_row(ws, ["", "", "", "", ""])

    append_safe_row(ws, [
        "Checklist item",
        "Status",
        "Designer notes",
        "",
        "",
    ])

    first = ws.max_row + 1

    for task in get_tasks(level):

        append_safe_row(ws, [
            task,
            "Not Started",
            "",
            "",
            "",
        ])

    last = ws.max_row

    add_status_validation(ws, first, last)

    add_level_progress(ws, first, last)

    format_sheet(
        ws,
        [51, 33, 48, 25, 47, 4, 18, 18, 18],
    )

    return ws


# ============================================================
# MASTER CHECKLIST
# ============================================================

def populate_master_checklist(master, levels, project_name):
    """Create the Master Checklist and linked progress formulas."""

    master["A1"] = "Structural Design Project Progress"

    master["A2"] = "Project"

    set_safe_value(master["B2"], project_name)

    master["A4"] = "Overall completion"

    master_first = 8

    master_last = master_first + len(levels) - 1

    # Weighted progress across all applicable tasks.

    master["B4"] = (
        f"=IF(SUM(C{master_first}:C{master_last})=0,0,"
        f"SUM(B{master_first}:B{master_last})/"
        f"SUM(C{master_first}:C{master_last}))"
    )

    master["B4"].number_format = "0%"

    add_progress_bar(
        master,
        "B4",
        MASTER_PROGRESS_COLOR,
    )

    # Table headers.

    for column, value in enumerate(
        ["Level", "Complete", "Applicable", "Progress"],
        1,
    ):

        master.cell(7, column, value)

    # Link each workstream's progress cells.

    for index, level in enumerate(levels, master_first):

        master.cell(index, 1, level)

        master.cell(
            index,
            2,
            f"='{level}'!G2",
        )

        master.cell(
            index,
            3,
            f"='{level}'!H2",
        )

        master.cell(
            index,
            4,
            f"=IF(C{index}=0,0,B{index}/C{index})",
        )

        master.cell(index, 4).number_format = "0%"

        add_progress_bar(
            master,
            f"D{index}",
            LEVEL_PROGRESS_COLOR,
        )

    note_row = max(32, master_last + 3)

    master[f"A{note_row}"] = (
        "Checklist progress reflects designer-marked 2026 tasks, "
        "not AI extraction."
    )

    format_sheet(master, [52, 25, 25, 25])

    master.auto_filter.ref = f"A7:D{master_last}"

    master.freeze_panes = "B8"

    format_header(master, 7)


# ============================================================
# INFORMATION REVIEW
# ============================================================

def create_information_review(wb, setup, issues):
    """Create the consolidated extracted-information review."""

    review = wb.create_sheet("Information Review")

    append_safe_row(review, [
        "Category",
        "Field",
        "Value",
        "Review status",
        "Source document",
        "Source cell",
    ])

    for row in setup:

        if len(row) >= 9:

            append_safe_row(review, [
                row[0],
                row[1],
                row[2],
                row[6],
                row[7] + " / " + row[3],
                row[5],
            ])

    for issue in issues or []:

        append_safe_row(review, [
            "Extraction warning",
            "",
            "",
            issue,
            "",
            "",
        ])

    append_safe_row(review, [
        "Not processed",
        "C plans and DRJ",
        "",
        "Requires future extraction",
        "",
        "",
    ])

    format_sheet(
        review,
        [25, 45, 55, 50, 48, 30],
    )

    return review


# ============================================================
# FORMULA INTEGRITY VALIDATION
# ============================================================

def validate_formulas(wb, levels):
    """Ensure generated formulas have not become literal strings."""

    master = wb["Master Checklist"]

    if master["B4"].data_type != "f":

        raise ValueError(
            "Master Checklist overall progress formula is invalid."
        )

    for index, level in enumerate(levels, 8):

        level_sheet = wb[level]

        for address in ("G2", "H2", "I2"):

            if level_sheet[address].data_type != "f":

                raise ValueError(
                    f"Formula integrity error in {level}!{address}"
                )

        for column in (2, 3, 4):

            cell = master.cell(index, column)

            if cell.data_type != "f":

                raise ValueError(
                    "Formula integrity error in "
                    f"Master Checklist!{cell.coordinate}"
                )


# ============================================================
# STRUCTURAL DESIGN WORKBOOK EXPORT
# ============================================================

def create_design_workbook(
    rows,
    output,
    project_name,
    findings=None,
    issues=None,
    setup=None,
):
    """Generate the complete structural design workbook."""

    setup = setup or []

    wb = Workbook()

    enable_recalculation(wb)

    # Master Checklist

    master = wb.active

    master.title = "Master Checklist"

    # Project Summary

    create_project_summary(
        wb,
        rows,
        project_name,
        setup,
    )

    # Applicable structural workstreams

    levels = get_project_levels(rows)

    for level in levels:

        create_level_sheet(
            wb,
            level,
            setup,
        )

    # Populate Master Checklist formulas.

    populate_master_checklist(
        master,
        levels,
        project_name,
    )

    # Information Review

    create_information_review(
        wb,
        setup,
        issues,
    )

    # Document Inventory

    inventory = wb.create_sheet("Document Inventory")

    populate_inventory(
        inventory,
        rows,
        [28, 15, 24, 45, 55, 15, 15, 36, 45, 65, 85],
    )

    # Verify formulas before writing the workbook.

    validate_formulas(wb, levels)

    wb.save(output)
