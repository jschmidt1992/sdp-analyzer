"""Excel inventory and structural design workbook generation."""

from collections import Counter
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import DataBarRule
from openpyxl.workbook.properties import CalcProperties

from config import (HEADERS, CHECKLIST_STATUSES, HEADER_COLOR,
                    LEVEL_PROGRESS_COLOR, MASTER_PROGRESS_COLOR)
from checklist import get_project_levels, get_tasks, get_setup_level
from field_mappings import HSG_HEADERS, SETUP_HEADERS


def set_safe_value(cell, value):
    """External strings remain literal, even when they begin with '='."""
    cell.value = value
    if isinstance(value, str):
        cell.data_type = 's'
    return cell


def append_safe_row(ws, values):
    values = list(values)
    ws.append(values)
    row_number = ws.max_row
    for column, value in enumerate(values, 1):
        if isinstance(value, str):
            ws.cell(row=row_number, column=column).data_type = 's'


def enable_recalculation(wb):
    wb.calculation = CalcProperties(calcMode='auto', fullCalcOnLoad=True, forceFullCalc=True)


def format_header(ws, row_number=1, last_column=None):
    cells = ws[row_number]
    if last_column is not None:
        cells = cells[:last_column]
    for cell in cells:
        cell.fill = PatternFill('solid', fgColor=HEADER_COLOR)
        cell.font = Font(bold=True, color='FFFFFF')
        cell.alignment = Alignment(wrap_text=True)


def format_sheet(ws, widths):
    """Style cells without modifying their types or formulas."""
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    format_header(ws)
    for index, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(index)].width = width


def add_progress_bar(ws, address, color):
    ws.conditional_formatting.add(address, DataBarRule(
        start_type='num', start_value=0, end_type='num', end_value=1, color=color))


def populate_inventory(ws, rows, widths):
    append_safe_row(ws, HEADERS)
    for row in rows:
        append_safe_row(ws, [row.get(header, '') for header in HEADERS])
    widths = list(widths)
    if len(widths) < len(HEADERS):
        widths += [18, 75, 85, 18][:(len(HEADERS) - len(widths))]
    format_sheet(ws, widths)


def _append_source_counts(ws, rows):
    counts = Counter(row.get('Source Type', '') for row in rows)
    for source_type, label in [('ZIP', 'Documents in ZIP archives'),
                               ('File', 'Individually selected documents'),
                               ('Folder', 'Documents from project folders')]:
        append_safe_row(ws, [label, counts[source_type]])
    if counts['']:
        append_safe_row(ws, ['Documents without source metadata', counts['']])


def _create_hsg_findings(wb, findings):
    hsg = wb.create_sheet('HSG Findings')
    append_safe_row(hsg, HSG_HEADERS)
    for finding in findings or []:
        append_safe_row(hsg, finding)
    format_sheet(hsg, [40, 27, 17, 48, 17, 58, 45, 90])
    return hsg


def export_workbook(rows, output, project_name, findings=None, issues=None, setup=None):
    """Generate the original inventory-oriented workbook."""
    wb = Workbook()
    enable_recalculation(wb)
    inventory = wb.active
    inventory.title = 'Document Inventory'
    populate_inventory(inventory, rows, [28, 14, 22, 55, 58, 14, 14, 33, 40, 68, 90])
    summary = wb.create_sheet('Project Summary')
    append_safe_row(summary, ['Metric', 'Value'])
    append_safe_row(summary, ['Project', project_name])
    append_safe_row(summary, ['Total files', len(rows)])
    _append_source_counts(summary, rows)
    append_safe_row(summary, ['Flagged void/superseded', sum(
        'void/superseded' in row.get('Document Status', '') for row in rows)])
    append_safe_row(summary, ['Files with identical copies', sum(
        'Identical content' in row.get('Duplicate Status', '') for row in rows)])
    append_safe_row(summary, ['Files with same-name conflicts', sum(
        'different content' in row.get('Duplicate Status', '') for row in rows)])
    append_safe_row(summary, ['', ''])
    append_safe_row(summary, ['Category', 'Files'])
    for name, count in sorted(Counter(row['Category'] for row in rows).items()):
        append_safe_row(summary, [name, count])
    format_sheet(summary, [42, 70])
    levels = wb.create_sheet('Level Summary')
    append_safe_row(levels, ['Level', 'Files', 'Categories'])
    for level in sorted(set(row['Level'] for row in rows)):
        subset = [row for row in rows if row['Level'] == level]
        append_safe_row(levels, [level, len(subset), ', '.join(sorted(set(row['Category'] for row in subset)))])
    format_sheet(levels, [18, 15, 100])
    project_setup = wb.create_sheet('Project Setup Information', 0)
    append_safe_row(project_setup, SETUP_HEADERS)
    for item in setup or []:
        append_safe_row(project_setup, item)
    format_sheet(project_setup, [23, 46, 60, 27, 16, 16, 36, 35, 85])
    _create_hsg_findings(wb, findings)
    review = wb.create_sheet('Extraction Notes')
    append_safe_row(review, ['Review / Limitation'])
    for issue in (issues or ['No extraction warnings reported.']):
        append_safe_row(review, [issue])
    for note in [
        'Critical Information uses mapped candidates; verify every value and its source location.',
        'HSG Findings contains secondary Production and Homebuyer Selection candidates.',
        'Formula caches may be blank or stale; original HSG is not modified.',
        'No PDF or visual plan interpretation.',
    ]:
        append_safe_row(review, [note])
    format_sheet(review, [110])
    wb.save(output)
    wb.close()


def create_project_summary(wb, rows, project_name, setup):
    summary = wb.create_sheet('Project Summary')
    for row in [
        ('Field', 'Value'), ('Project', project_name), ('Files scanned', len(rows)),
        ('HSG mapped fields', len(setup)), ('Design criteria', 'Not verified'),
        ('Checklist', 'CHECK LIST-2026 tasks (grouped by workstream); designer verification required'),
    ]:
        append_safe_row(summary, row)
    _append_source_counts(summary, rows)
    format_sheet(summary, [42, 86])
    return summary


def add_status_validation(ws, first, last):
    status_list = ','.join(CHECKLIST_STATUSES)
    validation = DataValidation(type='list', formula1=f'"{status_list}"', allow_blank=False)
    validation.showErrorMessage = True
    validation.errorStyle = 'stop'
    validation.errorTitle = 'Invalid checklist status'
    validation.error = 'Please select a status from the dropdown list.'
    validation.showInputMessage = True
    validation.promptTitle = 'Checklist Status'
    validation.prompt = 'Select the current status of this task.'
    ws.add_data_validation(validation)
    validation.add(f'B{first}:B{last}')


def add_level_progress(ws, first, last):
    ws['G1'] = 'Complete'
    ws['H1'] = 'Applicable'
    ws['I1'] = 'Progress'
    # Write formulas directly; never use append_safe_row for a formula.
    ws['G2'] = f'=COUNTIF(B{first}:B{last},"Complete")'
    ws['H2'] = f'=COUNTA(A{first}:A{last})-COUNTIF(B{first}:B{last},"Not Applicable")'
    ws['I2'] = '=IF(H2=0,0,G2/H2)'
    ws['I2'].number_format = '0%'
    add_progress_bar(ws, 'I2', LEVEL_PROGRESS_COLOR)


def create_level_sheet(wb, level, setup):
    ws = wb.create_sheet(level)
    append_safe_row(ws, ['Project information', 'Value', 'Source document',
                         'Source cell', 'Review status', 'Source path'])
    for row in setup:
        if len(row) >= 9 and get_setup_level(row[0]) == level:
            append_safe_row(ws, [row[1], row[2], row[7] + ' / ' + row[3],
                                 row[5], row[6], row[8]])
    append_safe_row(ws, ['', '', '', '', '', ''])
    append_safe_row(ws, ['Checklist item', 'Status', 'Designer notes', '', '', ''])
    first = ws.max_row + 1
    for task in get_tasks(level):
        append_safe_row(ws, [task, 'Not Started', '', '', '', ''])
    last = ws.max_row
    add_status_validation(ws, first, last)
    add_level_progress(ws, first, last)
    format_sheet(ws, [51, 33, 48, 25, 47, 70, 18, 18, 18])
    return ws


def populate_master_checklist(master, levels, project_name):
    master['A1'] = 'Structural Design Project Progress'
    master['A2'] = 'Project'
    set_safe_value(master['B2'], project_name)
    master['A4'] = 'Overall completion'
    master_first = 8
    master_last = master_first + len(levels) - 1
    master['B4'] = (f'=IF(SUM(C{master_first}:C{master_last})=0,0,'
                    f'SUM(B{master_first}:B{master_last})/SUM(C{master_first}:C{master_last}))')
    master['B4'].number_format = '0%'
    add_progress_bar(master, 'B4', MASTER_PROGRESS_COLOR)
    for column, value in enumerate(['Level', 'Complete', 'Applicable', 'Progress'], 1):
        master.cell(7, column, value)
    for index, level in enumerate(levels, master_first):
        master.cell(index, 1, level)
        master.cell(index, 2, f"='{level}'!G2")
        master.cell(index, 3, f"='{level}'!H2")
        master.cell(index, 4, f'=IF(C{index}=0,0,B{index}/C{index})')
        master.cell(index, 4).number_format = '0%'
        add_progress_bar(master, f'D{index}', LEVEL_PROGRESS_COLOR)
    master[f'A{max(32, master_last + 3)}'] = (
        'Checklist progress reflects designer-marked 2026 tasks, not AI extraction.')
    format_sheet(master, [52, 25, 25, 25])
    master.auto_filter.ref = f'A7:D{master_last}'
    master.freeze_panes = 'B8'
    format_header(master, 7)


def create_information_review(wb, setup, issues):
    review = wb.create_sheet('Information Review')
    append_safe_row(review, ['Category', 'Field', 'Value', 'Review status',
                             'Source document', 'Source cell', 'Source path'])
    for row in setup:
        if len(row) >= 9:
            append_safe_row(review, [row[0], row[1], row[2], row[6],
                                     row[7] + ' / ' + row[3], row[5], row[8]])
    for issue in issues or []:
        append_safe_row(review, ['Extraction warning', '', '', issue, '', '', ''])
    append_safe_row(review, ['Not processed', 'C plans and DRJ', '',
                             'Requires future extraction', '', '', ''])
    format_sheet(review, [25, 45, 55, 50, 48, 30, 85])
    return review


def validate_formulas(wb, levels):
    master = wb['Master Checklist']
    if master['B4'].data_type != 'f':
        raise ValueError('Master Checklist overall progress formula is invalid.')
    for index, level in enumerate(levels, 8):
        for address in ('G2', 'H2', 'I2'):
            if wb[level][address].data_type != 'f':
                raise ValueError(f'Formula integrity error in {level}!{address}')
        for column in (2, 3, 4):
            cell = master.cell(index, column)
            if cell.data_type != 'f':
                raise ValueError(f'Formula integrity error in Master Checklist!{cell.coordinate}')


def create_design_workbook(rows, output, project_name, findings=None, issues=None, setup=None):
    """Generate the existing checklist workbook with mixed-source traceability."""
    setup = setup or []
    wb = Workbook()
    enable_recalculation(wb)
    master = wb.active
    master.title = 'Master Checklist'
    create_project_summary(wb, rows, project_name, setup)
    levels = get_project_levels(rows)
    for level in levels:
        create_level_sheet(wb, level, setup)
    populate_master_checklist(master, levels, project_name)
    create_information_review(wb, setup, issues)
    inventory = wb.create_sheet('Document Inventory')
    populate_inventory(inventory, rows, [28, 15, 24, 45, 55, 15, 15, 36, 45, 65, 85])
    # Previously the design exporter accepted findings but did not include them.
    if findings:
        _create_hsg_findings(wb, findings)
    validate_formulas(wb, levels)
    wb.save(output)
    wb.close()
