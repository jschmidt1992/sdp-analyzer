"""Formatted source reports. Existing header row and column positions are retained."""
from collections import Counter
from config import HEADERS
from field_mappings import HSG_HEADERS, SETUP_HEADERS
from workbook_styles import (configure_sheet, safe_write, heading, wrapped_height,
                             internal_link, NAVY, STEEL, GRAY)

INVENTORY_WIDTHS = [25, 12, 22, 43, 33, 12, 12, 30, 30, 35, 44, 14, 56, 56, 14]
REVIEW_HEADERS = ['Category', 'Field', 'Value', 'Review status', 'Source document', 'Source cell', 'Source path']


def report(wb, styles, name, headers, records, widths, project_name,
           tab_color=STEEL, dashboard=False, warning_columns=()):
    ws = wb.add_worksheet(name)
    configure_sheet(ws, project_name, widths, tab_color, wide=len(widths) > 6)
    heading(ws, 0, headers, styles)
    for idx, record in enumerate(records, 1):
        values = list(record)
        for col, value in enumerate(values[:len(headers)]):
            fmt = styles.warning if col in warning_columns and value else styles.rows[(idx-1)%2]
            safe_write(ws, idx, col, value, fmt)
        ws.set_row(idx, wrapped_height(values, widths, 27))
    last = len(records)
    ws.autofilter(0, 0, max(1, last), len(headers)-1)
    ws.freeze_panes(1, min(1, len(headers)-1))
    ws.repeat_rows(0)
    if name == 'Document Inventory':
        # Wide traceability table: repeat identity columns across printed page bands.
        ws.fit_to_pages(2, 0)
        ws.repeat_columns(0, 3)
    bottom = max(1, last)
    if dashboard:
        bottom += 2
        internal_link(ws, bottom, 0, 'Master Checklist', 'Back to dashboard', styles.link)
    ws.print_area(0, 0, bottom, len(headers)-1)
    return ws


def source_counts(rows):
    counts = Counter(row.get('Source Type', '') for row in rows)
    result = [(label, counts[key]) for key, label in [('ZIP', 'Documents in ZIP archives'),
                    ('File', 'Individually selected documents'), ('Folder', 'Documents from project folders')]]
    if counts['']:
        result.append(('Documents without source metadata', counts['']))
    return result


def create_project_summary(wb, styles, rows, project_name, setup, dashboard=True):
    records = [('Project', project_name), ('Files scanned', len(rows)),
               ('HSG mapped fields', len(setup)), ('Design criteria', 'Not verified'),
               ('Checklist', 'CHECK LIST-2026 tasks (grouped by workstream); designer verification required')]
    records += source_counts(rows)
    records += [('Files with identical copies', sum('Identical content' in r.get('Duplicate Status','') for r in rows)),
                ('Files with same-name conflicts', sum('different content' in r.get('Duplicate Status','') for r in rows))]
    return report(wb, styles, 'Project Summary', ['Field', 'Value'], records, [43, 85], project_name, NAVY, dashboard)


def create_inventory(wb, styles, rows, project_name, dashboard=True):
    return report(wb, styles, 'Document Inventory', HEADERS,
                  [[r.get(h, '') for h in HEADERS] for r in rows], INVENTORY_WIDTHS,
                  project_name, '#84909E', dashboard, warning_columns=(7,))


def create_information_review(wb, styles, setup, issues, project_name, dashboard=True):
    records = [[r[0], r[1], r[2], r[6], f'{r[7]} / {r[3]}', r[5], r[8]]
               for r in setup if len(r) >= 9]
    records += [['Extraction warning', '', '', issue, '', '', ''] for issue in issues]
    records.append(['Not processed', 'C plans and DRJ', '', 'Requires future extraction', '', '', ''])
    return report(wb, styles, 'Information Review', REVIEW_HEADERS, records,
                  [25, 28, 62, 32, 43, 18, 57], project_name, '#B48A38', dashboard, warning_columns=(3,))


def create_hsg_findings(wb, styles, findings, project_name, dashboard=True):
    return report(wb, styles, 'HSG Findings', HSG_HEADERS, findings,
                  [35, 24, 14, 32, 14, 58, 35, 57], project_name, '#84909E', dashboard, warning_columns=(6,))


def create_legacy_reports(wb, styles, rows, project_name, findings, issues, setup):
    # Preserve the inventory-only export API and sheet names.
    report(wb, styles, 'Project Setup Information', SETUP_HEADERS, setup,
           [23, 30, 58, 25, 15, 15, 32, 36, 57], project_name, '#B48A38', warning_columns=(6,))
    create_inventory(wb, styles, rows, project_name, False)
    create_project_summary(wb, styles, rows, project_name, setup, False)
    records = []
    for level in sorted({r.get('Level','') for r in rows}):
        subset = [r for r in rows if r.get('Level','') == level]
        records.append([level, len(subset), ', '.join(sorted({r.get('Category','') for r in subset}))])
    report(wb, styles, 'Level Summary', ['Level','Files','Categories'], records, [20, 15, 75], project_name)
    create_hsg_findings(wb, styles, findings, project_name, False)
    notes = list(issues or ['No extraction warnings reported.']) + [
        'Critical Information uses mapped candidates; verify every value and source location.',
        'HSG Findings contains secondary Production and Homebuyer Selection candidates.',
        'Formula caches may be blank or stale; original source documents are not modified.',
        'No PDF or visual plan interpretation.']
    report(wb, styles, 'Extraction Notes', ['Review / Limitation'], [[n] for n in notes], [100], project_name, '#B48A38')
