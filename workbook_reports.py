"""Formatted source reports. Existing header row and column positions are retained."""
from collections import Counter
from primary_document import primary_document_type, findings_sheet_name
from config import HEADERS
from project_information import PROJECT_FIELDS, summarize_project_information, project_heading, identity_formula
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
            pending = str(value).startswith(('Pending', 'Missing / blank', 'Not available', 'Source worksheet unavailable'))
            fmt = styles.warning if col in warning_columns and value and not pending else styles.rows[(idx-1)%2]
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
    """Editable project register; source status is an export-time snapshot."""
    info = summarize_project_information(setup)
    ws = wb.add_worksheet('Project Summary')
    widths = [32, 44, 13, 35, 35, 72]
    identity = project_heading(project_name, info)
    configure_sheet(ws, identity, widths, NAVY, wide=True)
    from workbook_styles import merged_text
    merged_text(ws, 0, 0, 0, 5, f'PROJECT INFORMATION | {identity}', styles.title)
    if dashboard:
        ws.write_formula(0,0,identity_formula("'Master Checklist'!B2", 'PROJECT INFORMATION | '),styles.title,f'PROJECT INFORMATION | {identity}')
    ws.set_row(0, 48)
    merged_text(ws, 1, 0, 1, 5, 'Blue fields are editable. Blank information is normal on developing projects. Source status and references reflect this export; recheck and clear Verified whenever a value changes.', styles.small)
    ws.set_row(1, 36)
    if dashboard:
        internal_link(ws, 2, 0, 'Master Checklist', 'Back to dashboard', styles.link)
    if dashboard:
        ws.write_formula(2,1,"='Master Checklist'!B2",styles.rows[0],str(project_name))
    else:
        safe_write(ws, 2, 1, project_name, styles.edit)
    safe_write(ws, 2, 2, 'Project stage', styles.label)
    merged_text(ws, 2, 3, 2, 5, '', styles.edit)
    ws.set_row(2, 32)
    row = 4
    sections = {}
    for section, field, _, _ in PROJECT_FIELDS:
        sections.setdefault(section, []).append(field)
        if field == 'City / State / ZIP':
            sections[section].extend(('City','State','ZIP code'))
    for index, (section, fields) in enumerate(sections.items(), 1):
        merged_text(ws,row,0,row,5,f'{index:02d}  {section.upper()}',styles.section)
        ws.set_row(row,27); row += 1
        heading(ws,row,['Field','Value / manual entry','Verified','Source status','Availability guidance','Source reference'],styles)
        row += 1
        for field in fields:
            item = info[field]
            status = item['status']
            if field == 'Primary document type':
                kind=primary_document_type(rows)
                if kind != 'None':
                    item=dict(item, value=kind if kind != 'Conflict' else '', status='Select one primary document type' if kind=='Conflict' else 'Identified from active inventory')
                    status=item['status']
            if field == 'HSG project number' and item['value'] and item['value'] != str(project_name).strip():
                status = 'Project number differs from export name - review'
            display_field = 'Source project number' if field == 'HSG project number' else field
            safe_write(ws,row,0,display_field,styles.label)
            safe_write(ws,row,1,item['value'],styles.edit)
            ws.insert_checkbox(row,2,False,styles.checks[row%2])
            safe_write(ws,row,3,status,styles.warning if 'review' in status.lower() and 'designer verify' not in status.lower() else styles.rows[row%2])
            safe_write(ws,row,4,item['guidance'],styles.rows[row%2])
            safe_write(ws,row,5,item['source'],styles.rows[row%2])
            ws.set_row(row,wrapped_height([field,item['value'],status,item['guidance'],item['source']],[32,44,35,35,72],32))
            # Highlight verified fields only when there is an actual value.
            ws.conditional_format(row,0,row,2,{'type':'formula','criteria':f'=AND($C{row+1}=TRUE,$B{row+1}<>"")','format':styles.reviewed_cf})
            ws.conditional_format(row,0,row,2,{'type':'formula','criteria':f'=AND($C{row+1}=TRUE,$B{row+1}="")','format':styles.conflict_cf})
            row += 1
        row += 1
    merged_text(ws,row,0,row,5,f'{len(sections)+1:02d}  DESIGN ADMINISTRATION',styles.section); row += 1
    for field in ('Structural designer','Design reviewer','Design start date','Design completion date'):
        safe_write(ws,row,0,field,styles.label)
        safe_write(ws,row,1,'',styles.date if 'date' in field else styles.edit)
        ws.set_row(row,30); row += 1
    row += 1
    merged_text(ws,row,0,row,5,f'{len(sections)+2:02d}  DOCUMENT & DESIGN SUMMARY',styles.section); row += 1
    records = [('Files scanned',len(rows)),('Structural mapped fields',sum(r[0]!='Project Information' for r in setup if len(r)>=9)),('Design criteria','Not independently verified'),('Checklist','CHECK LIST-2026 tasks; designer verification required')]
    records += source_counts(rows)
    records += [('Files with identical copies',sum('Identical content' in r.get('Duplicate Status','') for r in rows)),('Files with same-name conflicts',sum('different content' in r.get('Duplicate Status','') for r in rows))]
    for field,value in records:
        safe_write(ws,row,0,field,styles.label)
        merged_text(ws,row,1,row,5,value,styles.rows[row%2]); ws.set_row(row,27); row += 1
    ws.freeze_panes(3,1)
    ws.repeat_rows(0,2)
    ws.print_area(0,0,row-1,5)
    return ws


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


def create_hsg_findings(wb, styles, findings, project_name, dashboard=True, name='HSG Findings'):
    return report(wb, styles, name, HSG_HEADERS, findings,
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
    create_hsg_findings(wb, styles, findings, project_name, False, findings_sheet_name(rows))
    notes = list(issues or ['No extraction warnings reported.']) + [
        'Critical Information uses mapped candidates; verify every value and source location.',
        'HSG Findings contains secondary Production and Homebuyer Selection candidates.',
        'Formula caches may be blank or stale; original source documents are not modified.',
        'No PDF or visual plan interpretation.']
    report(wb, styles, 'Extraction Notes', ['Review / Limitation'], [[n] for n in notes], [100], project_name, '#B48A38')
