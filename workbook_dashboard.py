"""Master Checklist: a navigation hub and live project progress dashboard."""
from workbook_styles import (configure_sheet, safe_write, merged_text, heading,
                             internal_link, data_bar, NAVY)
from project_information import project_heading, identity_formula, location_formula
from workbook_formulas import level_ref, overall_progress
from workbook_checklist import workstream_title
from primary_document import findings_sheet_name


def populate_dashboard(ws, styles, project_name, workstreams, rows, has_findings, info=None):
    info = info or {}
    identity = project_heading(project_name, info)
    configure_sheet(ws, identity, [31, 15, 18, 17, 16, 14, 15, 13, 22, 24], NAVY)
    merged_text(ws, 0, 0, 0, 9, f'STRUCTURAL DESIGN | {identity}', styles.title)
    ws.write_formula(0,0,identity_formula('B2','STRUCTURAL DESIGN | '),styles.title,f'STRUCTURAL DESIGN | {identity}')
    ws.set_row(0, 48)
    safe_write(ws, 1, 0, 'Project number / name', styles.label)
    merged_text(ws, 1, 1, 1, 3, project_name, styles.edit)
    safe_write(ws, 1, 4, 'Designer', styles.label)
    merged_text(ws, 1, 5, 1, 6, '', styles.edit)
    safe_write(ws, 1, 7, 'Checked by', styles.label)
    safe_write(ws, 1, 8, '', styles.edit)
    safe_write(ws, 2, 0, 'Design start date', styles.label)
    safe_write(ws, 2, 1, '', styles.date)
    safe_write(ws, 2, 2, 'Completion date', styles.label)
    safe_write(ws, 2, 3, '', styles.date)
    merged_text(ws, 2, 4, 2, 9, 'CHECK LIST-2026  |  Designer verification required', styles.warning)
    ws.set_row(1, 29)
    ws.set_row(2, 27)
    first, last = 8, 7 + len(workstreams)
    total = sum(item['tasks'] for item in workstreams)
    # Stable master addresses B2, B4 and table rows 8+ retained.
    for col, label in [(0, 'Overall completion'), (2, 'Total tasks'), (4, 'Completed'), (6, 'Remaining')]:
        safe_write(ws, 3, col, label, styles.kpi_label)
    ws.write_formula('B4', overall_progress(first, last), styles.kpi_percent, 0)
    ws.write_formula('D4', f'=SUM(E{first}:E{last})', styles.kpi, total)
    ws.write_formula('F4', f'=SUM(B{first}:B{last})', styles.kpi, 0)
    ws.write_formula('H4', f'=SUM(G{first}:G{last})', styles.kpi, total)
    safe_write(ws, 3, 8, '', styles.kpi_label)
    ws.set_row(3, 42)
    safe_write(ws, 4, 0, 'Not applicable', styles.kpi_label)
    ws.write_formula('B5', f'=SUM(F{first}:F{last})', styles.kpi, 0)
    safe_write(ws, 4, 2, 'Checkbox conflicts', styles.kpi_label)
    ws.write_formula('D5', f'=SUM(H{first}:H{last})', styles.kpi, 0)
    merged_text(ws, 4, 4, 4, 5, 'Unassigned tasks are excluded from progress.', styles.small)
    merged_text(ws, 4, 6, 4, 7, 'Not assigned tasks', styles.kpi_label)
    ws.write_formula('I5', f'=SUM(E{first}:E{last})-SUM(C{first}:C{last})-SUM(F{first}:F{last})', styles.kpi, 0)
    safe_write(ws, 4, 9, '', styles.kpi_label)
    ws.conditional_format('D5', {'type': 'cell', 'criteria': '>', 'value': 0, 'format': styles.conflict_cf})
    ws.set_row(4, 30)
    merged_text(ws, 5, 0, 5, 9, '01  DESIGN WORKSTREAMS  |  Click a workstream to open its checklist.', styles.section)
    ws.set_row(5, 26)
    heading(ws, 6, ['Workstream', 'Complete', 'Applicable', 'Progress', 'Total tasks', 'N/A', 'Remaining', 'Conflicts', 'Responsibility', 'Task mode'], styles)
    explicit = {r.get('Level') for r in rows}
    for index, item in enumerate(workstreams, first):
        r = index - 1
        parity = r % 2
        level = item['level']
        internal_link(ws, r, 0, level, workstream_title(level), styles.links[parity])
        for col, address, cache in [(1, 'G2', 0), (2, 'H2', item['tasks']), (4, 'G4', item['tasks']),
                                    (5, 'H4', 0), (7, 'I4', 0)]:
            ws.write_formula(r, col, level_ref(level, address), styles.numbers[parity], cache)
        ws.write_formula(r, 3, f'=IF(C{index}=0,"N/A",B{index}/C{index})', styles.percentages[parity], 0)
        ws.write_formula(r, 6, f'=C{index}-B{index}', styles.numbers[parity], item['tasks'])
        basis = ('Standard workstream' if level in ('General Setup','Final Paperwork') else
                 'Filename evidence' if level in explicit or level == 'FT' else 'Provisional - verify')
        ws.write_comment(r, 0, 'Selection basis: ' + basis + '. Change responsibility and task mode on the workstream sheet.')
        ws.write_formula(r, 8, level_ref(level, 'B4'), styles.rows[parity], 'Assigned')
        ws.write_formula(r, 9, level_ref(level, 'E4'), styles.rows[parity], 'Individual Tasks')
        ws.set_row(r, 34)
    data_bar(ws, 3, 1)
    data_bar(ws, first-1, 3, last-1)
    ws.conditional_format(first-1, 7, last-1, 7, {'type': 'cell', 'criteria': '>', 'value': 0, 'format': styles.conflict_cf})
    ws.conditional_format(first-1, 0, last-1, 9, {'type': 'formula', 'criteria': f'=$I{first}="Not assigned"', 'format': styles.na_cf})
    ws.autofilter(6, 0, last-1, 9)
    ws.freeze_panes(7, 1)
    row = last + 1
    merged_text(ws, row, 0, row, 9, '02  PROJECT INFORMATION & SOURCE DOCUMENTS', styles.section)
    ws.set_row(row, 26)
    row += 1
    location = ' | '.join(info.get(key, {}).get('value','') for key in ('Project address','City / State / ZIP','County') if info.get(key, {}).get('value'))
    location = 'Location: ' + (location or 'Pending')
    merged_text(ws,row,0,row,9,location,styles.rows[row%2])
    ws.write_formula(row,0,location_formula(),styles.rows[row%2],location)
    ws.set_row(row,30); row += 1
    reports = [('Project Summary','Project metadata and document totals'),
               ('Information Review','Mapped fields, source references and warnings'),
               ('Document Inventory','Imported documents, source paths and duplicate review')]
    if has_findings:
        reports.append((findings_sheet_name(rows),'Secondary extracted values for designer verification'))
    for sheet, description in reports:
        internal_link(ws, row, 0, sheet, sheet, styles.link)
        merged_text(ws, row, 1, row, 9, description, styles.rows[row % 2])
        ws.set_row(row, 25)
        row += 1
    row += 1
    merged_text(ws, row, 0, row, 9,
                'Progress reflects assigned workstreams and effective task statuses. N/A and unassigned tasks are excluded. Bulk completion is a designer declaration, not independent verification or engineering approval.', styles.warning)
    ws.set_row(row, 38)
    ws.print_area(0, 0, row, 9)
    ws.activate()
