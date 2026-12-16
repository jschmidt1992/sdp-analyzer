"""Native checkbox checklist worksheets and extracted-design verification."""
import re
from order_spec_mappings import NOTE_LEVELS as ORDER_NOTE_LEVELS
from checklist import get_task_items, get_setup_level
from workbook_styles import (configure_sheet, heading, safe_write, merged_text,
                             internal_link, wrapped_height, data_bar, STEEL, TEAL)
from project_information import project_heading, identity_formula
from workbook_formulas import level_formulas, task_state, RESPONSIBILITIES, TASK_MODES

LEVEL_TITLES = {
    'General Setup': 'General Setup', 'SL1': 'Sublevel Design',
    'F1': 'Floor Framing', 'F2': 'Upper Floor Framing', 'FT': 'Floor Trusses',
    'S1': 'Wall Framing', 'S2': 'Upper Wall Framing',
    'R1': 'Roof Framing', 'R2': 'Upper Roof Framing',
    'Final Paperwork': 'Final Paperwork',
}
# Route notes by the mapped HSG label or source cell, not inferred engineering meaning.
NOTE_FIELDS = {'Foundation notes': 'General Setup', 'Floor notes': 'F1',
               'Wall notes': 'S1', 'Additional wall notes': 'S1',
               'Other notes': 'General Setup'}
NOTE_CELLS = {'J30': 'General Setup', 'J45': 'F1', 'J66': 'S1',
              'J82': 'S1', 'J120': 'General Setup'}
WIDTHS = [20, 54, 11, 11, 30, 19, 14, 14, 15]


def workstream_title(level):
    title = LEVEL_TITLES.get(level, level)
    return title if title == level else f'{level} | {title}'


def note_levels(item):
    levels = {NOTE_FIELDS.get(item[1])}
    if item[3] in ('Engineering Info', 'Additional Sales Support Notes'):
        levels = {ORDER_NOTE_LEVELS.get(item[1])}
    if str(item[3]).casefold().startswith('critical'):
        for cell in re.findall(r'[A-Z]+\d+', str(item[5]).upper()):
            levels.add(NOTE_CELLS.get(cell))
    levels.discard(None)
    return levels


def select_information(level, setup):
    criteria = [r for r in setup if len(r) >= 9 and r[0] != 'Special Notes'
                and get_setup_level(r[0]) == level]
    notes = [r for r in setup if len(r) >= 9 and r[0] == 'Special Notes'
             and level in note_levels(r)]
    return criteria, notes


def section(ws, row, label, styles):
    merged_text(ws, row, 0, row, 8, label, styles.section)
    ws.set_row(row, 25)


def information_table(ws, row, records, styles, empty_message):
    # Candidate verification is independent of task completion.
    heading(ws, row, ['Field', 'Extracted value / requirement', 'Verified', '',
                      'Review status', 'Source cell', '', '', ''], styles)
    merged_text(ws, row, 6, row, 8, 'Source document / path', styles.header)
    row += 1
    if not records:
        merged_text(ws, row, 0, row, 8, empty_message, styles.small)
        ws.set_row(row, 30)
        return row + 1
    first = row
    for i, item in enumerate(records):
        parity = i % 2
        fmt = styles.rows[parity]
        source = f'{item[7]} / {item[3]}\n{item[8] or ""}'
        safe_write(ws, row, 0, item[1], fmt)
        safe_write(ws, row, 1, item[2], fmt)
        ws.insert_checkbox(row, 2, False, styles.checks[parity])
        safe_write(ws, row, 3, '', fmt)
        pending = str(item[6]).startswith(('Missing / blank','Pending'))
        safe_write(ws, row, 4, 'Pending - not populated' if pending else item[6], fmt if pending else styles.warning)
        safe_write(ws, row, 5, item[5], fmt)
        merged_text(ws, row, 6, row, 8, source, fmt)
        ws.set_row(row, wrapped_height([item[1], item[2], item[6], item[5], source],
                                       [20, 54, 30, 19, 43], 38))
        row += 1
    ws.conditional_format(first, 0, row - 1, 8, {'type': 'formula',
                          'criteria': f'=LEFT($E{first+1},8)="Conflict"', 'format': styles.conflict_cf, 'stop_if_true': True})
    ws.conditional_format(first, 0, row - 1, 8, {'type': 'formula',
                          'criteria': f'=AND($C{first+1}=TRUE,$B{first+1}<>"")', 'format': styles.reviewed_cf})
    ws.conditional_format(first, 0, row - 1, 8, {'type': 'formula',
                          'criteria': f'=AND($C{first+1}=TRUE,$B{first+1}="")', 'format': styles.conflict_cf})
    return row


def create_level_sheet(wb, styles, level, project_name, setup, info=None):
    identity = project_heading(project_name, info or {})
    ws = wb.add_worksheet(level)
    configure_sheet(ws, identity, WIDTHS, TEAL if level not in ('General Setup', 'Final Paperwork') else STEEL, wide=True)
    merged_text(ws, 0, 0, 0, 5, workstream_title(level), styles.title)
    ws.set_row(0, 38)
    merged_text(ws, 1, 0, 1, 5, f'PROJECT {identity}  |  DESIGN & VERIFICATION', styles.subtitle)
    ws.write_formula(1,0,identity_formula("'Master Checklist'!B2", 'PROJECT ', '  |  DESIGN & VERIFICATION'),styles.subtitle,f'PROJECT {identity}  |  DESIGN & VERIFICATION')
    ws.set_row(1, 34)
    # Stable summary cells G2:H2:I2 retained for existing integrations.
    for col, label in enumerate(('Complete', 'Applicable', 'Progress'), 6):
        safe_write(ws, 0, col, label, styles.kpi_label)
    internal_link(ws, 2, 0, 'Master Checklist', 'Back to dashboard', styles.link)
    merged_text(ws, 2, 1, 2, 5, 'Extracted values are candidates; verify against original documents.', styles.warning)
    for col, label in enumerate(('Total tasks', 'N/A only', 'Conflicts'), 6):
        safe_write(ws, 2, col, label, styles.kpi_label)
    ws.set_row(2, 30)
    ws.set_row(3, 29)
    safe_write(ws, 3, 0, 'Responsibility', styles.label)
    safe_write(ws, 3, 1, RESPONSIBILITIES[0], styles.edit)
    ws.data_validation('B4', {'validate': 'list', 'source': list(RESPONSIBILITIES),
                             'ignore_blank': False, 'error_type': 'stop',
                             'input_title': 'Design responsibility',
                             'input_message': 'Not assigned excludes this entire workstream from your progress.'})
    merged_text(ws, 3, 2, 3, 3, 'Task mode', styles.label)
    merged_text(ws, 3, 4, 3, 5, TASK_MODES[0], styles.edit)
    ws.data_validation('E4', {'validate': 'list', 'source': list(TASK_MODES),
                             'ignore_blank': False, 'error_type': 'stop',
                             'input_title': 'Bulk task status',
                             'input_message': 'Complete All asserts all tasks are done. Individual Tasks restores checkbox selections.'})
    ws.write_comment('E4', 'Bulk modes change effective Status and progress only. They do not change individual checkboxes, notes, or source verification. Select Individual Tasks to restore individual selections. Not assigned takes precedence.')
    merged_text(ws, 4, 0, 4, 8, 'Bulk modes override Status and progress, not checkbox values. Return to Individual Tasks to restore your selections. Not assigned excludes this workstream.', styles.small)
    ws.set_row(4, 32)
    criteria, notes = select_information(level, setup)
    row = 5
    section(ws, row, '01  DESIGN CRITERIA', styles)
    row = information_table(ws, row + 1, criteria, styles,
                            'No mapped criteria for this workstream. Refer to Information Review and source documents.')
    row += 1
    section(ws, row, '02  SPECIAL DESIGN REQUIREMENTS', styles)
    row = information_table(ws, row + 1, notes, styles,
                            'No mapped special notes for this workstream. Confirm against project documents.')
    row += 1
    section(ws, row, '03  DESIGN CHECKLIST', styles)
    row += 1
    merged_text(ws, row, 0, row, 8, 'Individual Tasks: check Complete or N/A, never both. Bulk modes and responsibility override effective Status only. Verify every mandatory item before marking complete.', styles.small)
    ws.set_row(row, 29)
    row += 1
    header = row
    heading(ws, row, ['Task ID', 'Design task', 'Complete', 'N/A', 'Designer notes',
                      'Status', 'Designer', 'Date', 'Checked by'], styles)
    row += 1
    first = row + 1  # Excel row number.
    tasks = get_task_items(level)
    for i, (task_id, task) in enumerate(tasks):
        parity = i % 2
        safe_write(ws, row, 0, task_id, styles.centers[parity])
        if task.startswith("MANDATORY: "):
            ws.write_rich_string(
                row,
                1,
                styles.mandatory,
                "MANDATORY:",
                task[len("MANDATORY:"):],
                styles.rows[parity],
            )
        else:
            safe_write(ws, row, 1, task, styles.rows[parity])
        ws.insert_checkbox(row, 2, False, styles.checks[parity])
        ws.insert_checkbox(row, 3, False, styles.checks[parity])
        safe_write(ws, row, 4, '', styles.edits[parity])
        ws.write_formula(row, 5, task_state(row + 1), styles.centers[parity], 'Outstanding')
        safe_write(ws, row, 6, '', styles.edits[parity])
        safe_write(ws, row, 7, '', styles.dates[parity])
        safe_write(ws, row, 8, '', styles.edits[parity])
        ws.set_row(row, wrapped_height([task], [WIDTHS[1]], 32))
        row += 1
    last = row
    formulas = level_formulas(first, last)
    for cell, key, fmt, cache in [('G2', 'complete', styles.kpi, 0), ('H2', 'applicable', styles.kpi, len(tasks)),
                                  ('I2', 'progress', styles.kpi_percent, 0), ('G4', 'total', styles.kpi, len(tasks)),
                                  ('H4', 'na', styles.kpi, 0), ('I4', 'conflict', styles.kpi, 0)]:
        ws.write_formula(cell, formulas[key], fmt, cache)
    data_bar(ws, 1, 8)
    ws.conditional_format('I4', {'type': 'cell', 'criteria': '>', 'value': 0, 'format': styles.conflict_cf})
    for expr, fmt in [(f'=$F{first}="CONFLICT"', styles.conflict_cf),
                      (f'=OR($F{first}="N/A",$F{first}="Not assigned")', styles.na_cf),
                      (f'=$F{first}="Complete"', styles.done_cf)]:
        ws.conditional_format(first-1, 0, last-1, 8,
                              {'type': 'formula', 'criteria': expr, 'format': fmt, 'stop_if_true': True})
    ws.autofilter(header, 0, last-1, 8)
    # Freeze only the top progress summary: a variable-height criteria block must not occupy the entire viewport.
    ws.freeze_panes(5, 0)
    ws.repeat_rows(0, 4)
    row += 1
    section(ws, row, '04  DESIGN REVIEW & SIGN-OFF', styles)
    row += 1
    for label, c1, c2 in [('Designed by', 0, 1), ('Reviewed by', 3, 4), ('Review date', 6, 7)]:
        safe_write(ws, row, c1, label, styles.label)
        safe_write(ws, row, c2, '', styles.date if label == 'Review date' else styles.edit)
    ws.set_row(row, 30)
    row += 1
    safe_write(ws, row, 0, 'Design date', styles.label)
    safe_write(ws, row, 1, '', styles.date)
    merged_text(ws, row, 3, row, 8, 'Sign-off is a workflow record, not an engineering approval.', styles.small)
    ws.set_row(row, 28)
    ws.print_area(0, 0, row, 8)
    return {'level': level, 'tasks': len(tasks), 'first': first, 'last': last}
