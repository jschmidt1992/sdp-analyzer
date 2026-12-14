"""Shared presentation styles and safe worksheet writing for SDP workbooks."""
import math
import re
import textwrap

NAVY = '#19344A'
STEEL = '#365B73'
TEAL = '#268476'
INK = '#233849'
MUTED = '#536B7B'
WHITE = '#FFFFFF'
GRAY = '#E8EDF2'
STRIPE = '#F4F7F9'
EDIT = '#EAF3FA'
AMBER = '#FFF4D6'
GREEN = '#E1F3E9'
RED = '#FCE4E4'


class Styles:
    def __init__(self, workbook):
        self.wb = workbook
        base = {'font_name': 'Aptos', 'font_size': 11, 'font_color': INK,
                'valign': 'vcenter', 'text_wrap': True}
        def fmt(**props):
            return workbook.add_format({**base, **props})
        self.title = fmt(bg_color=NAVY, font_color=WHITE, bold=True, font_size=21)
        self.subtitle = fmt(bg_color=NAVY, font_color='#D5E2EB', font_size=11)
        self.section = fmt(bg_color=STEEL, font_color=WHITE, bold=True, font_size=12)
        self.header = fmt(bg_color=STEEL, font_color=WHITE, bold=True, align='center', bottom=1, bottom_color=NAVY)
        self.label = fmt(bg_color=GRAY, bold=True, font_color=MUTED)
        self.kpi_label = fmt(bg_color=GRAY, bold=True, font_color=STEEL, align='center')
        self.kpi = fmt(bg_color=STRIPE, bold=True, font_size=17, align='center', font_color=NAVY, num_format='0')
        self.kpi_percent = fmt(bg_color=STRIPE, bold=True, font_size=19, align='center', font_color=TEAL, num_format='0%')
        self.small = fmt(font_color=MUTED, font_size=10)
        self.mandatory = fmt(bold=True)
        self.warning = fmt(bg_color=AMBER, font_color='#765016')
        self.link = fmt(font_color='#21618C', underline=1, bold=True)
        self.edit = fmt(bg_color=EDIT, bottom=1, bottom_color='#B9CEDC')
        self.date = fmt(bg_color=EDIT, bottom=1, bottom_color='#B9CEDC', num_format='mm/dd/yyyy')
        self.done_cf = workbook.add_format({'bg_color': GREEN, 'font_color': '#145B45'})
        self.na_cf = workbook.add_format({'bg_color': GRAY, 'font_color': '#72828E'})
        self.conflict_cf = workbook.add_format({'bg_color': RED, 'font_color': '#9B2525', 'bold': True})
        self.reviewed_cf = workbook.add_format({'bg_color': GREEN, 'font_color': '#145B45'})
        self.rows = []
        self.centers = []
        self.numbers = []
        self.percentages = []
        self.checks = []
        self.edits = []
        self.dates = []
        self.links = []
        for fill in (WHITE, STRIPE):
            self.rows.append(fmt(bg_color=fill, bottom=1, bottom_color=GRAY))
            self.centers.append(fmt(bg_color=fill, align='center', bottom=1, bottom_color=GRAY))
            self.numbers.append(fmt(bg_color=fill, align='center', num_format='0', bottom=1, bottom_color=GRAY))
            self.percentages.append(fmt(bg_color=fill, align='center', num_format='0%', bottom=1, bottom_color=GRAY))
            self.checks.append(fmt(bg_color=EDIT, align='center', bottom=1, bottom_color=GRAY))
            self.edits.append(fmt(bg_color=EDIT, bottom=1, bottom_color=GRAY))
            self.dates.append(fmt(bg_color=EDIT, num_format='mm/dd/yyyy', bottom=1, bottom_color=GRAY))
            self.links.append(fmt(bg_color=fill, font_color='#21618C', underline=1, bold=True, bottom=1, bottom_color=GRAY))


def safe_write(ws, row, col, value, style=None):
    """Write literal imported text, never a formula or external hyperlink."""
    if value is None or value == '':
        return ws.write_blank(row, col, None, style)
    if isinstance(value, str):
        return ws.write_string(row, col, value[:32767], style)
    if isinstance(value, float) and not math.isfinite(value):
        return ws.write_string(row, col, str(value), style)
    if isinstance(value, (bool, int, float)):
        return ws.write(row, col, value, style)
    return ws.write_string(row, col, str(value)[:32767], style)


def merged_text(ws, r1, c1, r2, c2, value, style):
    """Keep formatting on merged cells and write their anchor as literal text."""
    if (r1, c1) != (r2, c2):
        ws.merge_range(r1, c1, r2, c2, '', style)
    safe_write(ws, r1, c1, value, style)


def wrapped_height(values, widths, minimum=24, maximum=409):
    lines = 1
    for value, width in zip(values, widths):
        text = str(value if value is not None else '')
        n = sum(max(1, len(textwrap.wrap(part, width=max(5, int(width * .88)),
                                         break_long_words=True, break_on_hyphens=False)))
                for part in text.split('\n'))
        lines = max(lines, n)
    return min(maximum, max(minimum, lines * 15 + 8))


def configure_sheet(ws, project_name, widths, tab_color=STEEL, wide=False):
    ws.hide_gridlines(2)
    ws.set_tab_color(tab_color)
    ws.set_zoom(85 if wide else 90)
    for column, width in enumerate(widths):
        ws.set_column(column, column, width)
    ws.set_default_row(22)
    ws.set_landscape()
    ws.set_paper(3 if wide else 1)  # US Tabloid for wide tables, US Letter for compact sheets.
    ws.fit_to_pages(1, 0)
    ws.set_margins(.3, .3, .45, .45)
    # Excel header/footer strings use & control codes. Escape project text.
    project = re.sub(r'[\r\n\t]+', ' ', str(project_name))[:70].replace('&', '&&')
    ws.set_header('&LSDP | Structural Design&R' + project, {'margin': .2})
    ws.set_footer('&LProject ' + project + '&C&A&RPage &P of &N', {'margin': .2})


def heading(ws, row, values, styles):
    for col, value in enumerate(values):
        safe_write(ws, row, col, value, styles.header)
    ws.set_row(row, 30)


def internal_link(ws, row, col, sheet, label, style, cell='A1'):
    target = sheet.replace("'", "''")
    ws.write_url(row, col, f"internal:'{target}'!{cell}", style, label)


def data_bar(ws, row1, col, row2=None):
    ws.conditional_format(row1, col, row1 if row2 is None else row2, col,
                          {'type': 'data_bar', 'bar_color': TEAL,
                           'min_type': 'num', 'min_value': 0,
                           'max_type': 'num', 'max_value': 1,
                           'bar_solid': True})
