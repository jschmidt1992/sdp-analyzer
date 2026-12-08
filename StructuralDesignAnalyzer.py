
"""Structural Design Project Analyzer v0.6.4: ZIP inventory and HSG workbook extraction."""

import hashlib
import io
import re
import threading
import zipfile
from collections import Counter, defaultdict
from pathlib import Path, PurePosixPath
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import DataBarRule
from openpyxl.workbook.properties import CalcProperties


VERSION = '0.6.4'

HEADERS = [
    'Category', 'Level', 'Stage', 'Filename', 'Folder', 'Extension',
    'Size (KB)', 'Document Status', 'Duplicate Status', 'SHA256',
    'Path Within ZIP'
]

VOID_PARTS = {
    'void', 'superseded', 'obsolete', 'archive', 'archived', 'old'
}

LEVEL_PATTERN = re.compile(
    r'(?<![A-Z0-9])(SL\d+|F\d+|S\d+|R\d+)(?![A-Z0-9])',
    re.I
)


# ============================================================
# PROJECT FILE CLASSIFICATION
# ============================================================

def is_calcs_folder(name):
    """Normalize calculation folder names."""
    normalized = re.sub(r'[^a-z0-9]', '', name.casefold())

    return normalized in {
        'calcs', 'sdcalcs', 'calculations', 'sdcalculations'
    }


def allowed_path(parts):
    """Parts are relative to the project root, including filename."""
    folders = parts[:-1]

    if any(part.casefold() in VOID_PARTS for part in folders):
        return False

    if len(folders) <= 1:
        return True

    # One additional nested calculation folder under Shop Drawings.
    return (
        len(folders) == 2
        and re.sub(
            r'[^a-z0-9]', '', folders[0].casefold()
        ) == 'shopdrawings'
        and is_calcs_folder(folders[1])
    )


def classify(filename, folder):
    """Filename/folder heuristics only. Never imply engineering approval."""

    n = filename.casefold()
    stem = Path(n).stem

    explicit = LEVEL_PATTERN.search(stem)
    level = explicit.group(1).upper() if explicit else ''

    floor_match = re.search(
        r'(?<!\w)(1st|first|2nd|second|3rd|third)[ _-]*floor\b',
        stem
    )

    floor_num = (
        {
            '1st': 1,
            'first': 1,
            '2nd': 2,
            'second': 2,
            '3rd': 3,
            'third': 3
        }.get(floor_match.group(1))
        if floor_match else None
    )

    is_wall = bool(re.search(
        r'(?:ext(?:erior)?|int(?:erior)?)[ _-]*walls?\b'
        r'|wall[ _-]*components?\b'
        r'|wall[ _-]*panels?\b'
        r'|^components?\b',
        stem
    ))

    is_floor = bool(re.search(
        r'floor[ _-]*(?:framing|layout|joists?|trusses?|calcs?|calculations)'
        r'|(?:floor|joist)[ _-]*framing',
        stem
    ))

    is_roof = bool(re.search(
        r'roof[ _-]*(?:truss|framing|layout|calc)'
        r'|truss[ _-]*(?:layout|drawing)',
        stem
    ))

    if not level and floor_num:
        if is_wall:
            level = f'S{floor_num}'
        elif is_floor:
            level = f'F{floor_num}'

        # Cutting reports and ambiguous floor-named files remain General.

    if re.search(r'packing[ _-]*list', n):
        return 'Packing List', level, 'Production'

    if 'drj' in n and 'placement' in n:
        return 'DRJ Placement', level, 'Setup / Design'

    if 'hsg' in n:
        return 'HSG', level, 'Setup / Production'

    if 'order' in n and ('spec' in n or 'specification' in n):
        return 'Order Specifications', level, 'Setup'

    if re.search(r'(?:^|[ _-])c(?:[ _-](?:apk|rev\w*))?$', stem):
        return 'C Plans', level, 'Setup / Design'

    if 'drj' in n or 'sealed' in n or 'unsealed' in n:
        return 'DRJ / Engineering', level, 'Setup / Design'

    if 'check' in n and 'list' in n:
        return 'Checklist', level, 'Design'

    if re.search(r'\babic\b', stem):
        return 'ABIC Documentation', level, 'Setup / Production'

    if 'jobsite' in n or 'job site' in n:
        return 'Jobsite Information', level, 'Production'

    if re.search(r'\blabor\b', stem):
        return 'Labor Information', level, 'Production'

    if re.search(r'\bvc\b', stem):
        return 'VC Documentation', level, 'Unassigned'

    if 'quote' in n or 'quotation' in n:
        return 'Quotes', level, 'Setup / Production'

    if 'mitek viewer' in n or Path(n).suffix == '.mmdl':
        return 'MiTek Model', level, 'Design'

    if 'rxnsum' in n or 'reaction summary' in n:
        return 'Reaction Summary', level, 'Design'

    if 'eave sheathing' in n:
        return 'Roof Material Calculations', level or 'R1', 'Design / Production'

    if 'header' in n or 'beam calc' in n:
        return 'Header / Beam Calculations', level, 'Design'

    if any(is_calcs_folder(part) for part in PurePosixPath(folder).parts):
        return 'Structural Calculations', level, 'Design'

    if 'crew list' in n or 'crew hour' in n:
        return 'Crew Information', level, 'Production'

    if 'material' in n or 'matsum' in n:
        return 'Materials / BOM', level, 'Production'

    if 'truss' in n:
        return 'Truss Documentation', level, 'Design / Production'

    if 'rake' in n:
        return 'Rake Documentation', level, 'Production'

    if 'cutting' in n:
        return 'Cutting Reports', level, 'Production'

    if is_wall or 'components' in n:
        return 'Wall / Component Drawings', level, 'Design / Production'

    if is_floor:
        return 'Floor Framing Documentation', level, 'Design / Production'

    if is_roof:
        return 'Roof Framing Documentation', level, 'Design / Production'

    if 'stairs' in n:
        return 'Stair Documentation', level, 'Design / Production'

    if 'window' in n or 'door' in n or 'waudena' in n:
        return 'Windows / Doors', level, 'Setup / Production'

    if level:
        return 'Structural Level Drawing', level, 'Design / Production'

    return 'Other Document', '', 'Unassigned'


# ============================================================
# ZIP ANALYSIS
# ============================================================

def analyze_zip(path):
    rows = []
    hashes = defaultdict(list)

    with zipfile.ZipFile(path) as z:

        if z.testzip() is not None:
            raise ValueError(
                'ZIP contains a damaged member. No inventory was generated.'
            )

        files = [i for i in z.infolist() if not i.is_dir()]

        paths = [
            PurePosixPath(i.filename.replace('\\', '/')).parts
            for i in files
        ]

        # ZIPs created from a project folder usually have a
        # common wrapper directory.
        wrapper = bool(
            paths and all(
                len(parts) >= 2 and parts[0] == paths[0][0]
                for parts in paths
            )
        )

        for item, raw_parts in zip(files, paths):

            parts = raw_parts[1:] if wrapper else raw_parts

            if not parts or not allowed_path(parts):
                continue

            internal = item.filename.replace('\\', '/')
            filename = parts[-1]
            folder = '/'.join(parts[:-1]) or 'Project Root'

            category, level, stage = classify(filename, folder)

            void = bool(
                set(x.lower() for x in parts[:-1]) & VOID_PARTS
            )

            # Content hashes identify identical copies.
            # No file is extracted.
            h = hashlib.sha256()

            with z.open(item) as src:
                for block in iter(
                    lambda: src.read(1024 * 1024), b''
                ):
                    h.update(block)

            digest = h.hexdigest()
            idx = len(rows)

            hashes[digest].append(idx)

            rows.append({
                'Category': category,
                'Level': level or 'General',
                'Stage': stage,
                'Filename': filename,
                'Folder': folder,
                'Extension': Path(filename).suffix.lower(),
                'Size (KB)': round(item.file_size / 1024, 1),
                'Document Status': (
                    'Review: void/superseded folder'
                    if void else
                    'Candidate: verify revision'
                ),
                'Duplicate Status': '',
                'SHA256': digest,
                'Path Within ZIP': internal
            })

    for indices in hashes.values():

        if len(indices) > 1:
            for i in indices:
                rows[i]['Duplicate Status'] = (
                    f'Identical content ({len(indices)} copies)'
                )
        else:
            rows[indices[0]]['Duplicate Status'] = 'Unique content'

    # Different content with the same filename is a possible
    # revision conflict.
    by_name = defaultdict(set)

    for row in rows:
        by_name[row['Filename'].lower()].add(row['SHA256'])

    for row in rows:
        if len(by_name[row['Filename'].lower()]) > 1:
            row['Duplicate Status'] += '; same name, different content'

    return rows


# ============================================================
# HSG WORKBOOK EXTRACTION
# ============================================================

# Conservative, review-only extraction from HSG Excel sheets.
# Extract labeled adjacent values, not engineering interpretations.

HSG_SHEET_WORDS = (
    'critical', 'production', 'homebuyer', 'selection'
)

HSG_KEYWORDS = (
    'foundation', 'basement', 'crawl', 'slab', 'floor', 'joist',
    'wall', 'stud', 'roof', 'truss', 'pitch', 'sheathing', 'subfascia',
    'stair', 'beam', 'header', 'garage', 'window', 'door', 'anchor',
    'plate', 'snow', 'wind', 'load', 'code', 'city', 'state',
    'county', 'builder', 'job', 'project', 'set date', 'crew',
    'crane', 'trailer', 'boot', 'rake', 'notes'
)

HSG_HEADERS = [
    'Document',
    'Worksheet',
    'Label Cell',
    'Label',
    'Value Cell',
    'Extracted Value',
    'Review Status',
    'Source Path'
]

SETUP_HEADERS = [
    'Category',
    'Field / Label',
    'Value',
    'Worksheet',
    'Label Cell',
    'Value Cell',
    'Confidence',
    'Source Document',
    'Source Path'
]

SETUP_FIELDS = {
    'Foundation': (
        'foundation', 'basement', 'crawlspace', 'slab', 'footing'
    ),
    'Floor Framing': (
        'floor', 'joist', 'bearing', 'beam', 'girder'
    ),
    'Wall Framing': (
        'wall', 'stud', 'sheathing', 'plate', 'header'
    ),
    'Roof Framing': (
        'roof', 'truss', 'pitch', 'heel', 'subfascia'
    ),
    'Openings / Stairs': (
        'stair', 'window', 'door', 'opening'
    ),
    'Loads / Codes': (
        'load', 'snow', 'wind', 'code'
    ),
    'Project': (
        'builder', 'county', 'city', 'state', 'job', 'project'
    ),
    'Special Conditions': (
        'anchor', 'hold down', 'hold-down', 'special', 'note'
    ),
}


def setup_category(label):
    text = label.casefold()

    for category, terms in SETUP_FIELDS.items():
        if any(term in text for term in terms):
            return category

    return None


CRITICAL_FIELDS = [
    (
        'Foundation', 'Foundation type',
        'G19', 'Foundation Type', ['P19']
    ),
    (
        'Foundation', 'Foundation thickness',
        'G20', 'Foundation Thickness', ['P20']
    ),
    (
        'Foundation', 'Foundation height',
        'G21', 'Foundation Height', ['P21']
    ),
    (
        'Floor Framing', 'Floor system',
        'G37', 'Floor System', ['M37', 'P37']
    ),
    (
        'Wall Framing', 'Wall height',
        'G52', 'Wall Heights', ['M52', 'P52']
    ),
    (
        'Openings / Stairs', 'Window height',
        'G53', 'Window Height', ['M53', 'P53']
    ),
    (
        'Wall Framing', 'Wall sheathing',
        'G59', 'Wall Sheathing', ['P59']
    ),
    (
        'Special Notes', 'Foundation notes',
        'G30', 'Notes', ['J30']
    ),
    (
        'Special Notes', 'Floor notes',
        'G45', 'Notes', ['J45']
    ),
    (
        'Special Notes', 'Wall notes',
        'G66', 'Notes', ['J66']
    ),
    (
        'Special Notes', 'Additional wall notes',
        'G82', 'Notes', ['J82']
    ),
    (
        'Special Notes', 'Other notes',
        'G120', 'Notes', ['J120']
    ),
]


def norm_label(value):
    return re.sub(
        r'[^a-z0-9]+',
        ' ',
        str(value or '').lower()
    ).strip()


def critical_candidates(sheet, filename, source):

    output = []

    for category, field, label_cell, expected, candidates in CRITICAL_FIELDS:

        actual = norm_label(sheet[label_cell].value)

        if norm_label(expected) not in actual:
            output.append([
                category, field, '', sheet.title, label_cell, '',
                'Label mismatch - review', filename, source
            ])
            continue

        values = [
            (c, str(sheet[c].value).strip())
            for c in candidates
            if sheet[c].value not in (None, '')
        ]

        if not values:
            output.append([
                category, field, '', sheet.title, label_cell,
                ', '.join(candidates),
                'Missing / blank', filename, source
            ])
            continue

        address, value = values[0]

        status = (
            'Conflict - review'
            if len(set(v for _, v in values)) > 1
            else 'Candidate - designer verify'
        )

        output.append([
            category, field, value[:800], sheet.title,
            label_cell, address, status, filename, source
        ])

    # Deduplicate identical notes without losing their
    # original source coordinates.
    seen = {}
    deduped = []

    for r in output:

        if (
            r[0] == 'Special Notes'
            and r[2]
            and r[6] == 'Candidate - designer verify'
        ):

            key = norm_label(r[2])

            if key in seen:
                existing = deduped[seen[key]]
                existing[4] += '; ' + r[4]
                existing[5] += '; ' + r[5]
                existing[6] = 'Consolidated duplicate - designer verify'
                continue

            seen[key] = len(deduped)

        deduped.append(r)

    return deduped


def extract_hsg(path, inventory_rows):
    """Read HSG .xlsm/.xlsx from ZIP; never execute macros or write source."""

    findings = []
    issues = []
    setup = []

    candidates = [
        r for r in inventory_rows
        if r['Category'] == 'HSG'
        and r['Extension'] in ('.xlsm', '.xlsx')
    ]

    if not candidates:
        issues.append(
            'No HSG Excel workbook found in scanned folders; '
            'HSG PDFs are not parsed.'
        )
        return findings, issues, setup

    with zipfile.ZipFile(path) as archive:

        for entry in candidates:

            source = entry['Path Within ZIP']

            try:

                info = archive.getinfo(source)

                if info.file_size > 80 * 1024 * 1024:
                    issues.append(
                        source + ': exceeds 80 MB uncompressed safety limit.'
                    )
                    continue

                content = archive.read(info)

                book = load_workbook(
                    io.BytesIO(content),
                    read_only=True,
                    data_only=True,
                    keep_links=False
                )

                try:

                    for sheet in book:

                        if 'critical' in sheet.title.casefold():

                            setup.extend(
                                critical_candidates(
                                    sheet,
                                    entry['Filename'],
                                    source
                                )
                            )

                            sheathing = next(
                                (
                                    r for r in setup
                                    if r[1] == 'Wall sheathing'
                                    and r[8] == source
                                ),
                                None
                            )

                            if (
                                sheathing
                                and sheathing[6] == 'Missing / blank'
                                and 'Production' in book.sheetnames
                            ):

                                prod = book['Production']

                                if (
                                    'sheathing' in norm_label(prod['I28'].value)
                                    and prod['J28'].value not in (None, '')
                                ):
                                    sheathing[2] = str(prod['J28'].value)
                                    sheathing[3] = 'Production'
                                    sheathing[4] = 'I28'
                                    sheathing[5] = 'J28'
                                    sheathing[6] = (
                                        'Secondary Production source - designer verify'
                                    )

                            continue

                        if not any(
                            word in sheet.title.casefold()
                            for word in HSG_SHEET_WORDS
                        ):
                            continue

                        if sheet.max_row and sheet.max_row > 15000:
                            issues.append(
                                source + ' / ' + sheet.title
                                + ': sheet too large; skipped.'
                            )
                            continue

                        for row in sheet.iter_rows(
                            min_row=1,
                            max_row=min(sheet.max_row or 1, 15000),
                            max_col=min(sheet.max_column or 1, 60)
                        ):

                            for pos, cell in enumerate(row[:-1]):

                                label = cell.value

                                if not isinstance(label, str):
                                    continue

                                label = label.strip()

                                if not (3 <= len(label) <= 100):
                                    continue

                                if not any(
                                    word in label.casefold()
                                    for word in HSG_KEYWORDS
                                ):
                                    continue

                                neighbor = row[pos + 1]
                                value = neighbor.value

                                if value is None or value == '':
                                    continue

                                if isinstance(value, str) and value.lstrip().startswith('='):
                                    # Preserve original extraction safety behavior.
                                    value = "'" + value

                                if isinstance(value, str) and len(value) > 600:
                                    value = value[:600] + ' [truncated]'

                                findings.append([
                                    entry['Filename'],
                                    sheet.title,
                                    cell.coordinate,
                                    label,
                                    neighbor.coordinate,
                                    str(value),
                                    'Candidate - designer verification required',
                                    source
                                ])

                                if len(findings) >= 3000:
                                    issues.append(
                                        'Reached 3000 extracted entries; '
                                        'remaining cells skipped.'
                                    )
                                    return findings, issues, setup

                finally:
                    book.close()

            except Exception as exc:
                issues.append(
                    source + ': could not read HSG ('
                    + str(exc)[:180] + ')'
                )

    if not findings:
        issues.append(
            'No adjacent labeled values found; '
            'layout may use merged or distant fields.'
        )

    return findings, issues, setup


# ============================================================
# EXCEL UTILITIES
# ============================================================

def set_safe_value(cell, value):
    """
    Write a literal value to an Excel cell.

    External data must never be interpreted as an Excel formula.
    Internally generated formulas should be assigned directly
    to cells instead of using this function.
    """

    cell.value = value

    if isinstance(value, str):
        cell.data_type = 's'

    return cell


def append_safe_row(ws, values):
    """
    Append a row containing literal values.

    This prevents filenames, project names, and HSG values from
    accidentally becoming executable Excel formulas.
    """

    values = list(values)

    ws.append(values)

    row_number = ws.max_row

    for column_number, value in enumerate(values, 1):

        if isinstance(value, str):
            ws.cell(
                row=row_number,
                column=column_number
            ).data_type = 's'


def enable_recalculation(wb):
    """
    Request a full automatic recalculation when opened in Excel.
    """

    wb.calculation = CalcProperties(
        calcMode='auto',
        fullCalcOnLoad=True,
        forceFullCalc=True
    )


def format_sheet(ws, widths):
    """
    Apply worksheet formatting only.

    IMPORTANT:
    Do not change cell data types here.

    The v0.6.1 implementation converted every string to a
    literal string, including valid Excel formulas.
    """

    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions

    for cell in ws[1]:

        cell.fill = PatternFill(
            'solid',
            fgColor='1F4E78'
        )

        cell.font = Font(
            bold=True,
            color='FFFFFF'
        )

        cell.alignment = Alignment(
            wrap_text=True
        )

    for i, width in enumerate(widths, 1):
        ws.column_dimensions[
            get_column_letter(i)
        ].width = width


# ============================================================
# INVENTORY WORKBOOK EXPORT
# ============================================================

def export_workbook(
    rows,
    output,
    project_name,
    findings=None,
    issues=None,
    setup=None
):

    wb = Workbook()

    enable_recalculation(wb)

    # Document Inventory
    ws = wb.active
    ws.title = 'Document Inventory'

    append_safe_row(ws, HEADERS)

    for r in rows:
        append_safe_row(ws, [r[h] for h in HEADERS])

    format_sheet(
        ws,
        [28, 14, 22, 55, 58, 14, 14, 33, 40, 68, 90]
    )

    # Project Summary
    summary = wb.create_sheet('Project Summary')

    append_safe_row(summary, ['Metric', 'Value'])
    append_safe_row(summary, ['Project archive', project_name])
    append_safe_row(summary, ['Total files', len(rows)])

    append_safe_row(summary, [
        'Flagged void/superseded',
        sum(
            'void/superseded' in r['Document Status']
            for r in rows
        )
    ])

    append_safe_row(summary, [
        'Files with identical copies',
        sum(
            'Identical content' in r['Duplicate Status']
            for r in rows
        )
    ])

    append_safe_row(summary, [
        'Files with same-name conflicts',
        sum(
            'different content' in r['Duplicate Status']
            for r in rows
        )
    ])

    append_safe_row(summary, ['', ''])
    append_safe_row(summary, ['Category', 'Files'])

    for name, count in sorted(
        Counter(r['Category'] for r in rows).items()
    ):
        append_safe_row(summary, [name, count])

    format_sheet(summary, [42, 70])

    # Level Summary
    levels = wb.create_sheet('Level Summary')

    append_safe_row(
        levels,
        ['Level', 'Files', 'Categories']
    )

    for level in sorted(set(r['Level'] for r in rows)):

        subset = [
            r for r in rows
            if r['Level'] == level
        ]

        append_safe_row(levels, [
            level,
            len(subset),
            ', '.join(
                sorted(set(r['Category'] for r in subset))
            )
        ])

    format_sheet(levels, [18, 15, 100])

    # Project Setup Information
    project_setup = wb.create_sheet(
        'Project Setup Information',
        0
    )

    append_safe_row(project_setup, SETUP_HEADERS)

    for item in (setup or []):
        append_safe_row(project_setup, item)

    format_sheet(
        project_setup,
        [23, 46, 60, 27, 16, 16, 36, 35, 85]
    )

    # HSG Findings
    hsg = wb.create_sheet('HSG Findings')

    append_safe_row(hsg, HSG_HEADERS)

    for finding in (findings or []):
        append_safe_row(hsg, finding)

    format_sheet(
        hsg,
        [40, 27, 17, 48, 17, 58, 45, 90]
    )

    # Extraction Notes
    review = wb.create_sheet('Extraction Notes')

    append_safe_row(review, ['Review / Limitation'])

    for issue in (issues or ['No extraction warnings reported.']):
        append_safe_row(review, [issue])

    append_safe_row(review, [
        'Critical Information uses nearby-cell candidates; '
        'verify every value and its source location.'
    ])

    append_safe_row(review, [
        'HSG Findings contains secondary Production '
        'and Homebuyer Selection candidates.'
    ])

    append_safe_row(review, [
        'Formula caches may be blank or stale; '
        'original HSG is not modified.'
    ])

    append_safe_row(review, [
        'No PDF or visual plan interpretation.'
    ])

    format_sheet(review, [110])

    wb.save(output)


# ============================================================
# STRUCTURAL DESIGN CHECKLIST TASKS
# ============================================================

# Prototype checklist only.
# Replace with the approved 2026 checklist before production use.

TASKS = {
    'General Setup': [
        'Start new MiTek project: job information, building code settings, level parameters',
        'Draw foundation, bearing centerlines and foundation drops',
        'Draw first-level walls, doors, windows and openings',
        'Add toilets, showers and tubs',
        'Compare foundation with wall layout; note cantilevers',
        'Add ship-loose window schedule',
        'Add window labels',
        'Add room labels',
        'Verify kitchen and bath cabinet layouts and kitchen window centerline',
        'Add tub, shower and range vent stud bays',
        'Calculate stairs and draw stair lines',
        'Dimension exterior and interior layout',
        'Enter floor deck/slab on floor level',
        'Add roof and ceiling planes',
        'Adjust wall heights for sunken areas, tall walls, truss tails and garage rake conditions',
    ],
    'R1': [
        'Verify building codes, county loads, shingle weight, roof sheathing and subfascia',
        'Confirm truss job properties match design criteria and job information',
        'Add/cut roof planes and verify bearing locations and sizes',
        'Add ceiling planes or worklines for transitions',
        'Add ledgers as needed',
        'Add/verify overhang and overall dimensions',
        'Add trusses; review gables, eyebrow monos, openings, piggybacks and valley decking',
        'Test difficult girders, trays and ledger conditions',
        'Adjust trusses for chimneys, skylights, lighting and venting',
        'Dimension unusual truss spacing',
        'Set truss bearing, loading and unique conditions including collector/drag and porch wind loads',
        'Adjust truss properties, entity types and labels; resequence',
        'Structure difficult trusses; review uplift, hold-downs, GB/GT sheathing, valleys and piggybacks',
        'Add truss hangers',
        'Add rakes; review cantilevered rakes over 12 inches',
        'Add truss spacing and dimensions to layout',
        'Add installation details, heel heights, A-end indicators, crew notes and vault indicators',
        'Add truss schedule',
        'Add hanger schedule',
        'Add hold-down schedule',
        'Enter eave sheathing on packing list, table and layout',
        'Clean roof drawing labels and detail markers',
        'Create perspective collection',
        'Create R1 layout and title block',
    ],
    'F1': [
        'Verify floor area against wall layout',
        'Verify bearing locations and beam centerlines',
        'Add midspan bridging centerlines when applicable',
        'Locate plumbing drains and avoid ply lines on plumbing',
        'Lay out floor panels',
        'Verify stair floor opening and headroom',
        'Dimension floor layout',
        'Draw landing and beam panels where applicable',
        'Generate joists',
        'Modify framing: rim intersections, basement windows, plumbing clearances, point-load and end blocking',
        'Double joists as required by span; retain joist, header and beam calculations',
        'Add basement and porch beams',
        'Dimension offset joists and blocking',
        'Add plan notes: ship loose, sheathing laps, stair ply, special grade, assembled beams and insulation',
        'Check interferences',
        'Add joist hangers and floor ties',
        'Panelize floor deck',
        'Renumber panels',
        'Check piece association',
        'Add details for box sills, stair panels and cantilevers',
        'Add joist and hanger schedules; check material and lengths',
        'Group joist labels',
        'Clean floor drawing',
        'Add title block',
    ],
    'FT': [
        'Verify floor-truss job codes and loading',
        'Set floor-truss level wall height and single top plate',
        'Verify floor area against wall layout',
        'Verify floor-truss bearing and required beams or solid walls',
        'Verify floor container size, spacing and loading',
        'Verify drains and no-ply plumbing lines',
        'Verify stair floor opening and headroom',
        'Lay out floor panel lines',
        'Enter chases with bearing clearances',
        'Note recessed shower locations',
        'Dimension floor panel layout',
        'Draw landing and beam panels',
        'Enter floor trusses; verify length, gaps, common end, end details and bearings',
        'Adjust truss locations, girders, stair starts and special spacing; consider firestop requirements',
        'Add end floor trusses for blocking',
        'Label and resequence floor trusses',
        'Design floor trusses: webs, end verticals and top chord panels',
        'Add filler walls at parallel supports and panel production notes',
        'Add point-load transfer blocks',
        'Dimension offsets and upright blocks',
        'Review cut floor cassettes',
        'Group floor truss labels',
        'Align labels for readability',
        'Add nondynamic truss list',
        'Add material and filler wall lists',
        'Add layout details',
        'Add ship-loose, sheathing, stair and beam-symbol notes',
        'Clean floor-truss drawing',
        'Create FT sheet and title block',
        'Recheck floor trusses before printing',
        'Create shop and engineering drawings',
        'Create TRE files',
        'Create reaction and material summary reports',
    ],
    'S1': [
        'Enter global stud start',
        'Reverse walls for readable labels',
        'Calculate window headers and update properties',
        'Add extra studs and beam pockets',
        'Split walls for shipping and panel length limits',
        'Flip corners according to set and crane location',
        'Resequence walls',
        'Edit elevations: corners, plate/sheathing laps, splices and shaped-window inserts',
        'Add beam numbers',
        'Add beam schedule',
        'Modify architectural inserts sheet if applicable',
        'Add applicable portal, TP37, garage sill and bay details',
        'Add panel schedule',
        'Clean drawings; verify 3D plate laps and wall backers',
        'Reference trusses and joists to 3D; verify continuous load path',
        'Recheck floor checklist after wall work',
        'Create S1 layout and title block',
    ],
    'Final Paperwork': [
        'STOP FOR CHECK before final paperwork',
        'Print R sheets',
        'Create roof-truss shop and engineering drawings',
        'Create roof-truss TRE files',
        'Create roof-truss reaction and material summaries',
        'Print F sheets',
        'Create TigerStop file',
        'Recheck floor trusses before printing',
        'Print FT sheets',
        'Create floor-truss shop and engineering drawings',
        'Create floor-truss TRE files',
        'Create floor-truss reaction and material summaries',
        'Print S sheets',
        'Print wall elevations',
        'Print component reports',
        'Print cutting report',
        'Print header list and compare openings against quotes',
    ],
}

# Upper-level checklists reuse the corresponding 2026 workstream.
# Designer should mark nonapplicable tasks accordingly.
TASKS['F2'] = list(TASKS['F1'])
TASKS['S2'] = [task.replace('Create S1 layout and title block', 'Create S2 layout and title block') for task in TASKS['S1']]
TASKS['R2'] = list(TASKS['R1'])
TASKS['SL1'] = ['Draw SL1 walls, beams and recessed lighting']

# ============================================================
# STRUCTURAL DESIGN WORKBOOK EXPORT
# ============================================================

def create_design_workbook(
    rows,
    output,
    project_name,
    findings=None,
    issues=None,
    setup=None
):

    setup = setup or []

    wb = Workbook()

    enable_recalculation(wb)

    # --------------------------------------------------------
    # MASTER CHECKLIST AND PROJECT SUMMARY
    # --------------------------------------------------------

    master = wb.active
    master.title = 'Master Checklist'

    summary = wb.create_sheet('Project Summary')

    for row in [
        ('Field', 'Value'),
        ('Project ZIP', project_name),
        ('Files scanned', len(rows)),
        ('HSG mapped fields', len(setup)),
        ('Design criteria', 'Not verified'),
        (
            'Checklist',
            'CHECK LIST-2026 tasks (grouped by workstream); designer verification required'
        )
    ]:
        append_safe_row(summary, row)

    format_sheet(summary, [34, 86])

    # Determine which structural levels are present.
    explicit = {
        r['Level']
        for r in rows
        if r['Level'] in TASKS
    }

    levels = ['General Setup'] + [
        x for x in ('SL1', 'F1', 'F2', 'S1', 'S2', 'R1', 'R2')
        if x in explicit
    ]

    if len(levels) == 1:
        # Provisional levels when drawings cannot be classified.
        levels += ['F1', 'S1', 'R1']

    floor_truss_evidence = any(
        ('floor truss' in r['Filename'].casefold() or r['Level'] == 'FT')
        for r in rows
    )
    if floor_truss_evidence and 'FT' not in levels:
        levels.append('FT')
    levels.append('Final Paperwork')
    cat_level = {
        'Foundation': 'General Setup',
        'Floor Framing': 'F1',
        'Wall Framing': 'S1',
        'Openings / Stairs': 'S1'
    }

    # --------------------------------------------------------
    # INDIVIDUAL STRUCTURAL LEVEL WORKSHEETS
    # --------------------------------------------------------

    for level in levels:

        ws = wb.create_sheet(level)

        append_safe_row(ws, [
            'Project information',
            'Value',
            'Source document',
            'Source cell',
            'Review status'
        ])

        # Insert extracted HSG setup information as literal text.
        for r in setup:

            if len(r) >= 9 and cat_level.get(r[0]) == level:

                append_safe_row(ws, [
                    r[1],
                    r[2],
                    r[7] + ' / ' + r[3],
                    r[5],
                    r[6]
                ])

        append_safe_row(ws, ['', '', '', '', ''])

        append_safe_row(ws, [
            'Checklist item',
            'Status',
            'Designer notes',
            '',
            ''
        ])

        first = ws.max_row + 1

        # Insert checklist tasks.
        for task in TASKS[level]:

            append_safe_row(ws, [
                task,
                'Not Started',
                '',
                '',
                ''
            ])

        last = ws.max_row

        # ----------------------------------------------------
        # CHECKLIST STATUS VALIDATION
        # ----------------------------------------------------

        dv = DataValidation(
            type='list',
            formula1='"Not Started,In Progress,Complete,Not Applicable"',
            allow_blank=False
        )

        dv.showErrorMessage = True
        dv.errorStyle = 'stop'
        dv.errorTitle = 'Invalid checklist status'
        dv.error = 'Please select a status from the dropdown list.'

        dv.showInputMessage = True
        dv.promptTitle = 'Checklist Status'
        dv.prompt = 'Select the current status of this task.'

        ws.add_data_validation(dv)

        dv.add(f'B{first}:B{last}')

        # ----------------------------------------------------
        # LEVEL PROGRESS FORMULAS
        #
        # IMPORTANT:
        # Assign these formulas directly to the worksheet.
        # Do not use append_safe_row() or set_safe_value().
        # ----------------------------------------------------

        ws['G1'] = 'Complete'
        ws['H1'] = 'Applicable'
        ws['I1'] = 'Progress'

        ws['G2'] = (
            f'=COUNTIF(B{first}:B{last},"Complete")'
        )

        ws['H2'] = (
            f'=COUNTA(A{first}:A{last})'
            f'-COUNTIF(B{first}:B{last},"Not Applicable")'
        )

        ws['I2'] = '=IF(H2=0,0,G2/H2)'

        ws['I2'].number_format = '0%'

        ws.conditional_formatting.add(
            'I2',
            DataBarRule(
                start_type='num',
                start_value=0,
                end_type='num',
                end_value=1,
                color='4F81BD'
            )
        )

        format_sheet(
            ws,
            [51, 33, 48, 25, 47, 4, 18, 18, 18]
        )

    # --------------------------------------------------------
    # MASTER CHECKLIST PROGRESS
    # --------------------------------------------------------

    master['A1'] = 'Structural Design Project Progress'
    master['A2'] = 'Project'

    # Project names are external data.
    set_safe_value(master['B2'], project_name)

    master['A4'] = 'Overall completion'

    # Calculate the actual last structural level row instead
    # of relying on a hardcoded row range.
    master_first = 8
    master_last = master_first + len(levels) - 1

    master['B4'] = (
        f'=IF(SUM(C{master_first}:C{master_last})=0,0,'
        f'SUM(B{master_first}:B{master_last})/'
        f'SUM(C{master_first}:C{master_last}))'
    )

    master['B4'].number_format = '0%'

    master.conditional_formatting.add(
        'B4',
        DataBarRule(
            start_type='num',
            start_value=0,
            end_type='num',
            end_value=1,
            color='00A86B'
        )
    )

    # Master Checklist table headers.
    for col, value in enumerate(
        ['Level', 'Complete', 'Applicable', 'Progress'],
        1
    ):

        master.cell(7, col, value)

    # Link individual structural levels to the Master Checklist.
    for index, level in enumerate(levels, master_first):

        master.cell(index, 1, level)

        master.cell(
            index,
            2,
            f"='{level}'!G2"
        )

        master.cell(
            index,
            3,
            f"='{level}'!H2"
        )

        master.cell(
            index,
            4,
            f'=IF(C{index}=0,0,B{index}/C{index})'
        )

        master.cell(index, 4).number_format = '0%'

        master.conditional_formatting.add(
            f'D{index}',
            DataBarRule(
                start_type='num',
                start_value=0,
                end_type='num',
                end_value=1,
                color='4F81BD'
            )
        )

    master[f'A{max(32, master_last + 3)}'] = (
        'Checklist progress reflects designer-marked 2026 tasks, '
        'not AI extraction.'
    )

    format_sheet(master, [52, 25, 25, 25])

    # The Master Checklist has its table header on row 7.
    master.auto_filter.ref = f'A7:D{master_last}'
    master.freeze_panes = 'B8'

    for cell in master[7]:

        cell.fill = PatternFill(
            'solid',
            fgColor='1F4E78'
        )

        cell.font = Font(
            bold=True,
            color='FFFFFF'
        )

        cell.alignment = Alignment(
            wrap_text=True
        )

    # --------------------------------------------------------
    # INFORMATION REVIEW
    # --------------------------------------------------------

    review = wb.create_sheet('Information Review')

    append_safe_row(review, [
        'Category',
        'Field',
        'Value',
        'Review status',
        'Source document',
        'Source cell'
    ])

    for r in setup:

        if len(r) >= 9:

            append_safe_row(review, [
                r[0],
                r[1],
                r[2],
                r[6],
                r[7] + ' / ' + r[3],
                r[5]
            ])

    for issue in issues or []:

        append_safe_row(review, [
            'Extraction warning',
            '',
            '',
            issue,
            '',
            ''
        ])

    append_safe_row(review, [
        'Not processed',
        'C plans and DRJ',
        '',
        'Requires future extraction',
        '',
        ''
    ])

    format_sheet(
        review,
        [25, 45, 55, 50, 48, 30]
    )

    # --------------------------------------------------------
    # DOCUMENT INVENTORY
    # --------------------------------------------------------

    inventory = wb.create_sheet('Document Inventory')

    append_safe_row(inventory, HEADERS)

    for r in rows:
        append_safe_row(
            inventory,
            [r[h] for h in HEADERS]
        )

    format_sheet(
        inventory,
        [28, 15, 24, 45, 55, 15, 15, 36, 45, 65, 85]
    )

    # --------------------------------------------------------
    # FORMULA INTEGRITY VALIDATION
    # --------------------------------------------------------

    # Verify that formatting has not converted any generated
    # formulas to literal strings.

    if master['B4'].data_type != 'f':
        raise ValueError(
            'Master Checklist overall progress formula is invalid.'
        )

    for index, level in enumerate(levels, master_first):

        level_sheet = wb[level]

        for address in ('G2', 'H2', 'I2'):

            if level_sheet[address].data_type != 'f':
                raise ValueError(
                    f'Formula integrity error in {level}!{address}'
                )

        for column in (2, 3, 4):

            cell = master.cell(index, column)

            if cell.data_type != 'f':
                raise ValueError(
                    'Formula integrity error in '
                    f'Master Checklist!{cell.coordinate}'
                )

    # Save the workbook only after formula validation succeeds.
    wb.save(output)


# ============================================================
# APPLICATION USER INTERFACE
# ============================================================

class App:

    def __init__(self, root):

        self.root = root

        self.root.title(
            'Structural Design Project Analyzer v' + VERSION
        )

        self.root.geometry('1250x680')

        self.path = None
        self.rows = []
        self.findings = []
        self.setup = []
        self.issues = []

        self.status = tk.StringVar(
            value='Select a project ZIP to begin.'
        )

        # ----------------------------------------------------
        # TOP TOOLBAR
        # ----------------------------------------------------

        top = ttk.Frame(root, padding=12)

        top.pack(
            fill='x'
        )

        self.label = ttk.Label(
            top,
            text='No project selected'
        )

        self.label.pack(
            side='left',
            fill='x',
            expand=True
        )

        ttk.Button(
            top,
            text='Select ZIP',
            command=self.select
        ).pack(
            side='left',
            padx=5
        )

        self.scan_btn = ttk.Button(
            top,
            text='Analyze Project',
            command=self.scan
        )

        self.scan_btn.pack(
            side='left',
            padx=5
        )

        self.export_btn = ttk.Button(
            top,
            text='Export Excel',
            command=self.export
        )

        self.export_btn.pack(
            side='left',
            padx=5
        )

        # ----------------------------------------------------
        # DOCUMENT INVENTORY TABLE
        # ----------------------------------------------------

        frame = ttk.Frame(
            root,
            padding=(12, 0, 12, 12)
        )

        frame.pack(
            fill='both',
            expand=True
        )

        columns = (
            'Category',
            'Level',
            'Stage',
            'Filename',
            'Folder',
            'Document Status',
            'Duplicate Status'
        )

        self.tree = ttk.Treeview(
            frame,
            columns=columns,
            show='headings'
        )

        for col in columns:

            self.tree.heading(
                col,
                text=col
            )

            self.tree.column(
                col,
                width=155 if col != 'Filename' else 260,
                minwidth=95
            )

        sy = ttk.Scrollbar(
            frame,
            orient='vertical',
            command=self.tree.yview
        )

        sx = ttk.Scrollbar(
            frame,
            orient='horizontal',
            command=self.tree.xview
        )

        self.tree.configure(
            yscrollcommand=sy.set,
            xscrollcommand=sx.set
        )

        sy.pack(
            side='right',
            fill='y'
        )

        sx.pack(
            side='bottom',
            fill='x'
        )

        self.tree.pack(
            fill='both',
            expand=True
        )

        # ----------------------------------------------------
        # STATUS BAR
        # ----------------------------------------------------

        ttk.Label(
            root,
            textvariable=self.status,
            padding=8
        ).pack(
            fill='x'
        )

    # --------------------------------------------------------
    # SELECT PROJECT ZIP
    # --------------------------------------------------------

    def select(self):

        path = filedialog.askopenfilename(
            filetypes=[
                ('ZIP archives', '*.zip')
            ]
        )

        if not path:
            return

        self.path = Path(path)

        self.rows = []
        self.findings = []
        self.setup = []
        self.issues = []

        self.tree.delete(
            *self.tree.get_children()
        )

        self.label.configure(
            text=str(self.path)
        )

        self.status.set(
            'Ready to analyze.'
        )

    # --------------------------------------------------------
    # ANALYZE PROJECT
    # --------------------------------------------------------

    def scan(self):

        if not self.path:

            messagebox.showwarning(
                'Select ZIP',
                'Select a project ZIP first.'
            )

            return

        self.scan_btn.configure(
            state='disabled'
        )

        self.status.set(
            'Scanning archive and checking duplicates...'
        )

        def worker():

            try:

                rows = analyze_zip(self.path)

                findings, issues, setup = extract_hsg(
                    self.path,
                    rows
                )

                self.root.after(
                    0,
                    lambda: self.finish(
                        rows,
                        None,
                        findings,
                        issues,
                        setup
                    )
                )

            except Exception as exc:

                msg = str(exc)

                self.root.after(
                    0,
                    lambda: self.finish(None, msg)
                )

        threading.Thread(
            target=worker,
            daemon=True
        ).start()

    # --------------------------------------------------------
    # FINISH PROJECT ANALYSIS
    # --------------------------------------------------------

    def finish(
        self,
        rows,
        error,
        findings=None,
        issues=None,
        setup=None
    ):

        self.scan_btn.configure(
            state='normal'
        )

        if error:

            self.status.set(
                'Analysis failed.'
            )

            messagebox.showerror(
                'Analysis error',
                error
            )

            return

        self.rows = rows
        self.findings = findings or []
        self.setup = setup or []
        self.issues = issues or []

        self.tree.delete(
            *self.tree.get_children()
        )

        for r in rows:

            self.tree.insert(
                '',
                'end',
                values=[
                    r[k] for k in (
                        'Category',
                        'Level',
                        'Stage',
                        'Filename',
                        'Folder',
                        'Document Status',
                        'Duplicate Status'
                    )
                ]
            )

        self.status.set(
            f'{len(rows)} files; '
            f'{len(self.setup)} setup candidates; '
            f'{len(self.findings)} secondary findings. '
            'Review required.'
        )

    # --------------------------------------------------------
    # EXPORT EXCEL WORKBOOK
    # --------------------------------------------------------

    def export(self):

        if not self.rows:

            messagebox.showwarning(
                'No inventory',
                'Analyze a ZIP first.'
            )

            return

        output = filedialog.asksaveasfilename(

            defaultextension='.xlsx',

            initialfile=(
                self.path.stem
                + '_StructuralDesignWorkbook_v064.xlsx'
            ),

            filetypes=[
                ('Excel workbook', '*.xlsx')
            ]
        )

        if not output:
            return

        try:

            create_design_workbook(
                self.rows,
                output,
                self.path.name,
                self.findings,
                self.issues,
                self.setup
            )

            self.status.set(
                'Exported: ' + output
            )

            messagebox.showinfo(
                'Export complete',
                output
            )

        except Exception as exc:

            messagebox.showerror(
                'Export error',
                str(exc)
            )


# ============================================================
# APPLICATION ENTRY POINT
# ============================================================

if __name__ == '__main__':

    root = tk.Tk()

    App(root)

    root.mainloop()
