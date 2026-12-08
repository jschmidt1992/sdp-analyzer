"""Structural Design Project Analyzer v0.5: ZIP inventory and HSG workbook extraction."""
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
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import DataBarRule

VERSION = '0.6.0'
HEADERS = ['Category', 'Level', 'Stage', 'Filename', 'Folder', 'Extension',
           'Size (KB)', 'Document Status', 'Duplicate Status', 'SHA256', 'Path Within ZIP']
VOID_PARTS = {'void', 'superseded', 'obsolete', 'archive', 'archived', 'old'}
LEVEL_PATTERN = re.compile(r'(?<![A-Z0-9])(SL\d+|F\d+|S\d+|R\d+)(?![A-Z0-9])', re.I)

# Normalize spaces, underscores, hyphens, capitalization and common "Cacls" typo.
def is_calcs_folder(name):
    normalized = re.sub(r'[^a-z0-9]', '', name.casefold())
    return normalized in {'calcs', 'sdcalcs', 'calculations', 'sdcalculations'}

def allowed_path(parts):
    """parts are relative to the project root, including filename."""
    folders = parts[:-1]
    if any(part.casefold() in VOID_PARTS for part in folders):
        return False
    if len(folders) <= 1:
        return True
    # One additional nested calculation folder under Shop Drawings.
    return (len(folders) == 2 and
            re.sub(r'[^a-z0-9]', '', folders[0].casefold()) == 'shopdrawings' and
            is_calcs_folder(folders[1]))

def classify(filename, folder):
    """Filename/folder heuristics only. Never imply engineering approval."""
    n = filename.casefold()
    stem = Path(n).stem
    explicit = LEVEL_PATTERN.search(stem)
    level = explicit.group(1).upper() if explicit else ''
    floor_match = re.search(r'(?<!\w)(1st|first|2nd|second|3rd|third)[ _-]*floor\b', stem)
    floor_num = ({'1st': 1, 'first': 1, '2nd': 2, 'second': 2,
                  '3rd': 3, 'third': 3}.get(floor_match.group(1)) if floor_match else None)
    is_wall = bool(re.search(r'(?:ext(?:erior)?|int(?:erior)?)[ _-]*walls?\b|wall[ _-]*components?\b|wall[ _-]*panels?\b|^components?\b', stem))
    is_floor = bool(re.search(r'floor[ _-]*(?:framing|layout|joists?|trusses?|calcs?|calculations)|(?:floor|joist)[ _-]*framing', stem))
    is_roof = bool(re.search(r'roof[ _-]*(?:truss|framing|layout|calc)|truss[ _-]*(?:layout|drawing)', stem))
    if not level and floor_num:
        if is_wall: level = f'S{floor_num}'
        elif is_floor: level = f'F{floor_num}'
        # Cutting reports and ambiguous floor-named files remain General.
    if re.search(r'packing[ _-]*list', n): return 'Packing List', level, 'Production'
    if 'drj' in n and 'placement' in n: return 'DRJ Placement', level, 'Setup / Design'
    if 'hsg' in n: return 'HSG', level, 'Setup / Production'
    if 'order' in n and ('spec' in n or 'specification' in n): return 'Order Specifications', level, 'Setup'
    if re.search(r'(?:^|[ _-])c(?:[ _-](?:apk|rev\w*))?$', stem): return 'C Plans', level, 'Setup / Design'
    if 'drj' in n or 'sealed' in n or 'unsealed' in n: return 'DRJ / Engineering', level, 'Setup / Design'
    if 'check' in n and 'list' in n: return 'Checklist', level, 'Design'
    if re.search(r'\babic\b', stem): return 'ABIC Documentation', level, 'Setup / Production'
    if 'jobsite' in n or 'job site' in n: return 'Jobsite Information', level, 'Production'
    if re.search(r'\blabor\b', stem): return 'Labor Information', level, 'Production'
    if re.search(r'\bvc\b', stem): return 'VC Documentation', level, 'Unassigned'
    if 'quote' in n or 'quotation' in n: return 'Quotes', level, 'Setup / Production'
    if 'mitek viewer' in n or Path(n).suffix == '.mmdl': return 'MiTek Model', level, 'Design'
    if 'rxnsum' in n or 'reaction summary' in n: return 'Reaction Summary', level, 'Design'
    if 'eave sheathing' in n: return 'Roof Material Calculations', level or 'R1', 'Design / Production'
    if 'header' in n or 'beam calc' in n: return 'Header / Beam Calculations', level, 'Design'
    if any(is_calcs_folder(part) for part in PurePosixPath(folder).parts): return 'Structural Calculations', level, 'Design'
    if 'crew list' in n or 'crew hour' in n: return 'Crew Information', level, 'Production'
    if 'material' in n or 'matsum' in n: return 'Materials / BOM', level, 'Production'
    if 'truss' in n: return 'Truss Documentation', level, 'Design / Production'
    if 'rake' in n: return 'Rake Documentation', level, 'Production'
    if 'cutting' in n: return 'Cutting Reports', level, 'Production'
    if is_wall or 'components' in n: return 'Wall / Component Drawings', level, 'Design / Production'
    if is_floor: return 'Floor Framing Documentation', level, 'Design / Production'
    if is_roof: return 'Roof Framing Documentation', level, 'Design / Production'
    if 'stairs' in n: return 'Stair Documentation', level, 'Design / Production'
    if 'window' in n or 'door' in n or 'waudena' in n: return 'Windows / Doors', level, 'Setup / Production'
    if level: return 'Structural Level Drawing', level, 'Design / Production'
    return 'Other Document', '', 'Unassigned'

def analyze_zip(path):
    rows = []
    hashes = defaultdict(list)
    with zipfile.ZipFile(path) as z:
        if z.testzip() is not None:
            raise ValueError('ZIP contains a damaged member. No inventory was generated.')
        files = [i for i in z.infolist() if not i.is_dir()]
        paths = [PurePosixPath(i.filename.replace('\\', '/')).parts for i in files]
        # ZIPs created from a project folder usually have a common wrapper directory.
        wrapper = bool(paths and all(len(parts) >= 2 and parts[0] == paths[0][0] for parts in paths))
        for item, raw_parts in zip(files, paths):
            parts = raw_parts[1:] if wrapper else raw_parts
            if not parts or not allowed_path(parts):
                continue
            internal = item.filename.replace('\\', '/')
            filename = parts[-1]
            folder = '/'.join(parts[:-1]) or 'Project Root'
            category, level, stage = classify(filename, folder)
            void = bool(set(x.lower() for x in parts[:-1]) & VOID_PARTS)
            # Content hashes identify identical copies; no file is extracted.
            h = hashlib.sha256()
            with z.open(item) as src:
                for block in iter(lambda: src.read(1024 * 1024), b''):
                    h.update(block)
            digest = h.hexdigest()
            idx = len(rows)
            hashes[digest].append(idx)
            rows.append({'Category': category, 'Level': level or 'General', 'Stage': stage,
                         'Filename': filename, 'Folder': folder,
                         'Extension': Path(filename).suffix.lower(),
                         'Size (KB)': round(item.file_size / 1024, 1),
                         'Document Status': 'Review: void/superseded folder' if void else 'Candidate: verify revision',
                         'Duplicate Status': '', 'SHA256': digest, 'Path Within ZIP': internal})
    for indices in hashes.values():
        if len(indices) > 1:
            for i in indices:
                rows[i]['Duplicate Status'] = f'Identical content ({len(indices)} copies)'
        else:
            rows[indices[0]]['Duplicate Status'] = 'Unique content'
    # Different content with same filename is a possible revision conflict.
    by_name = defaultdict(set)
    for row in rows: by_name[row['Filename'].lower()].add(row['SHA256'])
    for row in rows:
        if len(by_name[row['Filename'].lower()]) > 1:
            row['Duplicate Status'] += '; same name, different content'
    return rows

# V0.5: conservative, review-only extraction from HSG Excel sheets.
# Extract labeled adjacent values, not engineering interpretations.
HSG_SHEET_WORDS = ('critical', 'production', 'homebuyer', 'selection')
HSG_KEYWORDS = ('foundation', 'basement', 'crawl', 'slab', 'floor', 'joist',
                'wall', 'stud', 'roof', 'truss', 'pitch', 'sheathing', 'subfascia',
                'stair', 'beam', 'header', 'garage', 'window', 'door', 'anchor',
                'plate', 'snow', 'wind', 'load', 'code', 'city', 'state',
                'county', 'builder', 'job', 'project', 'set date', 'crew',
                'crane', 'trailer', 'boot', 'rake', 'notes')
HSG_HEADERS = ['Document', 'Worksheet', 'Label Cell', 'Label', 'Value Cell',
               'Extracted Value', 'Review Status', 'Source Path']

SETUP_HEADERS = ['Category', 'Field / Label', 'Value', 'Worksheet', 'Label Cell',
                 'Value Cell', 'Confidence', 'Source Document', 'Source Path']
SETUP_FIELDS = {
    'Foundation': ('foundation', 'basement', 'crawlspace', 'slab', 'footing'),
    'Floor Framing': ('floor', 'joist', 'bearing', 'beam', 'girder'),
    'Wall Framing': ('wall', 'stud', 'sheathing', 'plate', 'header'),
    'Roof Framing': ('roof', 'truss', 'pitch', 'heel', 'subfascia'),
    'Openings / Stairs': ('stair', 'window', 'door', 'opening'),
    'Loads / Codes': ('load', 'snow', 'wind', 'code'),
    'Project': ('builder', 'county', 'city', 'state', 'job', 'project'),
    'Special Conditions': ('anchor', 'hold down', 'hold-down', 'special', 'note'),
}

def setup_category(label):
    text = label.casefold()
    for category, terms in SETUP_FIELDS.items():
        if any(term in text for term in terms):
            return category
    return None

def critical_candidates(sheet, filename, source):
    """Nearby cell candidates; no assumption that label and value are adjacent."""
    output = []
    max_row = min(sheet.max_row or 1, 15000)
    max_col = min(sheet.max_column or 1, 60)
    # Read a bounded rectangular area once; handles gaps between label/value.
    grid = [[cell.value for cell in row] for row in sheet.iter_rows(
        min_row=1, max_row=max_row, max_col=max_col)]
    for ri, row in enumerate(grid):
        for ci, label in enumerate(row):
            if not isinstance(label, str) or not 3 <= len(label.strip()) <= 95:
                continue
            category = setup_category(label.strip())
            if not category:
                continue
            candidates = []
            # Prefer nearest nonempty cell to the right, up to 5 columns away.
            for delta in range(1, 6):
                j = ci + delta
                if j < max_col and grid[ri][j] not in (None, ''):
                    candidates.append((ri, j, 'Nearby right - review'))
                    break
            # Below same column or one column to right is lower confidence.
            if not candidates and ri + 1 < max_row:
                for j in (ci, ci + 1):
                    if j < max_col and grid[ri + 1][j] not in (None, ''):
                        candidates.append((ri + 1, j, 'Nearby below - review'))
                        break
            if not candidates:
                continue
            rj, cj, confidence = candidates[0]
            value = grid[rj][cj]
            # A nearby label may be mistaken for a value. Keep it flagged.
            if isinstance(value, str) and setup_category(value):
                confidence = 'Possible adjacent label - verify'
            if isinstance(value, str) and len(value) > 600:
                value = value[:600] + ' [truncated]'
            from openpyxl.utils import get_column_letter
            output.append([category, label.strip(), str(value), sheet.title,
                           f'{get_column_letter(ci+1)}{ri+1}',
                           f'{get_column_letter(cj+1)}{rj+1}', confidence,
                           filename, source])
            if len(output) >= 2500:
                return output
    return output

def extract_hsg(path, inventory_rows):
    """Read HSG .xlsm/.xlsx from ZIP; never execute macros or write source."""
    findings, issues, setup = [], [], []
    candidates = [r for r in inventory_rows if r['Category'] == 'HSG'
                  and r['Extension'] in ('.xlsm', '.xlsx')]
    if not candidates:
        issues.append('No HSG Excel workbook found in scanned folders; HSG PDFs are not parsed in v0.5.')
        return findings, issues, setup
    with zipfile.ZipFile(path) as archive:
        for entry in candidates:
            source = entry['Path Within ZIP']
            try:
                info = archive.getinfo(source)
                if info.file_size > 80 * 1024 * 1024:
                    issues.append(source + ': exceeds 80 MB uncompressed safety limit.')
                    continue
                content = archive.read(info)
                book = load_workbook(io.BytesIO(content), read_only=True, data_only=True,
                                     keep_links=False)
                try:
                    for sheet in book:
                        if 'critical' in sheet.title.casefold():
                            setup.extend(critical_candidates(sheet, entry['Filename'], source))
                            continue
                        if not any(word in sheet.title.casefold() for word in HSG_SHEET_WORDS):
                            continue
                        if sheet.max_row and sheet.max_row > 15000:
                            issues.append(source + ' / ' + sheet.title + ': sheet too large; skipped.')
                            continue
                        for row in sheet.iter_rows(min_row=1, max_row=min(sheet.max_row or 1, 15000),
                                                   max_col=min(sheet.max_column or 1, 60)):
                            for pos, cell in enumerate(row[:-1]):
                                label = cell.value
                                if not isinstance(label, str):
                                    continue
                                label = label.strip()
                                if not (3 <= len(label) <= 100):
                                    continue
                                if not any(word in label.casefold() for word in HSG_KEYWORDS):
                                    continue
                                neighbor = row[pos + 1]
                                value = neighbor.value
                                if value is None or value == '':
                                    continue
                                if isinstance(value, str) and value.lstrip().startswith('='):
                                    # Treat untrusted text as literal, never as Excel formula.
                                    value = "'" + value
                                if isinstance(value, str) and len(value) > 600:
                                    value = value[:600] + ' [truncated]'
                                findings.append([entry['Filename'], sheet.title, cell.coordinate,
                                                 label, neighbor.coordinate, str(value),
                                                 'Candidate - designer verification required', source])
                                if len(findings) >= 3000:
                                    issues.append('Reached 3000 extracted entries; remaining cells skipped.')
                                    return findings, issues, setup
                finally:
                    book.close()
            except Exception as exc:
                issues.append(source + ': could not read HSG (' + str(exc)[:180] + ')')
    if not findings:
        issues.append('No adjacent labeled values found; layout may use merged or distant fields.')
    return findings, issues, setup

def format_sheet(ws, widths):
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.fill = PatternFill('solid', fgColor='1F4E78')
        cell.font = Font(bold=True, color='FFFFFF')
        cell.alignment = Alignment(wrap_text=True)
    for i, width in enumerate(widths, 1): ws.column_dimensions[get_column_letter(i)].width = width
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            if isinstance(cell.value, str): cell.data_type = 's'  # filenames are literal text, not formulas

def export_workbook(rows, output, project_name, findings=None, issues=None, setup=None):
    wb = Workbook()
    ws = wb.active; ws.title = 'Document Inventory'
    ws.append(HEADERS)
    for r in rows: ws.append([r[h] for h in HEADERS])
    format_sheet(ws, [28, 14, 22, 55, 58, 14, 14, 33, 40, 68, 90])
    summary = wb.create_sheet('Project Summary')
    summary.append(['Metric', 'Value'])
    summary.append(['Project archive', project_name])
    summary.append(['Total files', len(rows)])
    summary.append(['Flagged void/superseded', sum('void/superseded' in r['Document Status'] for r in rows)])
    summary.append(['Files with identical copies', sum('Identical content' in r['Duplicate Status'] for r in rows)])
    summary.append(['Files with same-name conflicts', sum('different content' in r['Duplicate Status'] for r in rows)])
    summary.append(['', ''])
    summary.append(['Category', 'Files'])
    for name, count in sorted(Counter(r['Category'] for r in rows).items()): summary.append([name, count])
    format_sheet(summary, [42, 70])
    levels = wb.create_sheet('Level Summary')
    levels.append(['Level', 'Files', 'Categories'])
    for level in sorted(set(r['Level'] for r in rows)):
        subset = [r for r in rows if r['Level'] == level]
        levels.append([level, len(subset), ', '.join(sorted(set(r['Category'] for r in subset)))])
    format_sheet(levels, [18, 15, 100])
    project_setup = wb.create_sheet('Project Setup Information', 0)
    project_setup.append(SETUP_HEADERS)
    for item in (setup or []): project_setup.append(item)
    format_sheet(project_setup, [23, 46, 60, 27, 16, 16, 36, 35, 85])
    hsg = wb.create_sheet('HSG Findings')
    hsg.append(HSG_HEADERS)
    for finding in (findings or []): hsg.append(finding)
    format_sheet(hsg, [40, 27, 17, 48, 17, 58, 45, 90])
    review = wb.create_sheet('Extraction Notes')
    review.append(['Review / Limitation'])
    for issue in (issues or ['No extraction warnings reported.']): review.append([issue])
    review.append(['Critical Information uses nearby-cell candidates; verify every value and its source location.'])
    review.append(['HSG Findings contains secondary Production and Homebuyer Selection candidates.'])
    review.append(['Formula caches may be blank or stale; original HSG is not modified.'])
    review.append(['No PDF or visual plan interpretation in v0.5.'])
    format_sheet(review, [110])
    wb.save(output)


# Version 0.6 workbook prototype. Checklist tasks are representative, not a
# transcription of the approved CHECK LIST-2026.pdf.
TASKS = {
    'Basement-Foundation': ['Confirm foundation type and dimensions', 'Review foundation bearing locations',
                            'Verify foundation notes and connections'],
    'SL1': ['Review slab or lower structural level requirements', 'Confirm applicable bearing details'],
    'F1': ['Verify floor loading and design criteria', 'Review joist type, depth and spacing',
           'Review stair openings, bearings and beams'],
    'F2': ['Verify second-floor framing requirements', 'Review second-floor bearings and openings'],
    'S1': ['Verify first-floor wall heights and framing', 'Review headers and wall openings',
           'Review applicable engineered wall conditions'],
    'S2': ['Verify second-floor wall heights and framing', 'Review headers and engineered wall conditions'],
    'R1': ['Verify roof loading and geometry', 'Review truss layout and bearing conditions',
           'Confirm roof sheathing and subfascia'],
    'R2': ['Verify additional roof geometry', 'Review additional roof trusses and bearings'],
}


def level_for_category(category):
    return {'Foundation': 'Basement-Foundation', 'Floor Framing': 'F1',
            'Wall Framing': 'S1', 'Openings / Stairs': 'S1',
            'Roof Framing': 'R1'}.get(category)


def create_design_workbook(rows, output, project_name, findings=None, issues=None, setup=None):
    """Create editable level worksheets and formula-driven checklist dashboard."""
    setup = setup or []
    wb = Workbook()
    master = wb.active
    master.title = 'Master Checklist'
    summary = wb.create_sheet('Project Summary')
    summary.append(['Project Setup Overview', 'Value'])
    summary.append(['Source archive', project_name])
    summary.append(['Purpose', 'Preliminary design setup and progress tracking'])
    summary.append(['Design criteria', 'Not verified; review approved code/loading sources'])
    summary.append(['HSG candidate fields', len(setup)])
    summary.append(['Other documents inventoried', len(rows)])
    summary.append(['Important', 'AI-extracted values are NOT approved design requirements'])
    format_sheet(summary, [37, 95])
    explicit = {r['Level'] for r in rows if r['Level'] != 'General'}
    # Foundation and first-floor work are common, but not proof of an actual level.
    levels = ['Basement-Foundation', 'F1', 'S1', 'R1']
    levels += sorted(x for x in explicit if x in TASKS and x not in levels)
    # Only include optional levels when identified in document inventory.
    if 'SL1' in explicit and 'SL1' not in levels: levels.insert(1, 'SL1')
    for level in levels:
        ws = wb.create_sheet(level)
        ws.append([level + ' | Project Information', 'Value', 'Source worksheet', 'Source cell', 'Verification'])
        for row in setup:
            # v0.5.1 format: category, label, value, worksheet, label cell,
            # value cell, confidence, document, path
            if len(row) < 9: continue
            category, label, value, sheet, label_cell, value_cell, confidence, doc, path = row[:9]
            if level_for_category(category) == level:
                ws.append([label, value, doc + ' / ' + sheet, value_cell, confidence])
        ws.append(['', '', '', '', ''])
        ws.append(['Design Checklist', 'Status', 'Designer notes', '', ''])
        header = ws.max_row
        for task in TASKS[level]:
            ws.append([task, 'Not Started', '', '', ''])
        first, last = header + 1, ws.max_row
        dv = DataValidation(type='list', formula1='"Not Started,In Progress,Complete,Not Applicable"', allow_blank=False)
        dv.error = 'Select a listed status.'; dv.showErrorMessage = True
        ws.add_data_validation(dv)
        dv.add(f'B{first}:B{last}')
        ws['G1'] = 'Completed'
        ws['G2'] = f'=COUNTIF(B{first}:B{last},"Complete")'
        ws['H1'] = 'Applicable'
        ws['H2'] = f'=COUNTA(A{first}:A{last})-COUNTIF(B{first}:B{last},"Not Applicable")'
        ws['I1'] = 'Progress'
        ws['I2'] = '=IF(H2=0,0,G2/H2)'
        ws['I2'].number_format = '0%'
        ws.conditional_formatting.add('I2', DataBarRule(start_type='num',start_value=0,end_type='num',end_value=1,color='4F81BD'))
        format_sheet(ws, [49, 31, 57, 22, 45, 4, 18, 18, 18])
        ws.freeze_panes = 'B2'
    master['A1'] = 'Structural Design | Project Progress'
    master['A2'] = 'Project'; master['B2'] = project_name
    master['A4'] = 'Overall completion'
    master['B4'] = '=IF(SUM(C8:C30)=0,0,SUM(B8:B30)/SUM(C8:C30))'
    master['B4'].number_format = '0%'
    master.conditional_formatting.add('B4',DataBarRule(start_type='num',start_value=0,end_type='num',end_value=1,color='00A86B'))
    master['A5'] = 'Completed tasks'; master['B5'] = '=SUM(B8:B30)'
    master['C5'] = 'Applicable tasks'; master['D5'] = '=SUM(C8:C30)'
    master.append([])
    for cell, val in [('A7','Structural level'),('B7','Complete'),('C7','Applicable'),('D7','Progress')]: master[cell] = val
    for i,level in enumerate(levels,8):
        master.cell(i,1,level)
        master.cell(i,2,f"='{level}'!G2")
        master.cell(i,3,f"='{level}'!H2")
        master.cell(i,4,f'=IF(C{i}=0,0,B{i}/C{i})')
        master.cell(i,4).number_format = '0%'
        master.conditional_formatting.add(f'D{i}',DataBarRule(start_type='num',start_value=0,end_type='num',end_value=1,color='4F81BD'))
    master['A32'] = 'Note: Only designer-marked Complete tasks count toward progress.'
    master['A33'] = 'Not Applicable tasks are excluded; In Progress does not count as complete.'
    master['A34'] = 'Project Setup values are preliminary and must be verified against source documents.'
    format_sheet(master, [52, 28, 28, 22])
    master.freeze_panes = 'A8'
    review = wb.create_sheet('Information Review')
    review.append(['Category','Field','Value','Status / Confidence','Source document','Source location'])
    for r in setup:
        if len(r) >= 9:
            review.append([r[0],r[1],r[2],r[6],r[7],str(r[3])+'!'+str(r[5])])
    for note in (issues or []): review.append(['Extraction Note','', '', note, '', ''])
    review.append(['Missing inputs','Building codes and loads','', 'Not yet extracted or verified','',''])
    review.append(['Missing inputs','C plans and DRJ structural conditions','', 'Not yet extracted or verified','',''])
    format_sheet(review,[25,45,52,55,38,30])
    inv = wb.create_sheet('Document Inventory')
    inv.append(HEADERS)
    for r in rows: inv.append([r[h] for h in HEADERS])
    format_sheet(inv,[27,15,25,48,50,15,16,36,42,65,85])
    wb.calculation.fullCalcOnLoad = True
    wb.save(output)

class App:
    def __init__(self, root):
        self.root = root
        self.root.title('Structural Design Project Analyzer v' + VERSION)
        self.root.geometry('1250x680')
        self.path = None
        self.rows = []
        self.findings = []
        self.setup = []
        self.issues = []
        self.status = tk.StringVar(value='Select a project ZIP to begin.')
        top = ttk.Frame(root, padding=12); top.pack(fill='x')
        self.label = ttk.Label(top, text='No project selected')
        self.label.pack(side='left', fill='x', expand=True)
        ttk.Button(top, text='Select ZIP', command=self.select).pack(side='left', padx=5)
        self.scan_btn = ttk.Button(top, text='Analyze Project', command=self.scan)
        self.scan_btn.pack(side='left', padx=5)
        self.export_btn = ttk.Button(top, text='Export Excel', command=self.export)
        self.export_btn.pack(side='left', padx=5)
        frame = ttk.Frame(root, padding=(12, 0, 12, 12)); frame.pack(fill='both', expand=True)
        columns = ('Category', 'Level', 'Stage', 'Filename', 'Folder', 'Document Status', 'Duplicate Status')
        self.tree = ttk.Treeview(frame, columns=columns, show='headings')
        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=155 if col != 'Filename' else 260, minwidth=95)
        sy = ttk.Scrollbar(frame, orient='vertical', command=self.tree.yview)
        sx = ttk.Scrollbar(frame, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sy.pack(side='right', fill='y'); sx.pack(side='bottom', fill='x')
        self.tree.pack(fill='both', expand=True)
        ttk.Label(root, textvariable=self.status, padding=8).pack(fill='x')

    def select(self):
        path = filedialog.askopenfilename(filetypes=[('ZIP archives', '*.zip')])
        if not path: return
        self.path = Path(path)
        self.rows = []
        self.findings = []
        self.setup = []
        self.issues = []
        self.tree.delete(*self.tree.get_children())
        self.label.configure(text=str(self.path))
        self.status.set('Ready to analyze.')

    def scan(self):
        if not self.path:
            messagebox.showwarning('Select ZIP', 'Select a project ZIP first.')
            return
        self.scan_btn.configure(state='disabled')
        self.status.set('Scanning archive and checking duplicates...')
        def worker():
            try:
                rows = analyze_zip(self.path)
                findings, issues, setup = extract_hsg(self.path, rows)
                self.root.after(0, lambda: self.finish(rows, None, findings, issues, setup))
            except Exception as exc:
                msg = str(exc)
                self.root.after(0, lambda: self.finish(None, msg))
        threading.Thread(target=worker, daemon=True).start()

    def finish(self, rows, error, findings=None, issues=None, setup=None):
        self.scan_btn.configure(state='normal')
        if error:
            self.status.set('Analysis failed.')
            messagebox.showerror('Analysis error', error)
            return
        self.rows = rows
        self.findings = findings or []
        self.setup = setup or []
        self.issues = issues or []
        self.tree.delete(*self.tree.get_children())
        for r in rows:
            self.tree.insert('', 'end', values=[r[k] for k in ('Category', 'Level', 'Stage', 'Filename', 'Folder', 'Document Status', 'Duplicate Status')])
        self.status.set(f'{len(rows)} files; {len(self.setup)} setup candidates; {len(self.findings)} secondary findings. Review required.')

    def export(self):
        if not self.rows:
            messagebox.showwarning('No inventory', 'Analyze a ZIP first.')
            return
        output = filedialog.asksaveasfilename(defaultextension='.xlsx',
            initialfile=self.path.stem + '_StructuralDesignWorkbook_v06.xlsx',
            filetypes=[('Excel workbook', '*.xlsx')])
        if not output: return
        try:
            create_design_workbook(self.rows, output, self.path.name, self.findings, self.issues, self.setup)
            self.status.set('Exported: ' + output)
            messagebox.showinfo('Export complete', output)
        except Exception as exc:
            messagebox.showerror('Export error', str(exc))

if __name__ == '__main__':
    root = tk.Tk()
    App(root)
    root.mainloop()
