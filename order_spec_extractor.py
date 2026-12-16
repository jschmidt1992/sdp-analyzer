"""Bounded, read-only Order Specification extraction; never executes macros."""
import io
from datetime import date, datetime
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from config import HASH_BLOCK_SIZE, MAX_HSG_FILE_SIZE
from document_source import AnalysisCancelled, DocumentReader, document_from_row, is_superseded_row, is_superseded
from project_information import clean, normalize
from order_spec_mappings import (VERSION, ENGINEERING, PLANT, ONTIME, SALES, PROJECT,
    SECTIONS, PROJECT_MAP, PLANT_PROJECT_MAP, ONTIME_PROJECT_MAP, DESIGN_MAP,
    FLOOR_TABLE, STAIR_TABLE, DOOR_TABLE, NOTES, PLANT_DESIGN_MAP)

ERRORS = {'#REF!', '#VALUE!', '#DIV/0!', '#N/A', '#NAME?', '#NUM!', '#NULL!', '#SPILL!', '#CALC!', '#GETTING_DATA'}
PENDING = {'', '-', '--', '?', '??', '???', 'tbd', 'pending', 'not assigned', 'not available', 'unknown'}
LIMITS = {ENGINEERING:(393, 15), PLANT:(86,22), ONTIME:(45,8), SALES:(81,14)}


def read_cells(book, check):
    """Read bounded rectangles once, including anchors of merged ranges."""
    result = {}
    for name,(height,width) in LIMITS.items():
        check()
        if name not in book.sheetnames:
            continue
        cells = {}
        for r,row in enumerate(book[name].iter_rows(min_row=1,max_row=height,max_col=width,values_only=True),1):
            check()
            for c,val in enumerate(row,1):
                if val is not None:
                    cells[f'{get_column_letter(c)}{r}'] = val
        result[name] = cells
    return result


def text_value(raw, metadata=False, note=False):
    if raw is None or str(raw).strip().casefold() in PENDING:
        return ''
    if isinstance(raw,(date,datetime)):
        value = raw.date().isoformat() if isinstance(raw,datetime) else raw.isoformat()
        return '' if value.startswith(('1899-','1900-')) else value
    if metadata or note:
        return clean(raw)
    # A structural zero can be a real dimension, and N/A or No can be meaningful.
    return str(raw).strip()


def label_matches(actual, expected, prefix=False):
    a,b = normalize(actual),normalize(expected)
    return bool(b) and (a == b or (prefix and a.startswith(b+' ')))


def extract_order_book(book, filename, source, check_cancelled=None):
    """Return the standard (findings, issues, setup) tuple for one workbook."""
    check = check_cancelled or (lambda: None)
    data = read_cells(book,check)
    e = data.get(ENGINEERING,{})
    findings, issues, setup = [], [], []
    version = str(e.get('F4','')).strip()
    if not label_matches(e.get('B3'),'ORDER SPECIFICATIONS') or version.casefold()!=VERSION.casefold():
        issues.append(f'{filename}: unsupported or unconfirmed Order Spec template (Engineering Info!F4={version or "blank"}); expected {VERSION}. No mapped values imported.')
        return findings,issues,setup
    setup.extend([
        [PROJECT,'Primary document type','Order Specification',ENGINEERING,'B3','B3','Candidate - designer verify',filename,source],
        [PROJECT,'Order Spec template version',version,ENGINEERING,'B3','F4','Candidate - designer verify',filename,source],
    ])
    handled_errors = set()
    def section_ok(code):
        if not code: return True
        cell,label = SECTIONS[code]
        return label_matches(e.get(cell),label,True)

    def record(category,field,sheet,value_cell,label_cell,expected,section=None,*,prefix=False,notes=False):
        check()
        if sheet not in data: return None
        cells=data[sheet]
        raw=cells.get(value_cell)
        status='Candidate - designer verify'
        value=''
        if not section_ok(section) or not label_matches(cells.get(label_cell),expected,prefix):
            status='Mapping not confirmed - review template'
            issues.append(f'{filename} / {sheet}!{label_cell}: label or section mismatch for {field}. Value not imported.')
        elif isinstance(raw,str) and raw.strip() in ERRORS:
            status='Source formula error - review'
            handled_errors.add((sheet,value_cell))
            issues.append(f'{filename} / {sheet}!{value_cell}: {raw.strip()} ({field}).')
        else:
            value=text_value(raw,metadata=category==PROJECT,note=notes)
            if not value: status='Pending - not populated in source'
        entry=[category,field,value,sheet,label_cell,value_cell,status,filename,source]
        setup.append(entry)
        if sheet!=ENGINEERING or status.startswith(('Mapping','Source formula')):
            findings.append([filename,sheet,label_cell,field,value_cell,value,status,source])
        return entry

    for field,cell,label,expected in PROJECT_MAP:
        record(PROJECT,field,ENGINEERING,cell,label,expected)
    # Maintain individual component provenance. The combined display is a
    # derived value only if all three components were successfully validated.
    address_rows = [r for r in setup if r[0]==PROJECT and r[1] in ('City','State','ZIP code')]
    if len(address_rows)==3 and all(r[2] for r in address_rows):
        values={r[1]:r[2] for r in address_rows}
        setup.append([PROJECT,'City / State / ZIP',f"{values['City']}, {values['State']} {values['ZIP code']}",ENGINEERING,
                      'G11; G12; G13','H11; H12; H13','Derived from validated components - designer verify',filename,source])
    for sheet,mapping in ((PLANT,PLANT_PROJECT_MAP),(ONTIME,ONTIME_PROJECT_MAP)):
        for field,cell,label,expected in mapping:
            record(PROJECT,field,sheet,cell,label,expected)
    # Jobsite city and plant set city are different fields, not alternatives.
    city=next((r[2] for r in address_rows if r[1]=='City'),'')
    set_city=next((r[2] for r in setup if r[1]=='Set city / state' and r[2]),'')
    if city and set_city and normalize(set_city.split(',')[0])!=normalize(city):
        issues.append(f'{filename}: jobsite city ({city}) differs from Plant Spec set city ({set_city}); verify both locations.')
    for category,field,cell,label,expected,section in DESIGN_MAP:
        record(category,field,ENGINEERING,cell,label,expected,section)
    # Distinct row identifiers avoid falsely treating multiple floors/doors as
    # competing values. The actual location is retained as a separate field.
    for category,table,rows,code in [('Floor Framing',FLOOR_TABLE,range(57,59),'C'),
        ('Stairs',STAIR_TABLE,range(127,131),'F'),('Openings / Stairs',DOOR_TABLE,range(163,171),'H')]:
        for row in rows:
            if not any(text_value(e.get(f'{col}{row}')) for col,*_ in table): continue
            for col,field,label,expected in table:
                name=field if category=='Floor Framing' and row==57 else f'{field} (row {row})'
                record(category,name,ENGINEERING,f'{col}{row}',label,expected,code)
    for category,field,cell,label,expected in PLANT_DESIGN_MAP:
        record(category,field,PLANT,cell,label,expected)

    # Consolidate exact duplicate notes within a section only. Preserve all
    # distinct wording, and cross-sheet references when the hidden supplement
    # repeats the main section. Never drop a shorter note by substring matching.
    for code,field,main,copy_label,copy_value,sales_label,sales_value in NOTES:
        candidates=[]
        for sheet,cell,label,expected,prefix,guard in (
            (ENGINEERING,f'D{main}',f'B{main}', 'Field Operations and Additional Notes' if code=='A' else 'Additional Notes',False,code),
            (ENGINEERING,f'B{copy_value}',f'B{copy_label}',SECTIONS[code][1].replace('WINDOWS / PATIO DOORS','WINDOWS'),True,code),
            (SALES,f'B{sales_value}',f'B{sales_label}',SECTIONS[code][1].replace('WINDOWS / PATIO DOORS','WINDOWS'),True,None)):
            if sheet not in data: continue
            raw=data[sheet].get(cell)
            if not text_value(raw,note=True) and not (isinstance(raw,str) and raw in ERRORS): continue
            # Use section code and title; '[A]' and 'A' normalize identically.
            if code=='A' and cell!=f'D{main}': expected='A - CRITICAL ENGINEERING INFO'
            item=record('Special Notes',field,sheet,cell,label,expected,guard,prefix=prefix,notes=True)
            if item: candidates.append(item)
        # A source reference includes sheet + value and label when merged.
        unique={}
        for item in candidates:
            if not item[2]: continue
            key=' '.join(item[2].casefold().split())
            if key not in unique:
                unique[key]=item
            else:
                first=unique[key]
                if first[3]==item[3]:
                    first[4]+='; '+item[4]; first[5]+='; '+item[5]
                else:
                    first[4]+='; '+item[3]+'!'+item[4]; first[5]+='; '+item[3]+'!'+item[5]
                first[6]='Consolidated duplicate - designer verify'
                setup.remove(item)
    # Detect errors even outside mapped fields on secondary production/schedule
    # sheets, without guessing their engineering meaning.
    for sheet in (PLANT,ONTIME):
        for cell,raw in data.get(sheet,{}).items():
            check()
            if isinstance(raw,str) and raw in ERRORS and (sheet,cell) not in handled_errors:
                issues.append(f'{filename} / {sheet}!{cell}: {raw} (unmapped source formula error).')
                findings.append([filename,sheet,'','Unmapped source formula error',cell,'','Source formula error - review',source])
    return findings,issues,setup


def extract_order_spec(path, inventory_rows, progress_callback=None, check_cancelled=None):
    """Read active Order Spec XLSX/XLSM documents from any supported source."""
    check=check_cancelled or (lambda:None)
    report=progress_callback or (lambda fraction,detail:None)
    findings,issues,setup=[],[],[]
    candidates=[r for r in inventory_rows if r.get('Category')=='Order Specifications' and r.get('Extension','').lower() in ('.xlsx','.xlsm')]
    with DocumentReader() as reader:
        for i,entry in enumerate(candidates):
            check(); name=entry['Filename']; source=name
            report(i/max(1,len(candidates)),f'Opening Order Specification: {name}')
            try:
                doc=document_from_row(entry,path); source=doc.source_path
                if is_superseded_row(entry) or is_superseded(doc):
                    issues.append(f'Skipped superseded Order Specification: {source}.'); continue
                if doc.size>MAX_HSG_FILE_SIZE: raise ValueError('Workbook exceeds configured 80 MB limit.')
                with io.BytesIO() as buffer:
                    with reader.open(doc) as stream:
                        while True:
                            check(); block=stream.read(HASH_BLOCK_SIZE)
                            if not block: break
                            buffer.write(block)
                            if buffer.tell()>MAX_HSG_FILE_SIZE: raise ValueError('Workbook exceeds configured size limit.')
                    buffer.seek(0); check()
                    book=load_workbook(buffer,read_only=True,data_only=True,keep_links=False)
                    try: f,w,s=extract_order_book(book,name,source,check)
                    finally: book.close()
                findings.extend(f); issues.extend(w); setup.extend(s)
            except AnalysisCancelled: raise
            except Exception as exc:
                check(); issues.append(f'{source}: could not read Order Specification ({str(exc)[:180]}).')
    # Preserve competing records for same structural field across active revisions.
    from hsg_extractor import mark_structural_conflicts
    mark_structural_conflicts(setup,issues)
    report(1.0,f'{len(setup)} mapped Order Spec records; {len(findings)} secondary findings.')
    return findings,issues,setup
