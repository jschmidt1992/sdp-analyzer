"""Label-validated HSG project information, independent of design completion.

Each populated candidate retains its sheet, label, value cell and document path.
Blank fields are normal during project development. No dates or names are inferred.
"""
from datetime import date, datetime
import re

CATEGORY = 'Project Information'
# section, field, availability guidance, candidate locations (sheet, label, expected, value)
C = 'Critical Information'
H = 'Homebuyer Selection'
P = 'Production'
O = 'On Time'
PROJECT_FIELDS = (
    ('Customer information', 'Homeowner name', 'Early project', ((C,'G9','Project Location','U9'),(H,'G17','Homeowner Name','O17'),(O,'D16','Homeowner Name','S16'),(O,'Y5','Job Name','AF5'))),
    ('Customer information', 'HSG project number', 'Early project', ((C,'X6','Project Order #','AF6'),)),
    ('Customer information', 'Plan type', 'As selections develop', ((H,'G19','Plan Type','K19'),)),
    ('Customer information', 'Plan description', 'As selections develop', ((H,'S19','Desc','T19'),)),
    ('Project location', 'Project address', 'When site is confirmed', ((C,'M10','Project Address','U10'),)),
    ('Project location', 'City / State / ZIP', 'When site is confirmed', ((C,'M11','City / State / Zip','U11'),)),
    ('Project location', 'County', 'When site is confirmed', ((C,'M12','County','U12'),)),
    ('Builder & sales', 'Builder', 'Early project', ((C,'X4','Builder Name #','AF4'),(P,'AD3','Builder','AE3'))),
    ('Builder & sales', 'Sales support', 'When assigned', ((C,'X5','Sales Support','AF5'),)),
    ('Builder & sales', 'Builder contact', 'When assigned', ((C,'M14','Name','U14'),)),
    ('Builder & sales', 'Builder phone', 'When available', ((C,'M15','Prefered Phone #','U15'),)),
    ('Builder & sales', 'Builder email', 'When available', ((C,'M16','Email Address','U16'),)),
    ('Production & installation', 'Jobsite ready date', 'Later / when scheduled', ((C,'G126','Jobsite Ready Date','AI126'),)),
    ('Production & installation', 'Set city / state', 'Later / when scheduled', ((P,'Y56','Set City / State','Z56'),)),
    ('Production & installation', 'Set crew', 'Later / when assigned', ((P,'Y57','Crew','Z57'),)),
    ('Production & installation', 'Crane company', 'Later / when assigned', ((P,'Y58','Crane','Z58'),)),
    ('Source metadata', 'HSG date', 'As documented', ((C,'X2','Date','AF2'),)),
    ('Additional source information', 'Primary document type', 'When available', ()),
    ('Additional source information', 'Order Spec template version', 'When available', ()),
    ('Additional source information', 'Builder number', 'When available', ()),
    ('Additional source information', 'Builder mobile phone', 'When available', ()),
    ('Additional source information', 'Builder address', 'When available', ()),
    ('Additional source information', 'Builder city', 'When available', ()),
    ('Additional source information', 'Builder state', 'When available', ()),
    ('Additional source information', 'Builder ZIP code', 'When available', ()),
    ('Additional source information', 'Area manager', 'When available', ()),
    ('Additional source information', 'Quote date', 'When available', ()),
    ('Additional source information', 'Plan revision date', 'When available', ()),
    ('Additional source information', 'Homeowner current address', 'When available', ()),
    ('Additional source information', 'Homeowner phone', 'When available', ()),
    ('Additional source information', 'Homeowner email', 'When available', ()),
    ('Additional source information', 'Requested set date', 'When available', ()),
    ('Additional source information', 'Set date (Plant Spec)', 'When available', ()),
    ('Additional source information', 'Loads', 'When available', ()),
)


def normalize(value):
    return re.sub(r'[^a-z0-9]+',' ',str(value or '').casefold()).strip()


def clean(value):
    """Suppress empty caches and common placeholders only for project metadata."""
    if value is None or isinstance(value, bool) or value == 0:
        return ''
    if isinstance(value, (datetime, date)):
        return value.date().isoformat() if isinstance(value, datetime) else value.isoformat()
    text = str(value).strip()
    if text.casefold() in {'', '0', '0.0', '-', '--', 'n/a', 'na', 'none', 'tbd', 'pending', 'not assigned', 'not available'}:
        return ''
    return text


def extract_project_information(book, filename, source, check_cancelled=None):
    """Use bounded, single-pass reads of the exact mapped cells per worksheet."""
    wanted = {}
    for _, _, _, locations in PROJECT_FIELDS:
        for sheet, label, _, value in locations:
            wanted.setdefault(sheet, set()).update((label,value))
    values = {}
    from openpyxl.utils.cell import coordinate_to_tuple
    for sheet, cells in wanted.items():
        if check_cancelled:
            check_cancelled()
        if sheet not in book.sheetnames:
            continue
        coords = {coordinate_to_tuple(cell):cell for cell in cells}
        max_row = max(r for r,c in coords)
        max_col = max(c for r,c in coords)
        for r, row in enumerate(book[sheet].iter_rows(min_row=1,max_row=max_row,max_col=max_col,values_only=True),1):
            if check_cancelled:
                check_cancelled()
            for c, value in enumerate(row,1):
                if (r,c) in coords:
                    values[(sheet,coords[(r,c)])] = value
    records = []
    for _, field, _, locations in PROJECT_FIELDS:
        if not locations:
            continue
        valid, mismatch, populated, errors = [], [], [], []
        for sheet, label, expected, cell in locations:
            if sheet not in book.sheetnames:
                continue
            record = [CATEGORY,field,'',sheet,label,cell,'',filename,source]
            actual = normalize(values.get((sheet,label)))
            expected = normalize(expected)
            # Long jobsite-ready wording contains the expected label; other labels must match.
            if not (actual == expected or (field == 'Jobsite ready date' and expected in actual)):
                record[6] = 'Mapping not confirmed - review template'
                mismatch.append(record)
                continue
            valid.append(record)
            raw = values.get((sheet,cell))
            if isinstance(raw,str) and raw in {'#REF!', '#VALUE!', '#DIV/0!', '#N/A', '#NAME?', '#NUM!', '#NULL!', '#SPILL!', '#CALC!'}:
                error = record.copy(); error[6] = 'Source formula error - review'
                errors.append(error)
                continue
            value = clean(raw)
            if field in {'Jobsite ready date', 'HSG date'} and value.startswith(('1900-', '1899-')):
                value = ''
            if value:
                record = record.copy(); record[2] = value
                populated.append(record)
        if populated:
            # Punctuation is meaningful in addresses, numbers and dates; normalize whitespace only.
            distinct = {' '.join(r[2].casefold().split()) for r in populated}
            status = ('Conflict - review' if len(distinct)>1 else
                      'Corroborated - designer verify' if len(populated)>1 else 'Candidate - designer verify')
            for record in populated:
                record[6] = status
            records.extend(populated)
        elif errors:
            records.extend(errors)
        elif valid:
            record = valid[0]; record[6] = 'Pending - not populated in source'
            records.append(record)
        elif mismatch:
            records.append(mismatch[0])
        else:
            sheet,label,_,cell = locations[0]
            records.append([CATEGORY,field,'',sheet,label,cell,'Source worksheet unavailable',filename,source])
    return records


def summarize_project_information(setup):
    """Never silently pick a value when multiple HSG documents disagree."""
    result = {}
    for section, field, guidance, _ in PROJECT_FIELDS:
        records = [r for r in setup if len(r)>=9 and r[0]==CATEGORY and r[1]==field]
        populated = [r for r in records if clean(r[2])]
        distinct = {' '.join(clean(r[2]).casefold().split()) for r in populated}
        refs = '\n'.join(dict.fromkeys(f'{r[7]} / {r[3]}!{r[5]}\n{r[8]}' for r in (populated or records)))
        if len(distinct)>1 or any('Conflict' in r[6] for r in populated):
            value = ''; status = 'Conflict - review source values'
            refs = '\n'.join(dict.fromkeys(f'{r[2]} | {r[7]} / {r[3]}!{r[5]}\n{r[8]}' for r in populated))
        elif populated:
            value = clean(populated[0][2]); status = 'Candidate - designer verify'
            if len(populated)>1: status = 'Corroborated - designer verify'
        elif any('Source formula error' in r[6] for r in records):
            value = ''; status = 'Source formula error - review'
        elif any('Pending' in r[6] for r in records):
            value = ''; status = 'Pending - not populated'
        elif any('Mapping not confirmed' in r[6] for r in records):
            value = ''; status = 'Mapping not confirmed - review'
        else:
            value = ''; status = 'Not available in selected sources'
        result[field] = dict(section=section,value=value,status=status,source=refs,guidance=guidance)
    address = result['City / State / ZIP']
    match = re.fullmatch(r'(.+?)[, ]+([A-Za-z]{2})\s+(\d{5}(?:-\d{4})?)', address['value'])
    for index, field in enumerate(('City','State','ZIP code'), 1):
        result[field] = dict(address)
        result[field]['value'] = match.group(index).strip() if match else ''
        if match:
            result[field]['status'] = 'Derived from city/state/ZIP - verify'
        elif address['value']:
            result[field]['status'] = 'Address format not recognized - enter manually'
        direct = [r for r in setup if len(r)>=9 and r[0]==CATEGORY and r[1]==field]
        if direct:
            populated = [r for r in direct if clean(r[2])]
            distinct = {' '.join(clean(r[2]).casefold().split()) for r in populated}
            result[field]['source'] = '\n'.join(dict.fromkeys(f'{r[7]} / {r[3]}!{r[5]}\n{r[8]}' for r in direct))
            if len(distinct)>1:
                result[field]['value']=''; result[field]['status']='Conflict - review source values'
                result[field]['source']='\n'.join(f'{r[2]} | {r[7]} / {r[3]}!{r[5]}\n{r[8]}' for r in populated)
            elif populated:
                result[field]['value']=clean(populated[0][2]); result[field]['status']='Candidate - designer verify'
            else:
                result[field]['value']=''; result[field]['status']=direct[0][6]
    return result


def project_heading(project_name, info):
    homeowner = info.get('Homeowner name',{}).get('value','')
    return f'{project_name} | {homeowner}' if homeowner else str(project_name)


def summary_field_rows():
    """Excel row numbers for editable project values, shared by sheet formulas."""
    sections = {}
    for section, field, _, _ in PROJECT_FIELDS:
        sections.setdefault(section, []).append(field)
        if field == 'City / State / ZIP':
            sections[section].extend(('City','State','ZIP code'))
    result = {}
    row = 5
    for fields in sections.values():
        row += 2  # section and column headings
        for field in fields:
            result[field] = row
            row += 1
        row += 1  # spacer
    return result


def summary_ref(field):
    return "'Project Summary'!B" + str(summary_field_rows()[field])


def identity_formula(project_ref, prefix='', suffix=''):
    """Fixed-reference formula; no imported values are interpolated into formulas."""
    owner = summary_ref('Homeowner name')
    return f'="{prefix}"&{project_ref}&IF({owner}="",""," | "&{owner})&"{suffix}"'


def location_formula():
    street = summary_ref('Project address')
    raw = summary_ref('City / State / ZIP')
    city, state, zip_code, county = [summary_ref(k) for k in ('City','State','ZIP code','County')]
    return (f'="Location: "&IF({street}="","",{street}&" | ")'
            f'&IF(AND({city}="",{state}="",{zip_code}=""),IF({raw}="","Pending",{raw}),'
            f'TRIM(IF({city}="","",{city})&" "&IF({state}="","",{state})&" "&IF({zip_code}="","",{zip_code})))'
            f'&IF({county}="",""," | "&{county})')
