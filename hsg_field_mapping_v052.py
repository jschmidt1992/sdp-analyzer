"""Structural Design Analyzer v0.5.2 - Critical Information field mapping.

Standalone module to integrate with v0.5.1. Does not edit or execute the HSG.
Mappings are provisional for the 28113 HSG layout; verify against other HSGs.
"""
from dataclasses import dataclass
from io import BytesIO
from typing import Optional
from zipfile import ZipFile
import re
from openpyxl import load_workbook


@dataclass(frozen=True)
class FieldMap:
    category: str
    name: str
    label_cell: str
    expected_label: str
    value_cells: tuple[str, ...]
    kind: str = 'value'


# The label and its corresponding value can be far apart in the HSG.
# Candidate cells are NOT treated as verified until their labels and values are checked.
FIELDS = (
    FieldMap('Foundation', 'Foundation type', 'G19', 'Foundation Type', ('P19',)),
    FieldMap('Foundation', 'Foundation thickness', 'G20', 'Foundation Thickness', ('P20',)),
    FieldMap('Foundation', 'Foundation height', 'G21', 'Foundation Height', ('P21',)),
    FieldMap('Floor Framing', 'Floor system', 'G37', 'Floor System', ('P37', 'M37')),
    FieldMap('Wall Framing', 'Wall height', 'G52', 'Wall Heights', ('P52', 'M52')),
    FieldMap('Openings', 'Window height', 'G53', 'Window Height', ('P53', 'M53')),
    FieldMap('Wall Framing', 'Wall sheathing', 'G59', 'Wall Sheathing', ('P59',)),
    FieldMap('Special Notes', 'Foundation notes', 'G30', 'Notes', ('J30',), 'note'),
    FieldMap('Special Notes', 'Floor framing notes', 'G45', 'Notes', ('J45',), 'note'),
    FieldMap('Special Notes', 'Wall framing notes', 'G66', 'Notes', ('J66',), 'note'),
    FieldMap('Special Notes', 'Additional wall notes', 'G82', 'Notes', ('J82',), 'note'),
    FieldMap('Special Notes', 'Other structural notes', 'G120', 'Notes', ('J120',), 'note'),
)

HEADERS = ('Category', 'Field', 'Value', 'Status', 'Worksheet', 'Label Cell',
           'Value Cell', 'Source Document', 'Source Path')


def normalize(text):
    return re.sub(r'[^a-z0-9]+', ' ', str(text).casefold()).strip()


def scalar(value):
    if value is None or value == '':
        return ''
    return str(value).strip()


def extract_critical_sheet(sheet, document, source_path):
    """Returns one row per mapped field, including missing/mismatch cases."""
    output = []
    for field in FIELDS:
        actual_label = scalar(sheet[field.label_cell].value)
        if normalize(field.expected_label) not in normalize(actual_label):
            output.append([field.category, field.name, '',
                           'Label mismatch - verify HSG template', sheet.title,
                           field.label_cell, '', document, source_path])
            continue
        found = []
        for address in field.value_cells:
            value = scalar(sheet[address].value)
            if value:
                found.append((address, value))
        if not found:
            output.append([field.category, field.name, '', 'Missing / blank',
                           sheet.title, field.label_cell, ', '.join(field.value_cells),
                           document, source_path])
            continue
        # Competing candidate locations are not silently resolved.
        unique_values = set(v for _, v in found)
        address, value = found[0]
        status = 'Conflict between candidate cells' if len(unique_values) > 1 else 'Candidate - designer verify'
        # Detect probable neighboring labels rather than treating them as values.
        if field.kind != 'note' and (value.endswith(':') or normalize(value) in {
            normalize(x.expected_label) for x in FIELDS
        }):
            status = 'Possible label instead of value'
        output.append([field.category, field.name, value[:1000], status,
                       sheet.title, field.label_cell, address, document, source_path])
    return output


def extract_hsg_setup_from_zip(zip_path, inventory_rows):
    """Reads only HSG .xlsx/.xlsm in the existing inventory, no disk extraction."""
    results = []
    notes = []
    candidates = [r for r in inventory_rows if r.get('Category') == 'HSG'
                  and r.get('Extension') in ('.xlsx', '.xlsm')]
    if not candidates:
        return results, ['No HSG Excel workbook found in scanned project folders.']
    with ZipFile(zip_path) as archive:
        for item in candidates:
            path = item['Path Within ZIP']
            try:
                info = archive.getinfo(path)
                if info.file_size > 80 * 1024 * 1024:
                    notes.append(f'{path}: skipped (over 80 MB).')
                    continue
                with archive.open(info) as stream:
                    data = stream.read()
                wb = load_workbook(BytesIO(data), read_only=True, data_only=True,
                                   keep_links=False)
                try:
                    sheets = [s for s in wb if normalize(s.title) == 'critical information']
                    if not sheets:
                        notes.append(f'{path}: Critical Information tab not found.')
                        continue
                    results.extend(extract_critical_sheet(sheets[0], item['Filename'], path))
                finally:
                    wb.close()
            except Exception as exc:
                notes.append(f'{path}: extraction failed: {type(exc).__name__}: {str(exc)[:140]}')
    return results, notes
