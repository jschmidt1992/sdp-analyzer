"""Select one mutually exclusive primary document family per analysis."""
from document_source import is_superseded_row
from hsg_extractor import extract_hsg
from order_spec_extractor import extract_order_spec

MIXED_WARNING = 'Both active HSG and Order Specification documents were selected. Exclude the incorrect document type and reanalyze; neither primary source was extracted.'


def primary_document_type(rows):
    active={r.get('Category') for r in rows if not is_superseded_row(r) and r.get('Extension','').lower() in ('.xlsx','.xlsm')}
    hsg='HSG' in active; order='Order Specifications' in active
    return 'Conflict' if hsg and order else 'HSG' if hsg else 'Order Specification' if order else 'None'


def extract_primary_document(path, rows, progress_callback=None, check_cancelled=None):
    if check_cancelled: check_cancelled()
    kind=primary_document_type(rows)
    if kind=='Conflict':
        if progress_callback: progress_callback(1.0,'Conflicting primary document types - choose one.')
        return [],[MIXED_WARNING],[]
    if kind in ('Order Specification','HSG'):
        extractor = extract_order_spec if kind=='Order Specification' else extract_hsg
        findings, issues, setup = extractor(path,rows,progress_callback,check_cancelled)
        other = 'HSG' if kind=='Order Specification' else 'Order Specifications'
        for row in rows:
            if row.get('Category') == other and is_superseded_row(row):
                issues.append(f"Skipped superseded primary document: {row.get('Filename','')}.")
        return findings, issues, setup
    issues=['No active HSG or Order Specification Excel workbook found; primary document information remains pending. PDF extraction is not implemented.']
    for r in rows:
        if r.get('Category') in ('HSG','Order Specifications') and is_superseded_row(r):
            issues.append(f"Skipped superseded primary document: {r.get('Filename','')}.")
    if progress_callback: progress_callback(1.0,'No active primary workbook found.')
    return [],issues,[]


def findings_sheet_name(rows):
    return 'Order Spec Findings' if primary_document_type(rows)=='Order Specification' else 'HSG Findings'
