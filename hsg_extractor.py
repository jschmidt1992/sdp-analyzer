"""Read-only HSG workbook extraction from any supported document source."""

import io
from openpyxl import load_workbook

from config import (MAX_HSG_FILE_SIZE, MAX_HSG_ROWS, MAX_HSG_COLUMNS,
                    MAX_HSG_FINDINGS, HASH_BLOCK_SIZE)
from document_source import AnalysisCancelled, DocumentReader, document_from_row
from project_information import extract_project_information
from field_mappings import (CRITICAL_FIELDS, HSG_SHEET_WORDS, HSG_KEYWORDS,
                            WALL_SHEATHING_FALLBACK, norm_label)


def critical_candidates(sheet, filename, source, check_cancelled=None):
    """Preserve mapped labels, candidates, confidence and source coordinates."""
    output = []
    for category, field, label_cell, expected, candidates in CRITICAL_FIELDS:
        if check_cancelled:
            check_cancelled()
        actual = norm_label(sheet[label_cell].value)
        if norm_label(expected) not in actual:
            output.append([category, field, '', sheet.title, label_cell, '',
                           'Label mismatch - review', filename, source])
            continue
        values = []
        for cell in candidates:
            value = sheet[cell].value
            if value not in (None, ''):
                values.append((cell, str(value).strip()))
        if not values:
            output.append([category, field, '', sheet.title, label_cell,
                           ', '.join(candidates), 'Missing / blank', filename, source])
            continue
        address, value = values[0]
        status = ('Conflict - review' if len(set(v for _, v in values)) > 1
                  else 'Candidate - designer verify')
        output.append([category, field, value[:800], sheet.title, label_cell,
                       address, status, filename, source])
    seen, deduped = {}, []
    for row in output:
        if (row[0] == 'Special Notes' and row[2]
                and row[6] == 'Candidate - designer verify'):
            key = norm_label(row[2])
            if key in seen:
                existing = deduped[seen[key]]
                existing[4] += '; ' + row[4]
                existing[5] += '; ' + row[5]
                existing[6] = 'Consolidated duplicate - designer verify'
                continue
            seen[key] = len(deduped)
        deduped.append(row)
    return deduped


def apply_wall_sheathing_fallback(book, setup, source):
    mapping = WALL_SHEATHING_FALLBACK
    sheathing = next((row for row in setup if row[1] == mapping['field']
                      and row[8] == source), None)
    if (not sheathing or sheathing[6] != 'Missing / blank'
            or mapping['worksheet'] not in book.sheetnames):
        return
    production = book[mapping['worksheet']]
    label = production[mapping['label_cell']].value
    value = production[mapping['value_cell']].value
    if mapping['expected_label'] in norm_label(label) and value not in (None, ''):
        sheathing[2] = str(value)
        sheathing[3] = mapping['worksheet']
        sheathing[4] = mapping['label_cell']
        sheathing[5] = mapping['value_cell']
        sheathing[6] = 'Secondary Production source - designer verify'


def extract_hsg(path, inventory_rows, progress_callback=None, check_cancelled=None):
    """Return (findings, issues, setup); the legacy ZIP-path API still works.

    Only classified HSG XLSX/XLSM files are opened. No macros are executed.
    """
    findings, issues, setup = [], [], []

    def check():
        if check_cancelled:
            check_cancelled()

    def report(fraction, detail):
        if progress_callback:
            progress_callback(max(0.0, min(1.0, fraction)), detail)

    candidates = [row for row in inventory_rows if row['Category'] == 'HSG'
                  and row['Extension'] in ('.xlsm', '.xlsx')]
    total_books = len(candidates)
    check()
    if not candidates:
        issues.append('No HSG Excel workbook found in selected documents; HSG PDFs are not parsed.')
        report(1.0, 'No HSG workbooks found.')
        return findings, issues, setup

    with DocumentReader() as reader:
        for book_index, entry in enumerate(candidates):
            check()
            filename = entry['Filename']
            source = filename
            book_end = (book_index + 1) / total_books
            report(book_index / total_books,
                   f'Opening HSG {book_index + 1}/{total_books}: {filename}')
            try:
                document = document_from_row(entry, path)
                source = document.source_path
                if document.size > MAX_HSG_FILE_SIZE:
                    issues.append(source + ': exceeds 80 MB uncompressed safety limit.')
                    report(book_end, f'Skipped oversized HSG: {filename}')
                    continue
                with io.BytesIO() as buffer:
                    with reader.open(document) as stream:
                        while True:
                            check()
                            block = stream.read(HASH_BLOCK_SIZE)
                            if not block:
                                break
                            buffer.write(block)
                            if buffer.tell() > MAX_HSG_FILE_SIZE:
                                raise ValueError('HSG exceeds configured file size limit.')
                    buffer.seek(0)
                    check()
                    book = load_workbook(buffer, read_only=True, data_only=True,
                                         keep_links=False)
                    try:
                        project_records = extract_project_information(book, filename, source, check)
                        total_sheets = max(1, len(book.worksheets))
                        for sheet_index, sheet in enumerate(book.worksheets):
                            check()
                            sheet_start = (book_index + sheet_index / total_sheets) / total_books
                            sheet_end = (book_index + (sheet_index + 1) / total_sheets) / total_books
                            detail = f'HSG {book_index + 1}/{total_books}: {filename} | {sheet.title}'
                            report(sheet_start, detail)
                            if 'critical' in sheet.title.casefold():
                                setup.extend(critical_candidates(sheet, filename, source, check))
                                check()
                                apply_wall_sheathing_fallback(book, setup, source)
                                report(sheet_end, detail)
                                continue
                            if not any(word in sheet.title.casefold() for word in HSG_SHEET_WORDS):
                                continue
                            if sheet.max_row and sheet.max_row > MAX_HSG_ROWS:
                                issues.append(source + ' / ' + sheet.title + ': sheet too large; skipped.')
                                continue
                            row_limit = min(sheet.max_row or 1, MAX_HSG_ROWS)
                            column_limit = min(sheet.max_column or 1, MAX_HSG_COLUMNS)
                            for row_number, row in enumerate(sheet.iter_rows(
                                    min_row=1, max_row=row_limit, max_col=column_limit), 1):
                                check()
                                if row_number % 25 == 0:
                                    fraction = sheet_start + (row_number / max(1, row_limit)) * (sheet_end - sheet_start)
                                    report(fraction, f'{detail} | Row {row_number}/{row_limit}')
                                for pos, cell in enumerate(row[:-1]):
                                    label = cell.value
                                    if not isinstance(label, str):
                                        continue
                                    label = label.strip()
                                    if not 3 <= len(label) <= 100:
                                        continue
                                    if not any(word in label.casefold() for word in HSG_KEYWORDS):
                                        continue
                                    neighbor = row[pos + 1]
                                    value = neighbor.value
                                    if value is None or value == '':
                                        continue
                                    if isinstance(value, str) and value.lstrip().startswith('='):
                                        value = "'" + value
                                    if isinstance(value, str) and len(value) > 600:
                                        value = value[:600] + ' [truncated]'
                                    findings.append([filename, sheet.title, cell.coordinate,
                                                     label, neighbor.coordinate, str(value),
                                                     'Candidate - designer verification required', source])
                                    if len(findings) >= MAX_HSG_FINDINGS:
                                        issues.append(f'Reached {MAX_HSG_FINDINGS} extracted entries; remaining cells skipped.')
                                        report(1.0, 'HSG extraction limit reached.')
                                        setup.extend(project_records)
                                        return findings, issues, setup
                            report(sheet_end, detail)
                    finally:
                        book.close()
                    setup.extend(project_records)
            except AnalysisCancelled:
                raise
            except Exception as exc:
                check()
                issues.append(source + ': could not read HSG (' + str(exc)[:180] + ')')
            report(book_end, f'Finished HSG: {filename}')
    if not findings:
        issues.append('No adjacent labeled values found; layout may use merged or distant fields.')
    report(1.0, f'{len(setup)} setup candidates; {len(findings)} secondary findings.')
    return findings, issues, setup
