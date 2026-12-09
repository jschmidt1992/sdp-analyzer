"""Inventory and SHA256 duplicate detection across all document sources."""

import hashlib
import zipfile
from collections import defaultdict

from config import HASH_BLOCK_SIZE, VOID_PARTS
from document_classifier import classify
from document_source import DocumentReader, discover_documents


def analyze_sources(sources, progress_callback=None, check_cancelled=None, excluded_ids=()):
    """Read every included document once for inventory, CRC and SHA256."""
    rows = []
    hashes = defaultdict(list)
    by_name = defaultdict(set)

    def check():
        if check_cancelled:
            check_cancelled()

    def report(fraction, detail):
        if progress_callback:
            progress_callback(max(0.0, min(1.0, fraction)), detail)

    check()
    documents = discover_documents(
        sources, excluded_ids,
        progress=lambda i, total, path: report(0, f'Finding sources {i}/{total}: {path}'),
        check=check,
    )
    total_files = len(documents)
    total_bytes = sum(max(1, document.size) for document in documents)
    processed_bytes = 0
    report(0, f'{total_files} documents included.')

    with DocumentReader() as reader:
        for file_number, document in enumerate(documents, 1):
            check()
            detail = f'File {file_number}/{total_files}: {document.filename}'
            report(processed_bytes / max(1, total_bytes), detail)
            category, level, stage = classify(document.filename, document.folder)
            digest_builder = hashlib.sha256()
            file_bytes = 0
            try:
                with reader.open(document) as stream:
                    while True:
                        check()
                        block = stream.read(HASH_BLOCK_SIZE)
                        if not block:
                            break
                        digest_builder.update(block)
                        file_bytes += len(block)
                        processed_bytes += len(block)
                        report(processed_bytes / max(1, total_bytes), detail)
            except zipfile.BadZipFile as exc:
                raise ValueError(f'Damaged ZIP member: {document.source_path}. {exc}') from exc
            if file_bytes != document.size:
                raise ValueError(f'Document size changed while reading: {document.source_path}')
            if file_bytes == 0:
                processed_bytes += 1
            digest = digest_builder.hexdigest()
            hashes[digest].append(len(rows))
            by_name[document.filename.casefold()].add(digest)
            void = bool(set(part.casefold() for part in document.folder.split('/')) & VOID_PARTS)
            rows.append({
                'Category': category, 'Level': level or 'General', 'Stage': stage,
                'Filename': document.filename, 'Folder': document.folder,
                'Extension': document.extension, 'Size (KB)': round(document.size / 1024, 1),
                'Document Status': ('Review: void/superseded folder' if void else 'Candidate: verify revision'),
                'Duplicate Status': '', 'SHA256': digest,
                'Path Within ZIP': document.member_name,
                'Source Type': document.source_type,
                'Source Location': document.source_location,
                'Local File Path': document.local_path,
                'ZIP Entry Number': document.member_index + 1 if document.source_type == 'ZIP' else '',
                # Internal metadata; never exported as a cell value.
                '_source_id': document.identity, '_source': document,
            })

    for indices in hashes.values():
        check()
        status = (f'Identical content ({len(indices)} copies)' if len(indices) > 1 else 'Unique content')
        for index in indices:
            rows[index]['Duplicate Status'] = status
    for row in rows:
        check()
        if len(by_name[row['Filename'].casefold()]) > 1:
            row['Duplicate Status'] += '; same name, different content'

    report(1.0, f'Completed inventory of {len(rows)} documents.')
    return rows
