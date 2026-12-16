"""Unified, read-only document access for ZIPs, local files and folders."""

import json
import os
import re
import zipfile
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path, PurePosixPath

from config import VOID_PARTS
from document_classifier import is_calcs_folder
from project_naming import is_generated_workbook


class AnalysisCancelled(Exception):
    """Raised when the user cancels an analysis."""


def path_key(path):
    """Stable path comparison, including Windows case normalization."""
    return os.path.normcase(os.path.abspath(os.fspath(path)))


def normalize_sources(sources):
    """Accept explicit source dictionaries or legacy path arguments.

    A source is {'kind': 'zip'|'file'|'folder', 'path': '/absolute/path'}.
    Directly selected ZIP files are treated as archives, not inventory members.
    """
    if sources is None:
        return []
    if isinstance(sources, (str, os.PathLike, dict)):
        sources = [sources]
    result, seen = [], set()
    for source in sources:
        if isinstance(source, dict):
            kind = str(source['kind']).lower()
            path = Path(source['path']).expanduser()
        else:
            path = Path(source).expanduser()
            kind = 'folder' if path.is_dir() else 'file'
        if kind == 'file' and path.suffix.lower() == '.zip':
            kind = 'zip'
        if kind not in {'zip', 'file', 'folder'}:
            raise ValueError(f'Unknown source type: {kind}')
        path = path.resolve()
        key = (kind, path_key(path))
        if key not in seen:
            seen.add(key)
            result.append({'kind': kind, 'path': str(path)})
    return result


def allowed_path(parts):
    """Apply the existing project-folder rules to ZIP and folder imports."""
    folders = parts[:-1]
    if any(part.casefold() in VOID_PARTS for part in folders):
        return False
    if len(folders) <= 1:
        return True
    return (
        len(folders) == 2
        and re.sub(r'[^a-z0-9]', '', folders[0].casefold()) == 'shopdrawings'
        and is_calcs_folder(folders[1])
    )


SUPERSEDED_STATUS = 'Review: void/superseded folder'


def is_superseded(document):
    """Check full source ancestry, including stripped ZIP wrapper directories.

    Use exact configured directory names, not speculative filename heuristics.
    """
    def parent_parts(path):
        return PurePosixPath(str(path).replace('\\', '/')).parts[:-1]

    paths = parent_parts(document.source_location)
    if document.source_type == 'ZIP':
        paths += parent_parts(document.member_name)
    else:
        paths += parent_parts(document.local_path)
    folders = PurePosixPath(document.folder.replace('\\', '/')).parts
    return any(part.casefold() in VOID_PARTS for part in paths + folders)


def is_superseded_row(row):
    """Legacy-compatible predicate for inventory rows and explicit source paths."""
    if str(row.get('Document Status', '')).startswith(SUPERSEDED_STATUS):
        return True
    folder = PurePosixPath(str(row.get('Folder', '')).replace('\\', '/')).parts
    source_paths = [row.get(k, '') for k in ('Local File Path', 'Path Within ZIP', 'Source Location')]
    parts = folder
    for path in source_paths:
        parts += PurePosixPath(str(path).replace('\\', '/')).parts[:-1]
    return any(part.casefold() in VOID_PARTS for part in parts)


@dataclass(frozen=True)
class DocumentSource:
    """Serializable description of one document, not an open file handle."""

    source_type: str
    source_location: str
    filename: str
    folder: str
    size: int
    local_path: str = ''
    member_name: str = ''
    member_index: int = -1
    crc: int = -1
    mtime_ns: int = -1

    @property
    def identity(self):
        # A ZIP may contain two different entries with the same raw member name.
        if self.source_type == 'ZIP':
            parts = ['zip', path_key(self.source_location), self.member_index,
                     self.member_name, self.crc, self.size]
        else:
            parts = ['file', path_key(self.local_path)]
        return json.dumps(parts, ensure_ascii=True, separators=(',', ':'))

    @property
    def source_path(self):
        if self.source_type == 'ZIP':
            return (f'{self.source_location} :: {self.member_name}'
                    f' [entry {self.member_index + 1}]')
        return self.local_path

    @property
    def extension(self):
        return Path(self.filename).suffix.lower()


def local_document(path, source_type='File', root=None):
    path = Path(path).resolve(strict=True)
    if not path.is_file():
        raise ValueError(f'Not a regular file: {path}')
    stat = path.stat()
    folder = 'Project Root'
    if root is not None:
        relative = path.parent.relative_to(root)
        if relative.parts:
            folder = relative.as_posix()
    else:
        # A directly selected document may be in a known calculation folder.
        folder = path.parent.name or 'Project Root'
    return DocumentSource(
        source_type=source_type,
        source_location=str(root if root is not None else path),
        filename=path.name, folder=folder, size=stat.st_size,
        local_path=str(path), mtime_ns=stat.st_mtime_ns,
    )


def iter_zip_documents(path, check=lambda: None):
    """List eligible ZIP entries without extracting any data to disk."""
    path = Path(path).resolve(strict=True)
    with zipfile.ZipFile(path) as archive:
        entries = [(i, info) for i, info in enumerate(archive.infolist())
                   if not info.is_dir()]
        paths = [PurePosixPath(info.filename.replace('\\', '/')).parts
                 for _, info in entries]
        wrapper = bool(paths and all(len(parts) >= 2 and parts[0] == paths[0][0]
                                     for parts in paths))
        for (index, info), raw_parts in zip(entries, paths):
            check()
            parts = raw_parts[1:] if wrapper else raw_parts
            if not parts or not allowed_path(parts):
                continue
            yield DocumentSource(
                source_type='ZIP', source_location=str(path),
                filename=parts[-1], folder='/'.join(parts[:-1]) or 'Project Root',
                size=info.file_size, member_name=info.filename,
                member_index=index, crc=info.CRC,
            )


def _linked(path):
    # Python 3.12+ on Windows also exposes is_junction(). Avoid following either.
    return path.is_symlink() or getattr(path, 'is_junction', lambda: False)()


def iter_folder_documents(path, check=lambda: None):
    """Scan an explicitly selected project root using the ZIP folder rules."""
    root = Path(path).resolve(strict=True)
    if not root.is_dir():
        raise ValueError(f'Not a folder: {root}')

    def raise_walk_error(error):
        raise error

    for directory, subdirs, filenames in os.walk(
        root, topdown=True, followlinks=False, onerror=raise_walk_error,
    ):
        check()
        directory = Path(directory)
        subdirs[:] = sorted(
            name for name in subdirs
            if not _linked(directory / name)
            and allowed_path((*(directory / name).relative_to(root).parts, '_'))
        )
        for name in sorted(filenames):
            check()
            candidate = directory / name
            if _linked(candidate) or not candidate.is_file() or is_generated_workbook(candidate):
                continue
            if allowed_path(candidate.relative_to(root).parts):
                yield local_document(candidate, source_type='Folder', root=root)


def discover_documents(sources, excluded_ids=(), progress=None, check=lambda: None):
    """Enumerate selected documents, suppress repeated physical local files."""
    specs = normalize_sources(sources)
    excluded = set(excluded_ids or ())
    seen = set()
    result = []
    for index, spec in enumerate(specs, 1):
        check()
        if progress:
            progress(index, len(specs), spec['path'])
        kind, path = spec['kind'], spec['path']
        if kind == 'zip':
            documents = iter_zip_documents(path, check)
        elif kind == 'folder':
            documents = iter_folder_documents(path, check)
        else:
            documents = (local_document(path),)
        for document in documents:
            check()
            key = document.identity
            if key in seen or key in excluded:
                continue
            seen.add(key)
            result.append(document)
    return result


class DocumentReader:
    """Open individual documents; cache at most one archive at a time."""

    def __init__(self):
        self.archive = None
        self.archive_path = None
        self.entries = []

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc, tb):
        self.close()

    def close(self):
        if self.archive is not None:
            self.archive.close()
        self.archive = None
        self.archive_path = None
        self.entries = []

    def _get_archive(self, path):
        if self.archive is None or path_key(path) != self.archive_path:
            self.close()
            self.archive = zipfile.ZipFile(path)
            self.archive_path = path_key(path)
            self.entries = self.archive.infolist()
        return self.archive

    @contextmanager
    def open(self, document):
        if document.source_type == 'ZIP':
            archive = self._get_archive(document.source_location)
            index = document.member_index
            if not 0 <= index < len(self.entries):
                raise ValueError(f'ZIP changed since scanning: {document.source_path}')
            info = self.entries[index]
            if (info.filename, info.file_size, info.CRC) != (
                document.member_name, document.size, document.crc,
            ):
                raise ValueError(f'ZIP changed since scanning: {document.source_path}')
            with archive.open(info) as stream:
                yield stream
        else:
            with open(document.local_path, 'rb') as stream:
                before = os.fstat(stream.fileno())
                expected = (document.size, document.mtime_ns)
                if (before.st_size, before.st_mtime_ns) != expected:
                    raise ValueError(f'File changed since scanning: {document.local_path}')
                yield stream
                after = os.fstat(stream.fileno())
                if (after.st_size, after.st_mtime_ns) != expected:
                    raise ValueError(f'File changed while being read: {document.local_path}')


def document_from_row(row, legacy_zip=None):
    """Read new inventory metadata or support legacy ZIP-only callers."""
    document = row.get('_source')
    if isinstance(document, DocumentSource):
        return document
    if row.get('Local File Path'):
        return local_document(row['Local File Path'])
    archive_path = row.get('Source Location') or legacy_zip
    member = row.get('Path Within ZIP')
    if not archive_path or not member:
        raise ValueError('Inventory row has no readable document source.')
    # Legacy rows did not store entry indexes. New rows always do.
    with zipfile.ZipFile(archive_path) as archive:
        entries = archive.infolist()
        info = archive.getinfo(member)
        index = next(i for i in range(len(entries) - 1, -1, -1)
                     if entries[i] is info)
        return DocumentSource(
            'ZIP', str(Path(archive_path).resolve()), row['Filename'],
            row.get('Folder', 'Project Root'), info.file_size,
            member_name=info.filename, member_index=index, crc=info.CRC,
        )
