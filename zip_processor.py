"""Compatibility interface for the original ZIP-only analyzer."""

from document_source import allowed_path
from file_processor import analyze_sources


def analyze_zip(path, progress_callback=None, check_cancelled=None):
    """Preserve the original ZIP API while using the common inventory engine."""
    return analyze_sources(
        [{'kind': 'zip', 'path': str(path)}],
        progress_callback=progress_callback,
        check_cancelled=check_cancelled,
    )
