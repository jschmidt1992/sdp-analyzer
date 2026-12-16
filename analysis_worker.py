"""Spawn-safe background analysis with progress and cancellation."""

import time
import traceback

from config import (
    PROGRESS_UPDATE_INTERVAL, PROGRESS_ZIP_START, PROGRESS_ZIP_END, PROGRESS_HSG_END,
)
from document_source import AnalysisCancelled
from file_processor import analyze_sources
from primary_document import extract_primary_document


def run_analysis(project_path, result_queue, cancel_event, excluded_ids=()):
    """Accept a legacy ZIP path or a mixed list of source dictionaries.

    The desktop GUI uses a one-way Pipe. The legacy test/API Queue still works.
    """
    use_pipe = callable(getattr(result_queue, 'send', None))
    raw_send = result_queue.send if use_pipe else result_queue.put

    class ParentDisconnected(Exception):
        pass

    def send(message):
        try:
            raw_send(message)
        except (BrokenPipeError, EOFError, OSError) as exc:
            raise ParentDisconnected() from exc

    def send_terminal(message):
        try:
            send(message)
        except ParentDisconnected:
            pass
    last_update = 0.0
    last_percent = 0.0

    def check_cancelled():
        if cancel_event.is_set():
            raise AnalysisCancelled()

    def progress(percent, stage, detail='', force=False):
        nonlocal last_update, last_percent
        check_cancelled()
        now = time.monotonic()
        if not force and now - last_update < PROGRESS_UPDATE_INTERVAL:
            return
        last_percent = max(last_percent, min(100.0, percent))
        send({'type': 'progress', 'percent': last_percent, 'stage': stage, 'detail': detail})
        last_update = now

    def inventory_progress(fraction, detail):
        progress(PROGRESS_ZIP_START + fraction * (PROGRESS_ZIP_END - PROGRESS_ZIP_START),
                 'Scanning documents', detail)

    def hsg_progress(fraction, detail):
        progress(PROGRESS_ZIP_END + fraction * (PROGRESS_HSG_END - PROGRESS_ZIP_END),
                 'Extracting primary document information', detail)

    try:
        progress(0, 'Initializing analysis', 'Starting background process...', force=True)
        progress(PROGRESS_ZIP_START, 'Scanning documents', 'Discovering selected sources...', force=True)
        rows = analyze_sources(project_path, inventory_progress, check_cancelled, excluded_ids)
        progress(PROGRESS_ZIP_END, 'Extracting primary document information',
                 f'{len(rows)} documents identified.', force=True)
        findings, issues, setup = extract_primary_document(
            project_path, rows, progress_callback=hsg_progress, check_cancelled=check_cancelled,
        )
        check_cancelled()
        progress(PROGRESS_HSG_END, 'Preparing results', 'Sending results to interface...', force=True)
        send_terminal({'type': 'complete', 'rows': rows, 'findings': findings, 'issues': issues, 'setup': setup})
    except AnalysisCancelled:
        send_terminal({'type': 'cancelled'})
    except ParentDisconnected:
        # Parent is gone; there is nowhere to send an error.
        pass
    except Exception as exc:
        send_terminal({'type': 'error', 'message': str(exc) or type(exc).__name__,
              'traceback': traceback.format_exc()})
    finally:
        if use_pipe:
            result_queue.close()
