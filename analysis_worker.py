
"""Background multiprocessing worker for project analysis."""

import time
import traceback

from config import (
    PROGRESS_UPDATE_INTERVAL,
    PROGRESS_ZIP_START,
    PROGRESS_ZIP_END,
    PROGRESS_HSG_END,
)

from zip_processor import analyze_zip
from hsg_extractor import extract_hsg


class AnalysisCancelled(Exception):
    """Raised when the user requests cancellation."""


def run_analysis(project_path, result_queue, cancel_event):
    """Analyze a project in a separate operating system process."""

    last_update = 0.0

    def check_cancelled():

        if cancel_event.is_set():
            raise AnalysisCancelled()

    def send_progress(
        percent,
        stage,
        detail="",
        force=False,
    ):

        nonlocal last_update

        check_cancelled()

        now = time.monotonic()

        if (
            not force
            and now - last_update < PROGRESS_UPDATE_INTERVAL
        ):
            return

        result_queue.put({
            "type": "progress",
            "percent": max(0, min(100, percent)),
            "stage": stage,
            "detail": detail,
        })

        last_update = now

    def zip_progress(fraction, detail):

        percent = (
            PROGRESS_ZIP_START
            + fraction
            * (PROGRESS_ZIP_END - PROGRESS_ZIP_START)
        )

        send_progress(
            percent,
            "Scanning ZIP archive",
            detail,
        )

    def hsg_progress(fraction, detail):

        percent = (
            PROGRESS_ZIP_END
            + fraction
            * (PROGRESS_HSG_END - PROGRESS_ZIP_END)
        )

        send_progress(
            percent,
            "Extracting HSG information",
            detail,
        )

    try:

        send_progress(
            0,
            "Initializing analysis",
            "Starting background process...",
            force=True,
        )

        check_cancelled()

        send_progress(
            PROGRESS_ZIP_START,
            "Scanning ZIP archive",
            "Reading archive directory...",
            force=True,
        )

        rows = analyze_zip(
            project_path,
            progress_callback=zip_progress,
            check_cancelled=check_cancelled,
        )

        check_cancelled()

        send_progress(
            PROGRESS_ZIP_END,
            "Extracting HSG information",
            f"{len(rows)} documents identified.",
            force=True,
        )

        findings, issues, setup = extract_hsg(
            project_path,
            rows,
            progress_callback=hsg_progress,
            check_cancelled=check_cancelled,
        )

        check_cancelled()

        send_progress(
            PROGRESS_HSG_END,
            "Preparing results",
            "Sending analysis results to the interface...",
            force=True,
        )

        result_queue.put({
            "type": "complete",
            "rows": rows,
            "findings": findings,
            "issues": issues,
            "setup": setup,
        })

    except AnalysisCancelled:

        result_queue.put({
            "type": "cancelled",
        })

    except Exception as exc:

        result_queue.put({
            "type": "error",
            "message": str(exc) or type(exc).__name__,
            "traceback": traceback.format_exc(),
        })
