
"""Regression tests for the modular SDP Analyzer."""

import io
import multiprocessing as mp
import tempfile
import unittest
import zipfile

from pathlib import Path

from openpyxl import Workbook, load_workbook

from analysis_worker import (
    run_analysis,
    AnalysisCancelled,
)

from checklist import (
    TASKS,
    get_project_levels,
)

from config import HEADERS

from document_classifier import classify
from zip_processor import analyze_zip
from hsg_extractor import extract_hsg
from workbook_generator import create_design_workbook


# ============================================================
# DOCUMENT CLASSIFICATION
# ============================================================

class TestDocumentClassifier(unittest.TestCase):

    def test_hsg_classification(self):

        category, level, stage = classify(
            "28113 HSG.xlsx",
            "Project Root",
        )

        self.assertEqual(category, "HSG")

    def test_structural_level(self):

        category, level, stage = classify(
            "28113 F1 Floor Layout.pdf",
            "Shop Drawings",
        )

        self.assertEqual(level, "F1")


# ============================================================
# ZIP PROCESSING
# ============================================================

class TestZipProcessor(unittest.TestCase):

    def create_test_archive(self, directory):

        path = Path(directory) / "project.zip"

        with zipfile.ZipFile(path, "w") as archive:

            archive.writestr(
                "Project/Shop Drawings/F1.pdf",
                "Identical content",
            )

            archive.writestr(
                "Project/Shop Drawings/F1 Copy.pdf",
                "Identical content",
            )

            archive.writestr(
                "Project/Void/Old.pdf",
                "Excluded content",
            )

        return path

    def test_duplicate_detection(self):

        with tempfile.TemporaryDirectory() as directory:

            path = self.create_test_archive(directory)

            rows = analyze_zip(path)

            self.assertEqual(len(rows), 2)

            for row in rows:

                self.assertIn(
                    "Identical content",
                    row["Duplicate Status"],
                )

    def test_progress_reporting(self):

        with tempfile.TemporaryDirectory() as directory:

            path = self.create_test_archive(directory)

            updates = []

            rows = analyze_zip(
                path,
                progress_callback=lambda fraction, detail:
                    updates.append((fraction, detail)),
            )

            self.assertEqual(len(rows), 2)

            self.assertTrue(updates)

            self.assertEqual(
                updates[-1][0],
                1.0,
            )

            fractions = [
                fraction
                for fraction, _ in updates
            ]

            self.assertTrue(
                all(
                    0 <= fraction <= 1
                    for fraction in fractions
                )
            )

            self.assertEqual(
                fractions,
                sorted(fractions),
            )

    def test_cancellation(self):

        with tempfile.TemporaryDirectory() as directory:

            path = self.create_test_archive(directory)

            def cancel():

                raise AnalysisCancelled()

            with self.assertRaises(AnalysisCancelled):

                analyze_zip(
                    path,
                    check_cancelled=cancel,
                )

    def test_empty_archive(self):

        with tempfile.TemporaryDirectory() as directory:

            path = Path(directory) / "empty.zip"

            with zipfile.ZipFile(path, "w"):
                pass

            updates = []

            rows = analyze_zip(
                path,
                progress_callback=lambda fraction, detail:
                    updates.append(fraction),
            )

            self.assertEqual(rows, [])

            self.assertEqual(
                updates[-1],
                1.0,
            )


# ============================================================
# HSG EXTRACTION
# ============================================================

class TestHSGExtractor(unittest.TestCase):

    def test_missing_hsg(self):

        findings, issues, setup = extract_hsg(
            None,
            [],
        )

        self.assertEqual(findings, [])
        self.assertEqual(setup, [])
        self.assertTrue(issues)

    def test_hsg_progress_and_mapping(self):

        with tempfile.TemporaryDirectory() as directory:

            path = Path(directory) / "project.zip"

            workbook = Workbook()

            critical = workbook.active

            critical.title = "Critical Information"

            critical["G19"] = "Foundation Type"
            critical["P19"] = "Basement"

            production = workbook.create_sheet(
                "Production"
            )

            production["I28"] = "Wall Sheathing"
            production["J28"] = "Test value"

            buffer = io.BytesIO()

            workbook.save(buffer)
            workbook.close()

            with zipfile.ZipFile(path, "w") as archive:

                archive.writestr(
                    "Project/HSG.xlsx",
                    buffer.getvalue(),
                )

            buffer.close()

            rows = analyze_zip(path)

            updates = []

            findings, issues, setup = extract_hsg(
                path,
                rows,
                progress_callback=lambda fraction, detail:
                    updates.append((fraction, detail)),
            )

            foundation = next(
                row
                for row in setup
                if row[1] == "Foundation type"
            )

            self.assertEqual(
                foundation[2],
                "Basement",
            )

            self.assertTrue(updates)

            self.assertEqual(
                updates[-1][0],
                1.0,
            )

    def test_hsg_cancellation(self):

        def cancel():

            raise AnalysisCancelled()

        with self.assertRaises(AnalysisCancelled):

            extract_hsg(
                None,
                [],
                check_cancelled=cancel,
            )


# ============================================================
# STRUCTURAL CHECKLISTS
# ============================================================

class TestChecklist(unittest.TestCase):

    def test_required_workstreams(self):

        levels = get_project_levels([])

        self.assertIn("General Setup", levels)
        self.assertIn("Final Paperwork", levels)

    def test_floor_truss_detection(self):

        rows = [{
            "Level": "F1",
            "Filename": "Floor Truss Layout.pdf",
        }]

        levels = get_project_levels(rows)

        self.assertIn("FT", levels)

    def test_task_definitions(self):

        for level, tasks in TASKS.items():

            self.assertTrue(
                tasks,
                f"No tasks defined for {level}",
            )


# ============================================================
# WORKBOOK GENERATION
# ============================================================

class TestWorkbookGenerator(unittest.TestCase):

    def test_formula_integrity(self):

        with tempfile.TemporaryDirectory() as directory:

            path = Path(directory) / "test.xlsx"

            rows = [{
                header: ""
                for header in HEADERS
            }]

            rows[0]["Level"] = "F1"
            rows[0]["Filename"] = "=1+1"

            create_design_workbook(
                rows,
                path,
                "=1+1",
            )

            workbook = load_workbook(
                path,
                data_only=False,
            )

            try:

                master = workbook["Master Checklist"]

                self.assertEqual(
                    master["B4"].data_type,
                    "f",
                )

                self.assertEqual(
                    master["B2"].data_type,
                    "s",
                )

                self.assertEqual(
                    master["B2"].value,
                    "=1+1",
                )

                inventory = workbook[
                    "Document Inventory"
                ]

                self.assertEqual(
                    inventory["D2"].data_type,
                    "s",
                )

                self.assertEqual(
                    inventory["D2"].value,
                    "=1+1",
                )

                levels = get_project_levels(rows)

                for index, level in enumerate(levels, 8):

                    sheet = workbook[level]

                    for address in ("G2", "H2", "I2"):

                        self.assertEqual(
                            sheet[address].data_type,
                            "f",
                        )

                    for column in (2, 3, 4):

                        self.assertEqual(
                            master.cell(
                                index,
                                column,
                            ).data_type,
                            "f",
                        )

                self.assertEqual(
                    workbook.calculation.calcMode,
                    "auto",
                )

            finally:

                workbook.close()


# ============================================================
# MULTIPROCESSING
# ============================================================

class TestAnalysisWorker(unittest.TestCase):

    def execute_worker(self, path, cancel=False):

        context = mp.get_context("spawn")

        result_queue = context.Queue()

        cancel_event = context.Event()

        if cancel:
            cancel_event.set()

        process = context.Process(
            target=run_analysis,
            args=(
                str(path),
                result_queue,
                cancel_event,
            ),
        )

        messages = []

        process.start()

        try:

            while True:

                message = result_queue.get(
                    timeout=30
                )

                messages.append(message)

                if message["type"] in (
                    "complete",
                    "cancelled",
                    "error",
                ):
                    break

            process.join(timeout=5)

            self.assertFalse(
                process.is_alive()
            )

            self.assertEqual(
                process.exitcode,
                0,
            )

            return messages

        finally:

            if process.is_alive():

                process.terminate()
                process.join(timeout=3)

            if process.is_alive():

                process.kill()
                process.join(timeout=3)

            if not process.is_alive():
                process.close()

            result_queue.close()
            result_queue.join_thread()

    def test_worker_completes(self):

        with tempfile.TemporaryDirectory() as directory:

            path = Path(directory) / "project.zip"

            with zipfile.ZipFile(path, "w") as archive:

                archive.writestr(
                    "Project/F1.pdf",
                    "Test document",
                )

            messages = self.execute_worker(path)

            result = messages[-1]

            self.assertEqual(
                result["type"],
                "complete",
                result,
            )

            self.assertEqual(
                len(result["rows"]),
                1,
            )

            self.assertTrue(
                any(
                    message["type"] == "progress"
                    for message in messages
                )
            )

    def test_worker_cancellation(self):

        messages = self.execute_worker(
            "unused.zip",
            cancel=True,
        )

        self.assertEqual(
            messages[-1]["type"],
            "cancelled",
        )

    def test_worker_error(self):

        with tempfile.TemporaryDirectory() as directory:

            path = Path(directory) / "missing.zip"

            messages = self.execute_worker(path)

            self.assertEqual(
                messages[-1]["type"],
                "error",
            )


if __name__ == "__main__":

    mp.freeze_support()

    unittest.main()
