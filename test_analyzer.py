
"""Regression tests for the modular SDP Analyzer."""

import tempfile
import unittest
import zipfile

from pathlib import Path

from openpyxl import load_workbook

from checklist import TASKS, get_project_levels
from config import HEADERS
from document_classifier import classify
from zip_processor import analyze_zip
from hsg_extractor import extract_hsg
from workbook_generator import create_design_workbook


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


class TestZipProcessor(unittest.TestCase):

    def test_duplicate_detection(self):

        with tempfile.TemporaryDirectory() as directory:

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

            rows = analyze_zip(path)

            self.assertEqual(len(rows), 2)

            for row in rows:

                self.assertIn(
                    "Identical content",
                    row["Duplicate Status"],
                )


class TestHSGExtractor(unittest.TestCase):

    def test_missing_hsg(self):

        findings, issues, setup = extract_hsg(
            None,
            [],
        )

        self.assertEqual(findings, [])
        self.assertEqual(setup, [])
        self.assertTrue(issues)


class TestChecklist(unittest.TestCase):

    def test_required_workstreams(self):

        levels = get_project_levels([])

        self.assertIn("General Setup", levels)
        self.assertIn("Final Paperwork", levels)

    def test_floor_truss_detection(self):

        rows = [
            {
                "Level": "F1",
                "Filename": "Floor Truss Layout.pdf",
            }
        ]

        levels = get_project_levels(rows)

        self.assertIn("FT", levels)

    def test_task_definitions(self):

        for level, tasks in TASKS.items():

            self.assertTrue(
                tasks,
                f"No tasks defined for {level}",
            )


class TestWorkbookGenerator(unittest.TestCase):

    def test_formula_integrity(self):

        with tempfile.TemporaryDirectory() as directory:

            path = Path(directory) / "test.xlsx"

            rows = [
                {
                    header: ""
                    for header in HEADERS
                }
            ]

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


if __name__ == "__main__":

    unittest.main()
