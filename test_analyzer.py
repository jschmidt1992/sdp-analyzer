"""Core SDP Analyzer regression tests, updated for XlsxWriter output."""
import io
import multiprocessing as mp
import tempfile
import unittest
import warnings
import zipfile
from pathlib import Path

from openpyxl import Workbook, load_workbook
from analysis_worker import run_analysis, AnalysisCancelled
from checklist import TASKS, get_project_levels
from config import HEADERS
from document_classifier import classify
from zip_processor import analyze_zip
from hsg_extractor import extract_hsg
from workbook_generator import create_design_workbook


class TestDocumentClassifier(unittest.TestCase):
    def test_hsg_classification(self):
        self.assertEqual(classify('28113 HSG.xlsx', 'Project Root')[0], 'HSG')

    def test_structural_level(self):
        self.assertEqual(classify('28113 F1 Floor Layout.pdf', 'Shop Drawings')[1], 'F1')


class TestZipProcessor(unittest.TestCase):
    def create_test_archive(self, directory):
        path = Path(directory) / 'project.zip'
        with zipfile.ZipFile(path, 'w') as archive:
            archive.writestr('Project/Shop Drawings/F1.pdf', 'Identical content')
            archive.writestr('Project/Shop Drawings/F1 Copy.pdf', 'Identical content')
            archive.writestr('Project/Void/Old.pdf', 'Excluded content')
        return path

    def test_duplicate_detection(self):
        with tempfile.TemporaryDirectory() as directory:
            rows = analyze_zip(self.create_test_archive(directory))
            self.assertEqual(len(rows), 2)
            for row in rows:
                self.assertIn('Identical content', row['Duplicate Status'])

    def test_progress_reporting(self):
        with tempfile.TemporaryDirectory() as directory:
            updates = []
            rows = analyze_zip(self.create_test_archive(directory),
                               progress_callback=lambda f, d: updates.append((f, d)))
            self.assertEqual(len(rows), 2)
            self.assertTrue(updates)
            self.assertEqual(updates[-1][0], 1.0)
            fractions = [f for f, _ in updates]
            self.assertTrue(all(0 <= f <= 1 for f in fractions))
            self.assertEqual(fractions, sorted(fractions))

    def test_cancellation(self):
        with tempfile.TemporaryDirectory() as directory:
            def cancel():
                raise AnalysisCancelled()
            with self.assertRaises(AnalysisCancelled):
                analyze_zip(self.create_test_archive(directory), check_cancelled=cancel)

    def test_empty_archive(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'empty.zip'
            with zipfile.ZipFile(path, 'w'):
                pass
            updates = []
            self.assertEqual(analyze_zip(path, progress_callback=lambda f, d: updates.append(f)), [])
            self.assertEqual(updates[-1], 1.0)


class TestHSGExtractor(unittest.TestCase):
    def test_missing_hsg(self):
        findings, issues, setup = extract_hsg(None, [])
        self.assertEqual(findings, [])
        self.assertEqual(setup, [])
        self.assertTrue(issues)

    def test_hsg_progress_and_mapping(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'project.zip'
            workbook = Workbook()
            critical = workbook.active
            critical.title = 'Critical Information'
            critical['G19'] = 'Foundation Type'
            critical['P19'] = 'Basement'
            production = workbook.create_sheet('Production')
            production['I28'] = 'Wall Sheathing'
            production['J28'] = 'Test value'
            with io.BytesIO() as buffer:
                workbook.save(buffer)
                with zipfile.ZipFile(path, 'w') as archive:
                    archive.writestr('Project/HSG.xlsx', buffer.getvalue())
            workbook.close()
            updates = []
            _, _, setup = extract_hsg(path, analyze_zip(path),
                                      progress_callback=lambda f, d: updates.append((f,d)))
            self.assertEqual(next(r[2] for r in setup if r[1] == 'Foundation type'), 'Basement')
            self.assertTrue(updates)
            self.assertEqual(updates[-1][0], 1.0)

    def test_hsg_cancellation(self):
        def cancel():
            raise AnalysisCancelled()
        with self.assertRaises(AnalysisCancelled):
            extract_hsg(None, [], check_cancelled=cancel)


class TestChecklist(unittest.TestCase):
    def test_required_workstreams(self):
        levels = get_project_levels([])
        self.assertIn('General Setup', levels)
        self.assertIn('Final Paperwork', levels)

    def test_floor_truss_detection(self):
        self.assertIn('FT', get_project_levels([{'Level':'F1', 'Filename':'Floor Truss Layout.pdf'}]))

    def test_task_definitions(self):
        for level, tasks in TASKS.items():
            self.assertTrue(tasks, f'No tasks defined for {level}')


class TestWorkbookGenerator(unittest.TestCase):
    def test_formula_integrity(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'test.xlsx'
            row = {header: '' for header in HEADERS}
            row.update({'Level': 'F1', 'Filename': '=1+1'})
            create_design_workbook([row], path, '=1+1')
            # Read only; saving with OpenPyXL would discard unsupported checkbox metadata.
            with warnings.catch_warnings():
                warnings.filterwarnings('ignore', message='.*extension is not supported.*', category=UserWarning)
                book = load_workbook(path, data_only=False)
            try:
                master = book['Master Checklist']
                self.assertEqual(master['B4'].data_type, 'f')
                self.assertEqual((master['B2'].value, master['B2'].data_type), ('=1+1', 's'))
                self.assertEqual((book['Document Inventory']['D2'].value,
                                  book['Document Inventory']['D2'].data_type), ('=1+1', 's'))
                for index, level in enumerate(get_project_levels([row]), 8):
                    for address in ('G2', 'H2', 'I2'):
                        self.assertEqual(book[level][address].data_type, 'f')
                    for column in (2, 3, 4):
                        self.assertEqual(master.cell(index, column).data_type, 'f')
                # The OOXML default is auto; XlsxWriter omits calcMode for auto.
                self.assertIn(book.calculation.calcMode, (None, 'auto'))
                self.assertTrue(book.calculation.fullCalcOnLoad)
            finally:
                book.close()


class TestAnalysisWorker(unittest.TestCase):
    def execute_worker(self, path, cancel=False):
        context = mp.get_context('spawn')
        result_queue = context.Queue()
        cancel_event = context.Event()
        if cancel:
            cancel_event.set()
        process = context.Process(target=run_analysis, args=(str(path), result_queue, cancel_event))
        messages = []
        process.start()
        try:
            while True:
                message = result_queue.get(timeout=30)
                messages.append(message)
                if message['type'] in ('complete', 'cancelled', 'error'):
                    break
            process.join(timeout=5)
            self.assertFalse(process.is_alive())
            self.assertEqual(process.exitcode, 0)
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
            path = Path(directory) / 'project.zip'
            with zipfile.ZipFile(path, 'w') as archive:
                archive.writestr('Project/F1.pdf', 'Test document')
            messages = self.execute_worker(path)
            result = messages[-1]
            self.assertEqual(result['type'], 'complete', result)
            self.assertEqual(len(result['rows']), 1)
            self.assertTrue(any(m['type'] == 'progress' for m in messages))

    def test_worker_cancellation(self):
        self.assertEqual(self.execute_worker('unused.zip', cancel=True)[-1]['type'], 'cancelled')

    def test_worker_error(self):
        with tempfile.TemporaryDirectory() as directory:
            self.assertEqual(self.execute_worker(Path(directory)/'missing.zip')[-1]['type'], 'error')


if __name__ == '__main__':
    mp.freeze_support()
    unittest.main()
