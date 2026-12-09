"""Additional v0.7.2 regressions. The original test_analyzer.py stays in place."""

import hashlib
import io
import multiprocessing as mp
import tempfile
import time
import unittest
import warnings
import zipfile
from pathlib import Path

from openpyxl import Workbook, load_workbook

from analysis_worker import run_analysis, AnalysisCancelled
from config import HEADERS
from document_source import DocumentReader, normalize_sources, document_from_row
from file_processor import analyze_sources
from hsg_extractor import extract_hsg
from project_naming import suggest_project_name, safe_filename_component
from workbook_generator import create_design_workbook, export_workbook
from zip_processor import analyze_zip


def hsg_bytes(foundation='Basement'):
    book = Workbook()
    critical = book.active
    critical.title = 'Critical Information'
    critical['G19'] = 'Foundation Type'
    critical['P19'] = foundation
    critical['G59'] = 'Wall Sheathing'
    critical['G30'] = critical['G45'] = 'Notes'
    critical['J30'] = critical['J45'] = 'Identical note'
    production = book.create_sheet('Production')
    production['I28'] = 'Wall Sheathing'
    production['J28'] = 'Test sheathing'
    production['A1'] = 'Roof notes'
    production['B1'] = 'Test note'
    with io.BytesIO() as buffer:
        book.save(buffer)
        data = buffer.getvalue()
    book.close()
    return data


def source(kind, path):
    return {'kind': kind, 'path': str(path)}


class FlexibleImportTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.base = Path(self.temp.name)

    def test_mixed_sources_and_global_duplicates(self):
        archive = self.base / '28113.zip'
        with zipfile.ZipFile(archive, 'w') as z:
            z.writestr('Project/Shop Drawings/F1.pdf', b'same')
            z.writestr('Project/Contract & Job Info/28113 - HSG.xlsx', hsg_bytes())
            z.writestr('Project/Void/old.pdf', b'void')
        file = self.base / 'F1.pdf'
        file.write_bytes(b'same')
        folder = self.base / 'project'
        folder.mkdir()
        (folder / 'F1.pdf').write_bytes(b'different')
        (folder / 'S1.pdf').write_bytes(b'wall')
        specs = [source('zip', archive), source('file', file), source('folder', folder)]
        updates = []
        rows = analyze_sources(specs, lambda fraction, detail: updates.append(fraction))
        self.assertEqual(len(rows), 5)
        self.assertEqual({r['Source Type'] for r in rows}, {'ZIP', 'File', 'Folder'})
        same = [r for r in rows if r['SHA256'] == hashlib.sha256(b'same').hexdigest()]
        self.assertEqual(len(same), 2)
        for row in same:
            self.assertIn('Identical content (2 copies)', row['Duplicate Status'])
            self.assertIn('same name, different content', row['Duplicate Status'])
        self.assertNotIn('old.pdf', [r['Filename'] for r in rows])
        self.assertEqual(updates[-1], 1.0)
        self.assertEqual(updates, sorted(updates))

    def test_file_folder_overlap_not_counted_twice(self):
        folder = self.base / 'project'
        folder.mkdir()
        file = folder / 'F1.pdf'
        file.write_bytes(b'contents')
        rows = analyze_sources([source('file', file), source('folder', folder), source('file', file)])
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]['Duplicate Status'], 'Unique content')
        self.assertEqual(len(normalize_sources([source('file', file), source('file', file)])), 1)

    def test_folder_rules_and_explicit_override(self):
        root = self.base / 'project'
        paths = [root / 'Void' / 'old.pdf', root / 'Shop Drawings' / 'Calcs' / 'beam.pdf',
                 root / 'Other' / 'Nested' / 'deep.pdf', root / 'F1.pdf',
                 root / '28113_StructuralDesignWorkbook_v071.xlsx']
        for file in paths:
            file.parent.mkdir(parents=True, exist_ok=True)
            file.write_bytes(file.name.encode())
        rows = analyze_sources([source('folder', root), source('file', paths[2])])
        self.assertEqual({r['Filename'] for r in rows}, {'beam.pdf', 'F1.pdf', 'deep.pdf'})
        explicit = analyze_sources([source('file', paths[4])])
        self.assertEqual(len(explicit), 1)

    def test_archive_entry_identity_for_duplicate_names(self):
        archive = self.base / 'project.zip'
        with warnings.catch_warnings():
            warnings.simplefilter('ignore', UserWarning)
            with zipfile.ZipFile(archive, 'w') as z:
                z.writestr('project/HSG.xlsx', hsg_bytes('First'))
                z.writestr('project/HSG.xlsx', hsg_bytes('Second'))
        rows = analyze_zip(archive)
        self.assertEqual(len(rows), 2)
        self.assertNotEqual(rows[0]['_source_id'], rows[1]['_source_id'])
        self.assertEqual([r['ZIP Entry Number'] for r in rows], [1, 2])
        self.assertNotEqual(rows[0]['SHA256'], rows[1]['SHA256'])
        _, _, setup = extract_hsg(archive, rows)
        self.assertEqual([r[2] for r in setup if r[1] == 'Foundation type'], ['First', 'Second'])
        self.assertEqual(len({r[8] for r in setup if r[1] == 'Foundation type'}), 2)

    def test_backslash_zip_member(self):
        """Verify ZIP member handling across operating systems."""

        member_names = (
            "Project\\Contract & Job Info\\HSG.xlsx",
            "Project/Contract & Job Info/HSG.xlsx",
        )

        for index, member_name in enumerate(member_names):

            with self.subTest(member_name=member_name):

                archive = self.base / f"project_{index}.zip"

                with zipfile.ZipFile(archive, "w") as z:

                    z.writestr(member_name, hsg_bytes())

                # Python may normalize ZIP path separators
                # differently depending on the operating system.
                with zipfile.ZipFile(archive, "r") as z:

                    actual_member_name = z.infolist()[0].filename

                # Verify the logical document path.
                self.assertEqual(
                    actual_member_name.replace("\\", "/"),
                    member_name.replace("\\", "/"),
                )

                # Analyze the archive.
                rows = analyze_zip(archive)

                self.assertEqual(len(rows), 1)

                self.assertEqual(
                    rows[0]["Path Within ZIP"],
                    actual_member_name,
                )

                self.assertEqual(
                    rows[0]["Filename"],
                    "HSG.xlsx",
                )

                self.assertEqual(
                    rows[0]["Category"],
                    "HSG",
                )

                # Verify that HSG extraction succeeds.
                _, _, setup = extract_hsg(archive, rows)

                self.assertTrue(
                    any(
                        row[1] == "Foundation type"
                        and row[2] == "Basement"
                        for row in setup
                    )
                )

    def test_local_hsg_and_fallback(self):
        file = self.base / '28113 - HSG.xlsm'
        data = hsg_bytes()
        file.write_bytes(data)
        rows = analyze_sources([source('file', file)])
        updates = []
        findings, issues, setup = extract_hsg(None, rows, lambda fraction, detail: updates.append(fraction))
        self.assertFalse(issues, issues)
        self.assertTrue(findings)
        foundation = next(r for r in setup if r[1] == 'Foundation type')
        self.assertEqual(foundation[2], 'Basement')
        self.assertEqual(foundation[8], str(file.resolve()))
        sheathing = next(r for r in setup if r[1] == 'Wall sheathing')
        self.assertEqual(sheathing[2], 'Test sheathing')
        self.assertEqual(sheathing[3], 'Production')
        self.assertEqual(sheathing[5], 'J28')
        notes = [r for r in setup if r[2] == 'Identical note']
        self.assertEqual(len(notes), 1)
        self.assertEqual(notes[0][5], 'J30; J45')
        self.assertEqual(updates[-1], 1.0)
        self.assertEqual(updates, sorted(updates))
        self.assertEqual(file.read_bytes(), data)

    def test_exclusion_rebuilds_duplicates_and_extraction(self):
        file = self.base / 'HSG.xlsx'
        file.write_bytes(hsg_bytes())
        archive = self.base / 'project.zip'
        with zipfile.ZipFile(archive, 'w') as z:
            z.writestr('Project/HSG.xlsx', file.read_bytes())
        specs = [source('zip', archive), source('file', file)]
        rows = analyze_sources(specs)
        filtered = analyze_sources(specs, excluded_ids=[rows[0]['_source_id']])
        self.assertEqual(len(filtered), 1)
        self.assertEqual(filtered[0]['Duplicate Status'], 'Unique content')
        _, _, setup = extract_hsg(None, filtered)
        self.assertEqual(len([r for r in setup if r[1] == 'Foundation type']), 1)
        empty = analyze_sources(specs, excluded_ids=[r['_source_id'] for r in rows])
        self.assertEqual(empty, [])
        self.assertEqual(len(analyze_sources(specs)), 2)

    def test_corruption_and_changed_local_source(self):
        archive = self.base / 'bad.zip'
        with zipfile.ZipFile(archive, 'w', compression=zipfile.ZIP_STORED) as z:
            z.writestr('Project/F1.pdf', b'CRC_TEST_PAYLOAD')
        data = archive.read_bytes().replace(b'CRC_TEST_PAYLOAD', b'BAD_TEST_PAYLOAD', 1)
        archive.write_bytes(data)
        with self.assertRaises((ValueError, zipfile.BadZipFile)):
            analyze_zip(archive)
        file = self.base / 'F1.pdf'
        file.write_bytes(b'old')
        row = analyze_sources([file])[0]
        file.write_bytes(b'new content')
        with DocumentReader() as reader:
            with self.assertRaises(ValueError):
                with reader.open(document_from_row(row)) as stream:
                    stream.read()

    def test_export_traceability_and_formulas(self):
        file = self.base / '28113 - HSG.xlsx'
        file.write_bytes(hsg_bytes())
        injected = self.base / '=1+1.pdf'
        injected.write_bytes(b'test')
        rows = analyze_sources([file, injected])
        findings, issues, setup = extract_hsg(None, rows)
        output = self.base / 'export.xlsx'
        create_design_workbook(rows, output, '=1+1', findings, issues, setup)
        book = load_workbook(output, data_only=False)
        try:
            master = book['Master Checklist']
            self.assertEqual(master['B4'].data_type, 'f')
            self.assertEqual((master['B2'].value, master['B2'].data_type), ('=1+1', 's'))
            self.assertEqual(book['General Setup']['I2'].data_type, 'f')
            self.assertEqual(book.calculation.calcMode, 'auto')
            inv = book['Document Inventory']
            self.assertEqual([c.value for c in inv[1]], HEADERS)
            self.assertEqual(inv['D3'].data_type, 's')
            self.assertEqual(inv['M2'].value, str(file.resolve()))
            self.assertEqual(inv['N2'].value, str(file.resolve()))
            self.assertEqual(book['Information Review']['G2'].value, str(file.resolve()))
            self.assertEqual(book['HSG Findings']['H2'].value, str(file.resolve()))
        finally:
            book.close()
        inventory = self.base / 'inventory.xlsx'
        export_workbook(rows, inventory, '28113', findings, issues, setup)
        book = load_workbook(inventory, data_only=False)
        try:
            self.assertIn('HSG Findings', book.sheetnames)
            self.assertEqual(book['Document Inventory']['M2'].value, str(file.resolve()))
        finally:
            book.close()

    def test_project_name_and_safe_export(self):
        specs = [source('file', self.base / '28113 - HSG.xlsx'), source('zip', self.base / '28113.zip')]
        self.assertEqual(suggest_project_name(specs), '28113')
        self.assertEqual(suggest_project_name(specs + [source('file', self.base / '28114 - C.pdf')]), '')
        self.assertEqual(suggest_project_name([source('folder', self.base / 'Project')],
                                             [{'Filename': '28113 - HSG.xlsx'}]), '28113')
        self.assertEqual(safe_filename_component('28113 / Test:*?'), '28113 _ Test___')
        self.assertEqual(safe_filename_component('CON'), '_CON')

    def test_cancellation(self):
        file = self.base / 'F1.pdf'
        file.write_bytes(b'test')
        def cancelled():
            raise AnalysisCancelled()
        with self.assertRaises(AnalysisCancelled):
            analyze_sources([file], check_cancelled=cancelled)
        with self.assertRaises(AnalysisCancelled):
            extract_hsg(None, [], check_cancelled=cancelled)

    def _run_pipe_worker(self, specs, cancel=False):
        context = mp.get_context('spawn')
        reader, writer = context.Pipe(duplex=False)
        cancel_event = context.Event()
        if cancel:
            cancel_event.set()
        process = context.Process(target=run_analysis, args=(specs, writer, cancel_event))
        messages = []
        process.start()
        writer.close()
        deadline = time.monotonic() + 30
        try:
            while time.monotonic() < deadline:
                if reader.poll(0.1):
                    message = reader.recv()
                    messages.append(message)
                    if message['type'] in ('complete', 'cancelled', 'error'):
                        break
                if not process.is_alive() and not reader.poll():
                    break
            self.assertTrue(messages, 'No worker messages received')
            process.join(timeout=5)
            self.assertFalse(process.is_alive(), 'Worker did not exit')
            self.assertEqual(process.exitcode, 0)
            return messages
        finally:
            reader.close()
            if process.is_alive():
                process.terminate()
                process.join(timeout=3)
            if process.is_alive():
                process.kill()
                process.join(timeout=3)
            process.close()

    def test_spawn_worker_mixed_success_cancel_error(self):
        file = self.base / '28113 - HSG.xlsx'
        file.write_bytes(hsg_bytes())
        archive = self.base / '28113.zip'
        with zipfile.ZipFile(archive, 'w') as z:
            z.writestr('Project/F1.pdf', b'floor')
        specs = [source('file', file), source('zip', archive)]
        messages = self._run_pipe_worker(specs)
        self.assertEqual(messages[-1]['type'], 'complete', messages[-1])
        self.assertEqual(len(messages[-1]['rows']), 2)
        progress = [m['percent'] for m in messages if m['type'] == 'progress']
        self.assertEqual(progress, sorted(progress))
        self.assertEqual(progress[-1], 95)
        self.assertEqual(self._run_pipe_worker(specs, cancel=True)[-1]['type'], 'cancelled')
        self.assertEqual(self._run_pipe_worker([source('file', self.base / 'missing.pdf')])[-1]['type'], 'error')


if __name__ == '__main__':
    mp.freeze_support()
    unittest.main()
