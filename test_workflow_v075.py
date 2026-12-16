"""v0.7.5: workstream delegation, permanent IDs, extraction safeguards."""
import re
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
from openpyxl import Workbook, load_workbook

from checklist import TASK_ITEMS, get_task_items, get_tasks, get_project_levels
from file_processor import analyze_sources
from hsg_extractor import extract_hsg, critical_candidates
from test_flexible_import import hsg_bytes
from test_professional_workbook import sheet_data, cell, formula, value, NS
from workbook_generator import create_design_workbook
from workbook_formulas import task_state, level_formulas


class ChecklistCoverageTests(unittest.TestCase):
    def test_core_workstreams_even_when_only_one_drawing_exists(self):
        core = ['General Setup','F1','S1','R1','Final Paperwork']
        for rows in ([], [{'Level':'R1','Filename':'R1.pdf'}], [{'Level':'F1','Filename':'F1.pdf'}], [{'Level':'S1','Filename':'S1.pdf'}]):
            self.assertEqual(get_project_levels(rows),core)
        self.assertEqual(get_project_levels([{'Level':'S2','Filename':'S2.pdf'}, {'Level':'FT','Filename':'floor trusses.pdf'}]), ['General Setup','F1','S1','S2','R1','FT','Final Paperwork'])
        self.assertEqual(get_project_levels([{'Level':'S2','Filename':'S2.pdf','Document Status':'Review: void/superseded folder'}]),core)

    def test_setup_calculations_and_stud_start(self):
        setup = get_tasks('General Setup')
        for task in ('Calculate headers','Calculate beams','Calculate joists','Enter global stud start'):
            self.assertEqual(setup.count(task),1)
        for level in ('S1','S2'):
            self.assertNotIn('Enter global stud start',get_tasks(level))
            tall = [t for t in get_tasks(level) if t.startswith('MANDATORY:') and 'tall/rake' in t]
            self.assertEqual(len(tall),1)
            self.assertIn('12 inches',tall[0]); self.assertIn('3-1/2 inch',tall[0])
        slab = [t for t in setup if 'slab floors' in t]
        self.assertEqual(len(slab),1)
        for requirement in ('MANDATORY:', 'exterior door openings', 'wall corner', 'opening widths', 'sill sealer'):
            self.assertIn(requirement,slab[0])

    def test_ids_unique_and_not_positional(self):
        ids = [key for level in TASK_ITEMS for key,_ in get_task_items(level)]
        self.assertEqual(len(ids),len(set(ids)))
        self.assertEqual(dict(get_task_items('General Setup'))['GS-19'],'Enter global stud start')
        self.assertIn('slab floors',dict(get_task_items('General Setup'))['GS-20'])
        self.assertEqual(dict(get_task_items('S1'))['S1-02'],'Reverse walls for readable labels')
        self.assertNotIn('S1-01',ids); self.assertNotIn('S2-01',ids)
        self.assertIn('S2-18',ids)
        original = get_task_items('General Setup')
        TASK_ITEMS['General Setup'].insert(0,('GS-99','New example task'))
        try:
            self.assertEqual(get_task_items('General Setup')[1:],original)
        finally:
            TASK_ITEMS['General Setup'].pop(0)


class StructuralReviewTests(unittest.TestCase):
    def test_same_sheet_candidates_keep_each_cell(self):
        wb = Workbook(); ws = wb.active; ws.title = 'Critical Information'
        ws['G37'] = 'Floor System'; ws['M37'] = 'I joist'; ws['P37'] = 'Floor truss'
        result = [r for r in critical_candidates(ws,'HSG.xlsx','test') if r[1]=='Floor system']; wb.close()
        self.assertEqual([(r[2],r[5]) for r in result],[('I joist','M37'),('Floor truss','P37')])
        self.assertTrue(all(r[6].startswith('Conflict') for r in result))

    def test_cross_document_conflicts_and_archive_exclusion(self):
        with tempfile.TemporaryDirectory() as directory:
            base = Path(directory); old = base/'Archive'/'Contract & Job Info'; old.mkdir(parents=True)
            a = base/'A HSG.xlsx'; b = base/'B HSG.xlsx'; c = old/'Old HSG.xlsx'
            a.write_bytes(hsg_bytes('Basement')); b.write_bytes(hsg_bytes('Slab')); c.write_bytes(hsg_bytes('Old'))
            rows = analyze_sources([a,b,c]); self.assertEqual(len(rows),3)
            self.assertIn('void/superseded',rows[2]['Document Status'])
            _,issues,setup = extract_hsg(None,rows)
            candidates = [r for r in setup if r[1]=='Foundation type']
            self.assertEqual({r[2] for r in candidates},{'Basement','Slab'})
            self.assertTrue(all(r[6].startswith('Conflict') for r in candidates))
            self.assertTrue(any('Skipped superseded HSG' in i for i in issues))
            self.assertTrue(any('Structural criteria conflict: Foundation type' in i for i in issues))
            self.assertNotIn('Old', [r[2] for r in setup])

    def test_zip_wrapper_named_archive(self):
        with tempfile.TemporaryDirectory() as directory:
            archive = Path(directory)/'project.zip'
            with zipfile.ZipFile(archive,'w') as z:
                z.writestr('Archive/Contract & Job Info/HSG.xlsx',hsg_bytes())
            rows = analyze_sources(archive)
            self.assertEqual(len(rows),1)
            self.assertIn('void/superseded',rows[0]['Document Status'])
            _,issues,setup = extract_hsg(archive,rows)
            self.assertFalse(setup); self.assertTrue(any('Skipped superseded HSG' in i for i in issues))

    def test_production_sheathing_disagreement(self):
        with tempfile.TemporaryDirectory() as directory:
            p = Path(directory)/'HSG.xlsx'; p.write_bytes(hsg_bytes())
            book = load_workbook(p); book['Critical Information']['P59'] = 'Different sheathing'; book.save(p); book.close()
            _,issues,setup = extract_hsg(None,analyze_sources(p))
            candidates = [r for r in setup if r[1]=='Wall sheathing']
            self.assertEqual({(r[3],r[5]) for r in candidates},{('Critical Information','P59'),('Production','J28')})
            self.assertTrue(all(r[6].startswith('Conflict') for r in candidates))
            self.assertTrue(any('Wall sheathing' in issue for issue in issues))


class WorkbookWorkflowTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(); self.addCleanup(self.tmp.cleanup)
        self.path = Path(self.tmp.name)/'v075.xlsx'
        rows = [{'Level':'S2','Filename':'S2.pdf'}]
        setup = [ ['Floor Framing','Floor system','I joist','Critical Information','G37','M37','Conflict - review all candidate values','HSG.xlsx','a.xlsx'],
                  ['Floor Framing','Floor system','Floor truss','Critical Information','G37','P37','Conflict - review all candidate values','HSG.xlsx','a.xlsx'] ]
        create_design_workbook(rows,self.path,'TEST',setup=setup)

    def test_bulk_control_cells_and_formulas(self):
        with zipfile.ZipFile(self.path) as z:
            self.assertIsNone(z.testzip())
            root = sheet_data(z,'R1')
            strings = ET.fromstring(z.read('xl/sharedStrings.xml'))
            texts = [''.join(x.itertext()) for x in strings]
            self.assertEqual(texts[int(value(root,'B4'))],'Assigned')
            self.assertEqual(texts[int(value(root,'E4'))],'Individual Tasks')
            validates = {v.get('sqref'):v.find('s:formula1',NS).text for v in root.findall('s:dataValidations/s:dataValidation',NS)}
            self.assertEqual(validates,{'B4':'"Assigned,Not assigned"','E4':'"Individual Tasks,Complete All,N/A All"'})
            first = int(re.search(r'F(\d+):',formula(root,'G2')).group(1)); last = first + len(get_tasks('R1')) - 1
            state = formula(root,f'F{first}')
            # The ordering is deliberate: delegation > override > original checkbox pair.
            self.assertEqual(state, f'IF($B$4="Not assigned","Not assigned",IF($E$4="Complete All","Complete",IF($E$4="N/A All","N/A",IF(AND(C{first}=TRUE,D{first}=TRUE),"CONFLICT",IF(D{first}=TRUE,"N/A",IF(C{first}=TRUE,"Complete","Outstanding"))))))')
            self.assertEqual(formula(root,'G2'),f'COUNTIF(F{first}:F{last},"Complete")')
            self.assertEqual(formula(root,'H2'),f'COUNTA(A{first}:A{last})-COUNTIF(F{first}:F{last},"N/A")-COUNTIF(F{first}:F{last},"Not assigned")')
            self.assertEqual(formula(root,'I2'),'IF(H2=0,"N/A",G2/H2)')
            self.assertEqual(cell(root,f'C{first}').get('t'),'b'); self.assertEqual(value(root,f'C{first}'),'0')
            self.assertEqual(cell(root,f'D{first}').get('t'),'b'); self.assertEqual(value(root,f'D{first}'),'0')
            master = sheet_data(z,'Master Checklist')
            self.assertIn('SUM(C8:C13)',formula(master,'B4'))
            self.assertEqual(formula(master,'I5'),'SUM(E8:E13)-SUM(C8:C13)-SUM(F8:F13)')
            self.assertEqual(formula(master,'I12'),"'R1'!B4")
            self.assertEqual(formula(master,'J12'),"'R1'!E4")
            self.assertIn('N/A',formula(master,'D12'))
            self.assertNotIn('xl/vbaProject.bin',z.namelist())

    def test_rich_text_mandatory_once_in_each_sheet(self):
        with zipfile.ZipFile(self.path) as z:
            strings = ET.fromstring(z.read('xl/sharedStrings.xml'))
            for level, expected_id in [('General Setup','GS-20'),('S1','S1-18'),('S2','S2-18')]:
                root = sheet_data(z,level)
                first = int(re.search(r'F(\d+):',formula(root,'G2')).group(1))
                mandatory_rows = []
                for r in range(first,first+len(get_tasks(level))):
                    si = strings[int(value(root,f'B{r}'))]; runs = si.findall('s:r',NS)
                    if not runs:
                        continue
                    if runs[0].find('s:t',NS).text == 'MANDATORY:':
                        mandatory_rows.append(r)
                        self.assertIsNotNone(runs[0].find('s:rPr/s:b',NS))
                        self.assertIsNone(runs[1].find('s:rPr/s:b',NS))
                        self.assertEqual(strings[int(value(root,f'A{r}'))].find('s:t',NS).text,expected_id)
                self.assertEqual(len(mandatory_rows),1)

    def test_conflicts_remain_visible_in_workstream(self):
        with zipfile.ZipFile(self.path) as z:
            root = sheet_data(z,'F1')
            formulas = [c.find('s:formula',NS).text for c in root.findall('s:conditionalFormatting/s:cfRule',NS) if c.find('s:formula',NS) is not None]
            self.assertTrue(any('LEFT($E' in f and 'Conflict' in f for f in formulas))
            info = z.read('xl/sharedStrings.xml').decode()
            self.assertIn('I joist',info); self.assertIn('Floor truss',info)


if __name__ == '__main__':
    unittest.main()
