"""Read-only regression tests for native Excel checkboxes and the new layout."""
import re
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
from checklist import get_tasks, get_project_levels, get_task_items
from workbook_generator import create_design_workbook, export_workbook
from workbook_formulas import level_formulas, task_state
from workbook_checklist import select_information

NS = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}

def sheet_data(z, name):
    root = ET.fromstring(z.read('xl/workbook.xml'))
    index = next(i for i, s in enumerate(root.findall('s:sheets/s:sheet', NS), 1) if s.get('name') == name)
    return ET.fromstring(z.read(f'xl/worksheets/sheet{index}.xml'))

def cell(root, address):
    return root.find(f'.//s:c[@r="{address}"]', NS)

def value(root, address):
    return cell(root,address).find('s:v',NS).text

def formula(root, address):
    return cell(root,address).find('s:f',NS).text

class ProfessionalWorkbookTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.path = Path(self.tmp.name) / 'project.xlsx'
        self.rows = [{'Level':'F1', 'Filename':'=1+1.pdf', 'Category':'Structural Level Drawing', 'Source Type':'File'}]
        self.setup = [
            ['Foundation','Foundation type','Basement','Critical Information','G19','P19','Candidate - designer verify','HSG.xlsx','C:/test/HSG.xlsx'],
            ['Special Notes','Foundation notes','Shared note','Critical Information','G30; G45','J30; J45','Consolidated duplicate - designer verify','HSG.xlsx','C:/test/HSG.xlsx'],
        ]
        create_design_workbook(self.rows,self.path,'=1+1',setup=self.setup)

    def test_native_checkbox_controls(self):
        with zipfile.ZipFile(self.path) as z:
            self.assertIsNone(z.testzip())
            property_bag = z.read('xl/featurePropertyBag/featurePropertyBag.xml')
            self.assertIn(b'type="Checkbox"', property_bag)
            style = ET.fromstring(z.read('xl/styles.xml'))
            xfs = list(style.find('s:cellXfs', NS))
            # XlsxWriter encodes the checkbox property as an XFComplement extension.
            checkbox_styles = {i for i, xf in enumerate(xfs) if b'xfComplement' in ET.tostring(xf)}
            self.assertTrue(checkbox_styles)
            for name in get_project_levels(self.rows):
                root = sheet_data(z,name)
                tasks = len(get_tasks(name))
                first = int(re.search(r'F(\d+):', formula(root,'G2')).group(1))
                validations = root.findall('s:dataValidations/s:dataValidation',NS)
                self.assertEqual({v.get('sqref') for v in validations}, {'B4','E4'})
                self.assertTrue(all(v.get('type') == 'list' for v in validations))
                for r in range(first, first+tasks):
                    for col in ('C','D'):
                        c = cell(root,f'{col}{r}')
                        self.assertEqual(c.get('t'),'b')
                        self.assertEqual(value(root,f'{col}{r}'),'0')
                        self.assertIn(int(c.get('s')),checkbox_styles)
                self.assertEqual(int(value(root,'H2')),tasks)
                self.assertEqual(int(value(root,'I2')),0)
                self.assertEqual(root.find('s:autoFilter',NS).get('ref'), f'A{first-1}:I{first+tasks-1}')

    def test_formulas_and_default_cached_counts(self):
        with zipfile.ZipFile(self.path) as z:
            master = sheet_data(z,'Master Checklist')
            total = sum(len(get_tasks(n)) for n in get_project_levels(self.rows))
            self.assertEqual(int(value(master,'D4')),total)
            self.assertEqual(int(value(master,'H4')),total)
            self.assertEqual(int(value(master,'B4')),0)
            self.assertIn('SUM(C8:C12)',formula(master,'B4'))
            level = sheet_data(z,'F1')
            first = int(re.search(r'F(\d+):',formula(level,'G2')).group(1))
            last = first+len(get_tasks('F1'))-1
            f = level_formulas(first,last)
            for address,key in [('G2','complete'),('H2','applicable'),('I2','progress'),('G4','total'),('H4','na'),('I4','conflict')]:
                self.assertEqual(formula(level,address),f[key][1:])
            self.assertEqual(formula(level,f'F{first}'),task_state(first)[1:])
            self.assertIn('"CONFLICT"',f['conflict'])
            self.assertIn('"Complete"',f['complete'])
            self.assertIn('"N/A"',f['na'])
            self.assertIn('"Not assigned"',f['applicable'])
            self.assertIn('CONFLICT',task_state(first))
            self.assertTrue(any('CONFLICT' in (c.find('s:formula',NS).text or '') for c in level.findall('s:conditionalFormatting/s:cfRule',NS) if c.find('s:formula',NS) is not None))
            calc = ET.fromstring(z.read('xl/workbook.xml')).find('s:calcPr',NS)
            self.assertIn(calc.get('calcMode'),(None,'auto'))
            self.assertEqual(calc.get('fullCalcOnLoad'),'1')

    def test_navigation_styles_and_literal_input(self):
        with zipfile.ZipFile(self.path) as z:
            master = sheet_data(z,'Master Checklist')
            self.assertIsNone(cell(master,'B2').find('s:f',NS))
            self.assertEqual(cell(master,'B2').get('t'),'s')
            targets = [h.get('location') for h in master.findall('s:hyperlinks/s:hyperlink',NS)]
            self.assertIn("'F1'!A1",targets)
            self.assertIn("'Document Inventory'!A1",targets)
            level = sheet_data(z,'F1')
            self.assertIn("'Master Checklist'!A1",[h.get('location') for h in level.findall('s:hyperlinks/s:hyperlink',NS)])
            self.assertEqual(level.find('s:sheetViews/s:sheetView',NS).get('showGridLines'),'0')
            self.assertEqual(level.find('s:pageSetup',NS).get('orientation'),'landscape')
            self.assertEqual(cell(sheet_data(z,'Document Inventory'),'D2').get('t'),'s')

    def test_note_assignment_and_source_verification(self):
        criteria,notes = select_information('General Setup',self.setup)
        self.assertEqual(len(criteria),1)
        self.assertEqual(len(notes),1)
        self.assertEqual(select_information('F1',self.setup)[1],notes)
        self.assertEqual(select_information('S1',self.setup),([],[]))
        with zipfile.ZipFile(self.path) as z:
            root = sheet_data(z,'General Setup')
            self.assertEqual(cell(root,'C8').get('t'),'b')
            strings = z.read('xl/sharedStrings.xml').decode()
            self.assertIn('C:/test/HSG.xlsx',strings)
            self.assertIn('J30; J45',strings)

    def test_legacy_inventory_export(self):
        path = self.path.with_name('legacy.xlsx')
        export_workbook(self.rows,path,'28113',setup=self.setup)
        with zipfile.ZipFile(path) as z:
            self.assertIsNone(z.testzip())
            self.assertIsNotNone(sheet_data(z,'Project Setup Information'))
            self.assertIsNotNone(sheet_data(z,'Document Inventory'))
            self.assertIsNotNone(sheet_data(z,'HSG Findings'))
            self.assertIsNotNone(sheet_data(z,'Extraction Notes'))

    def test_failed_export_does_not_overwrite_existing_file(self):
        original = self.path.read_bytes()
        # A deliberately invalid project row fails before committing the workbook.
        with self.assertRaises(Exception):
            create_design_workbook([None],self.path,'test')
        self.assertEqual(self.path.read_bytes(),original)

if __name__ == '__main__':
    unittest.main()
