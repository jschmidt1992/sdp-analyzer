"""Project-information regression tests, including incomplete HSG fixtures."""
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook, load_workbook
from project_information import extract_project_information, summarize_project_information
from project_naming import suggest_project_name


def fixture(name='Example Owner', number=28113, complete=False):
    book = Workbook()
    critical = book.active; critical.title = 'Critical Information'
    home = book.create_sheet('Homebuyer Selection')
    prod = book.create_sheet('Production')
    ontime = book.create_sheet('On Time')
    for cell, value in {'G9':'Project Location:', 'U9':name, 'X6':'Project Order #:', 'AF6':number,
                        'M10':'Project Address:', 'M11':'City / State / Zip:', 'M12':'County:',
                        'X4':'Builder Name #:', 'X5':'Sales Support:', 'M14':'Name:',
                        'M15':'Prefered Phone #:', 'M16':'Email Address:', 'X2':'Date:',
                        'G126':'Builder shall be ready and shall accept delivery (Jobsite Ready Date)'}.items():
        critical[cell] = value
    for cell,value in {'G17':'Homeowner Name:', 'O17':name, 'G19':'Plan Type:', 'S19':'Desc:'}.items(): home[cell] = value
    for cell,value in {'AD3':'Builder:', 'Y56':'Set City / State:', 'Y57':'Crew:', 'Y58':'Crane:', 'Z57':0, 'Z58':'TBD'}.items(): prod[cell] = value
    ontime['D16'] = 'Homeowner Name:'; ontime['S16'] = 0
    ontime['Y5'] = 'Job Name:'; ontime['AF5'] = 0
    if complete:
        for cell,value in {'U10':'123 Example Rd.', 'U11':'Medford  WI 54451','U12':'Taylor','AF4':'Builder A','AI126':datetime(2027,1,4)}.items(): critical[cell] = value
        home['K19'] = 'Custom'; home['T19'] = 'Ranch'
        prod['AE3'] = 'Builder A'; prod['Z56'] = 'Medford, WI'; prod['Z57'] = 'Crew A'; prod['Z58'] = 'Crane A'
    return book


def extract(book, source='example.xlsx'):
    return extract_project_information(book,'HSG.xlsx',source)


class ProjectInformationTests(unittest.TestCase):
    def test_completed_project(self):
        with tempfile.TemporaryDirectory() as folder:
            file = Path(folder)/'HSG.xlsx'
            book = fixture(complete=True); book.save(file); book.close()
            book = load_workbook(file,read_only=True,data_only=True)
            try: info = summarize_project_information(extract(book))
            finally: book.close()
        self.assertEqual(info['Homeowner name']['value'],'Example Owner')
        self.assertIn('Corroborated',info['Homeowner name']['status'])
        self.assertEqual(info['HSG project number']['value'],'28113')
        self.assertEqual(info['City / State / ZIP']['value'],'Medford  WI 54451')
        self.assertEqual([info[k]['value'] for k in ('City','State','ZIP code')],['Medford','WI','54451'])
        self.assertEqual(info['Jobsite ready date']['value'],'2027-01-04')
        self.assertIn('AI126',info['Jobsite ready date']['source'])

    def test_incomplete_project(self):
        book = fixture(); info = summarize_project_information(extract(book)); book.close()
        for field in ('Set crew','Crane company','Jobsite ready date','Project address','County','Plan description'):
            self.assertEqual(info[field]['value'],'')
            self.assertTrue(info[field]['status'].startswith('Pending'),field)
        self.assertEqual(info['Homeowner name']['value'],'Example Owner')

    def test_fallback_when_primary_blank(self):
        book = fixture(); book['Critical Information']['U9'] = None
        info = summarize_project_information(extract(book)); book.close()
        self.assertEqual(info['Homeowner name']['value'],'Example Owner')
        self.assertIn('Homebuyer Selection!O17',info['Homeowner name']['source'])

    def test_conflict_within_hsg(self):
        book = fixture(); book['Homebuyer Selection']['O17'] = 'Different Owner'
        info = summarize_project_information(extract(book)); book.close()
        self.assertEqual(info['Homeowner name']['value'],'')
        self.assertIn('Conflict',info['Homeowner name']['status'])
        self.assertIn('Different Owner',info['Homeowner name']['source'])

    def test_conflict_across_hsg_files(self):
        a,b = fixture(number=28113),fixture(number=28114)
        records = extract(a,'a.xlsx')+extract(b,'b.xlsx'); a.close(); b.close()
        info = summarize_project_information(records)
        self.assertEqual(info['HSG project number']['value'],'')
        self.assertIn('Conflict',info['HSG project number']['status'])
        self.assertEqual(suggest_project_name([{'kind':'file','path':'28113 - HSG.xlsx'}],setup=records),'')

    def test_mapping_change_and_formula_error(self):
        book = fixture(); book['Critical Information']['M10']='Different field'; book['Critical Information']['U10']='Wrong value'
        book['Critical Information']['U12']='#REF!'
        info = summarize_project_information(extract(book)); book.close()
        self.assertEqual(info['Project address']['value'],'')
        self.assertIn('Mapping not confirmed',info['Project address']['status'])
        self.assertIn('Source formula error',info['County']['status'])

    def test_project_number_suggestions(self):
        book = fixture(); records=extract(book); book.close()
        self.assertEqual(suggest_project_name([{'kind':'file','path':'HSG.xlsx'}],setup=records),'28113')
        self.assertEqual(suggest_project_name([{'kind':'file','path':'28114 HSG.xlsx'}],setup=records),'')

    def test_missing_source_and_unparsed_address(self):
        self.assertIn('Not available',summarize_project_information([])['Homeowner name']['status'])
        book=fixture(); book['Critical Information']['U11']='Location not finalized'
        info=summarize_project_information(extract(book)); book.close()
        self.assertEqual(info['City / State / ZIP']['value'],'Location not finalized')
        self.assertEqual(info['ZIP code']['value'],'')

    def test_cancellation(self):
        book = fixture()
        def cancel(): raise RuntimeError('cancelled')
        try:
            with self.assertRaisesRegex(RuntimeError,'cancelled'):
                extract_project_information(book,'HSG.xlsx','test',cancel)
        finally: book.close()

    def test_export_summary_and_headers(self):
        from workbook_generator import create_design_workbook
        book = fixture(); records=extract(book); book.close()
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/'output.xlsx'
            create_design_workbook([],path,'28113',setup=records)
            book=load_workbook(path,data_only=False)
            try:
                summary=book['Project Summary']
                fields={r[0].value:r for r in summary.iter_rows() if r[0].value}
                self.assertEqual(fields['Homeowner name'][1].value,'Example Owner')
                self.assertFalse(fields['Homeowner name'][2].value)
                self.assertIsNone(fields['Set crew'][1].value)
                self.assertIn('Pending',fields['Set crew'][3].value)
                self.assertIn("'Project Summary'!B7",book['Master Checklist']['A1'].value)
                self.assertIn("'Project Summary'!B7",book['General Setup']['A2'].value)
                self.assertEqual(book['Master Checklist']['B4'].data_type,'f')
            finally: book.close()
            book=load_workbook(path,data_only=True)
            try:
                self.assertIn('Example Owner',book['Master Checklist']['A1'].value)
                self.assertIn('Example Owner',book['General Setup']['A2'].value)
            finally: book.close()

if __name__ == '__main__':
    unittest.main()
