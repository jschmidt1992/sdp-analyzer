"""Order Spec v0.7.6 regression coverage using non-confidential fixtures."""
import io
import tempfile
import unittest
import zipfile
from pathlib import Path
from datetime import datetime
from openpyxl import Workbook, load_workbook

from file_processor import analyze_sources
from document_classifier import classify
from document_source import AnalysisCancelled
from order_spec_extractor import extract_order_book, extract_order_spec
from primary_document import extract_primary_document, primary_document_type, MIXED_WARNING
from project_information import summarize_project_information
from project_naming import suggest_project_name
from workbook_checklist import select_information
from workbook_generator import create_design_workbook
from test_flexible_import import hsg_bytes
from test_professional_workbook import sheet_data, cell, NS


def fixture(version='V.2025.02', complete=True):
    book=Workbook(); e=book.active; e.title='Engineering Info'
    # Fill all expected headers to make this a faithful template fixture.
    # Critical tests below alter known labels and verify independent cell values.
    from order_spec_mappings import (SECTIONS,PROJECT_MAP,PLANT_PROJECT_MAP,ONTIME_PROJECT_MAP,
                                      DESIGN_MAP,FLOOR_TABLE,STAIR_TABLE,DOOR_TABLE,NOTES,PLANT_DESIGN_MAP)
    e['B3']='ORDER SPECIFICATIONS'; e['F4']=version
    for label,text in SECTIONS.values(): e[label]=text
    for _,_,label,text in PROJECT_MAP: e[label]=text
    for _,_,_,label,text,_ in DESIGN_MAP: e[label]=text
    for table in (FLOOR_TABLE,STAIR_TABLE,DOOR_TABLE):
        for _,_,label,text in table: e[label]=text
    # Section notes anchors (including duplicated full-section notes).
    sales=book.create_sheet('Additional Sales Support Notes'); sales.sheet_state='hidden'
    for code,field,main,copy_label,copy_value,sales_label,sales_value in NOTES:
        e[f'B{main}']='Field Operations\nand Additional Notes:' if code=='A' else 'Additional Notes:'
        title=SECTIONS[code][1]
        if code=='A': title='A - CRITICAL ENGINEERING INFO'
        if code=='I': title='I - WINDOWS'
        e[f'B{copy_label}']=title; sales[f'B{sales_label}']=title
    p=book.create_sheet('Plant Spec'); o=book.create_sheet('On Time Form')
    for _,_,label,text in PLANT_PROJECT_MAP: p[label]=text
    for _,_,_,label,text in PLANT_DESIGN_MAP: p[label]=text
    for _,_,label,text in ONTIME_PROJECT_MAP: o[label]=text
    for addr,val in {'M7':28125,'H6':'Example homeowner','C7':'Example builder','H10':'123 Example Road',
                     'H11':'Example City','H12':'WI','H13':'01234','H14':'Example County',
                     'B23':'Full','B24':"9'-0\"",'B25':'10"','I26':0,'B63':'No','G92':'N/A',
                     'D57':'11 7/8" I Joist','G57':'1st Floor','F57':'16" o.c.',
                     'C87':'2x6','K92':'7/16" OSB','D142':'4/12, 6/12','H142':'12"','L142':'18", 42"',
                     'D149':'1/2" OSB','D186':'Example windows','C163':'Front Entry','D163':'Example doors',
                     'E163':'See Quote','C164':'Garage Service','D164':'Second door manufacturer',
                     'D32':'Foundation note','B351':'Foundation note','D70':'Floor note','B357':'Floor note',
                     'D104':'Wall note','B360':'Wall note','D119':'Interior wall note','D137':'Stair note',
                     'D151':'Roof note','B369':'Roof note','D196':'Window note','D222':'230 lbs/sq',
                     'B378':'230 lbs/sq','C127':'Basement','D127':'Assembled'}.items(): e[addr]=val
    sales['B4']='Foundation note'; sales['B34']='Additional roof requirement'
    e.merge_cells('D32:N33'); e.merge_cells('H6:K6')
    if complete:
        p['F74']=datetime(2026,12,15);p['E76']='Other City, WI';p['I76']='Example crew';p['M76']='Example crane'
        p['H18']='#REF!';p['J61']='#REF!';o['E31']='??'
    return book


def get(book): return extract_order_book(book,'Example Order Spec.xlsx','example.xlsx')


def rows_for(path): return analyze_sources([{'kind':'file','path':str(path)}])


class OrderSpecTests(unittest.TestCase):
    def test_existing_classifier_supports_both_excel_formats(self):
        for name in ('28125 - Order Spec.xlsm','Order Specification.xlsx','ORDER-SPECS.XLSX'):
            self.assertEqual(classify(name,'Contract & Job Info')[0],'Order Specifications')

    def test_confirmed_cells_and_structural_zero(self):
        book=fixture(); findings,issues,setup=get(book); book.close()
        for field,value,cell in [('Foundation type','Full','B23'),('Foundation thickness','10"','B25'),
                ('Floor system','11 7/8" I Joist','D57'),('Exterior service door drop','0','I26'),
                ('Tile flooring','No','B63'),('Exterior door raise','N/A','G92'),('House exterior framing','2x6','C87'),
                ('Wall sheathing','7/16" OSB','K92'),('Rake overhangs','12"','H142'),('Eave overhangs','18", 42"','L142'),
                ('Window manufacturer','Example windows','D186'),('Stair assembly (row 127)','Assembled','D127')]:
            self.assertTrue(any(r[1]==field and r[2]==value and r[5]==cell and r[3]=='Engineering Info' for r in setup),field)
        self.assertTrue(any('jobsite city' in x for x in issues))
        self.assertFalse(any('Mapping not confirmed' in r[6] for r in setup))
        self.assertTrue(any(r[1]=='Exterior door manufacturer (row 164)' and r[2]=='Second door manufacturer' for r in setup))

    def test_template_guard_rejects_unknown_version(self):
        for version in ('V.2024.01',''):
            book=fixture(version);f,w,s=get(book);book.close()
            self.assertEqual(s,[]);self.assertEqual(f,[]);self.assertTrue(any('unsupported' in x for x in w))

    def test_mapping_and_section_guards(self):
        book=fixture();e=book['Engineering Info'];e['C25']='Unrelated label';e['B140']='Unexpected section'
        _,issues,setup=get(book);book.close()
        for field in ('Foundation thickness','Rake overhangs'):
            r=next(r for r in setup if r[1]==field);self.assertEqual(r[2],'');self.assertIn('Mapping not confirmed',r[6])
        self.assertTrue(any('C25' in x for x in issues))

    def test_metadata_and_incomplete_project(self):
        book=fixture(complete=False);book['Engineering Info']['H12']=None;book['On Time Form']['E31']='??'
        _,issues,setup=get(book);book.close();info=summarize_project_information(setup)
        for key in ('Requested set date','Set crew','Crane company','Homeowner phone','State'):
            self.assertEqual(info[key]['value'],'');self.assertIn('Pending',info[key]['status'])
        self.assertEqual(info['City']['value'],'Example City');self.assertEqual(info['ZIP code']['value'],'01234')
        self.assertIn('H13',info['ZIP code']['source']);self.assertEqual(info['Homeowner name']['value'],'Example homeowner')
        self.assertEqual(info['HSG project number']['value'],'28125')
        self.assertEqual(suggest_project_name([{'kind':'file','path':'Order Spec.xlsx'}],setup=setup),'28125')
        self.assertNotIn('missing HSG',' '.join(issues))

    def test_duplicate_notes_and_routing(self):
        book=fixture();_,_,setup=get(book);book.close()
        note=[r for r in setup if r[1]=='Foundation notes'];self.assertEqual(len(note),1)
        self.assertIn('D32',note[0][5]);self.assertIn('B351',note[0][5]);self.assertIn('Additional Sales Support Notes!B4',note[0][5])
        for level,expected in [('General Setup','Foundation note'),('F1','Stair note'),('S1','Interior wall note'),('R1','Additional roof requirement')]:
            self.assertIn(expected,[r[2] for r in select_information(level,setup)[1]])
        roof=[r[2] for r in select_information('R1',setup)[1]]
        self.assertEqual(roof.count('Roof note'),1);self.assertIn('230 lbs/sq',roof)
        self.assertTrue(any(r[1]=='Roof sheathing' for r in select_information('R1',setup)[0]))

    def test_formula_errors_are_not_imported(self):
        book=fixture();book['Engineering Info']['B25']='#VALUE!'; f,w,s=get(book);book.close()
        for field in ('Foundation thickness','Plant floor blocking'):
            row=next(r for r in s if r[1]==field);self.assertEqual(row[2],'');self.assertIn('Source formula error',row[6])
        self.assertTrue(any('Plant Spec!J61' in x for x in w));self.assertTrue(any(r[4]=='J61' for r in f))

    def test_mutually_exclusive_selection(self):
        h={'Category':'HSG','Extension':'.xlsm','Filename':'HSG.xlsm'}
        o={'Category':'Order Specifications','Extension':'.xlsx','Filename':'Order Spec.xlsx'}
        self.assertEqual(primary_document_type([h,o]),'Conflict')
        f,w,s=extract_primary_document(None,[h,o]);self.assertEqual((f,s),([],[]));self.assertIn(MIXED_WARNING,w)
        self.assertEqual(primary_document_type([h,dict(o,Folder='Archive')]),'HSG')
        self.assertEqual(primary_document_type([dict(h,Folder='Archive'),o]),'Order Specification')
        self.assertEqual(primary_document_type([dict(h,Extension='.pdf'),o]),'Order Specification')
        self.assertEqual(primary_document_type([]),'None');self.assertTrue(extract_primary_document(None,[])[1])

    def test_file_zip_and_xlsm_order_only(self):
        with tempfile.TemporaryDirectory() as tmp:
            book=fixture(); p=Path(tmp)/'28125 - Order Spec.xlsm';book.save(p);book.close()
            before=p.read_bytes();rows=rows_for(p);f,w,s=extract_primary_document(None,rows)
            self.assertTrue(s);self.assertNotIn('No active HSG',' '.join(w));self.assertEqual(p.read_bytes(),before)
            z=Path(tmp)/'project.zip'
            with zipfile.ZipFile(z,'w') as arc:arc.writestr('project/Contract & Job Info/28125 - Order Spec.xlsx',before)
            rows=analyze_sources(z);f,w,s=extract_primary_document(z,rows)
            self.assertTrue(any(r[1]=='Floor system' and r[2] for r in s));self.assertIn('Order Spec.xlsx',next(r[8] for r in s if r[1]=='Floor system'))

    def test_archive_exclusion_and_hsg_path(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp); archive=root/'Archive';archive.mkdir();p=archive/'28125 - Order Spec.xlsx'
            book=fixture();book.save(p);book.close();h=root/'HSG.xlsx';h.write_bytes(hsg_bytes())
            rows=analyze_sources([p,h]);self.assertEqual(primary_document_type(rows),'HSG')
            f,w,s=extract_primary_document(None,rows);self.assertTrue(any(r[1]=='Foundation type' for r in s))
            rows=rows_for(p);self.assertEqual(primary_document_type(rows),'None');self.assertEqual(extract_primary_document(None,rows)[2],[])

    def test_cancellation(self):
        book=fixture()
        def cancel():raise AnalysisCancelled()
        try:
            with self.assertRaises(AnalysisCancelled):extract_order_book(book,'test','test',cancel)
        finally:book.close()

    def test_order_only_export_and_checkbox_metadata(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);p=root/'28125 - Order Spec.xlsx';b=fixture();b.save(p);b.close()
            rows=rows_for(p);f,w,s=extract_primary_document(None,rows);out=root/'out.xlsx'
            create_design_workbook(rows,out,'28125',f,w,s)
            wb=load_workbook(out,read_only=True,data_only=True)
            try:
                self.assertIn('Order Spec Findings',wb.sheetnames);self.assertNotIn('HSG Findings',wb.sheetnames)
                self.assertIn('Example homeowner',wb['Master Checklist']['A1'].value)
                values={r[0]:r[1] for r in wb['Project Summary'].values if r[0] and len(r)>1}
                self.assertEqual(values['Primary document type'],'Order Specification');self.assertEqual(values['Source project number'],'28125')
                self.assertEqual(values['ZIP code'],'01234')
                self.assertEqual(wb['F1']['B4'].value,'Assigned');self.assertEqual(wb['R1']['E4'].value,'Individual Tasks')
            finally:wb.close()
            with zipfile.ZipFile(out) as z:
                self.assertIn(b'type="Checkbox"',z.read('xl/featurePropertyBag/featurePropertyBag.xml'))
                self.assertTrue(any(h.get('location')=="'Order Spec Findings'!A1" for h in sheet_data(z,'Master Checklist').findall('s:hyperlinks/s:hyperlink',NS)))
                self.assertIsNone(z.testzip())


if __name__=='__main__':unittest.main()
