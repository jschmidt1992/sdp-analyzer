"""Regression coverage for HSG garage door drops and foundation details."""
import unittest
from openpyxl import Workbook
from hsg_extractor import critical_candidates
from workbook_checklist import select_information


class HSGFoundationTests(unittest.TestCase):
    def setUp(self):
        self.book = Workbook()
        self.addCleanup(self.book.close)
        self.sheet = self.book.active
        self.sheet.title = 'Critical Information'
        for cell, value in {'X19':'Slab Thickness Over Footing :', 'AG19':'6"',
                            'X20':'Basement Post Bearing:', 'AG20':'On Slab',
                            'X21':'Service Door, Finish Drop :', 'AG21':'4"',
                            'X22':'Overhead Door, Finish Drop :', 'AG22':'4"',
                            'G26':'Service Door & Overhead Door Drops are from top of garage foundation to top of garage slab'}.items():
            self.sheet[cell] = value

    def records(self):
        return critical_candidates(self.sheet, 'HSG.xlsm', 'example/HSG.xlsm')

    def test_foundation_values_and_routing(self):
        criteria, _ = select_information('General Setup', self.records())
        fields = {r[1]: r for r in criteria}
        for field, cell, value in [('Slab thickness over footing','AG19','6"'),
                                   ('Basement post bearing','AG20','On Slab'),
                                   ('Service door finish drop','AG21','4"'),
                                   ('Overhead door finish drop','AG22','4"')]:
            record = fields[field]
            self.assertEqual((record[2], record[5], record[8]), (value, cell, 'example/HSG.xlsm'))
        self.assertIn('top of garage slab', fields['Door drop measurement reference'][2])
        self.assertEqual(fields['Door drop measurement reference'][5], 'G26')

    def test_zero_and_blank_are_distinct(self):
        self.sheet['AG21'] = 0
        self.sheet['AG22'] = None
        fields = {r[1]: r for r in self.records()}
        self.assertEqual(fields['Service door finish drop'][2], '0')
        self.assertEqual(fields['Overhead door finish drop'][2], '')
        self.assertEqual(fields['Overhead door finish drop'][6], 'Missing / blank')

    def test_changed_label_does_not_import_value(self):
        self.sheet['X21'] = 'Unrelated label'
        record = next(r for r in self.records() if r[1] == 'Service door finish drop')
        self.assertEqual(record[2], '')
        self.assertEqual(record[6], 'Label mismatch - review')
