"""Offline checks for update_workbook.py and make_template.py on a small synthetic workbook."""
import csv
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile
import xml.etree.ElementTree as ET

from unittest.mock import patch

import make_template
import update_workbook as app

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
HEADERS = ['Kod_skupiny_stromu_sortimentu', 'Nazev_skupiny_stromu_sortimentu', 'Cislo_zbozi2',
           'Nazev_sortimentu', 'cz', 'Rozbalitelnost', 'Baleni', 'Cena_mj', 'Mj', 'Sleva',
           'Sleva_proc', 'Cena_mj_po_sleve']


def inline(reference, text, style=''):
    return f'<c r="{reference}"{style} t="inlineStr"><is><t>{text}</t></is></c>'


def shared(reference, index, style=''):
    return f'<c r="{reference}"{style} t="s"><v>{index}</v></c>'


# Shared strings: 0 "Old product" (only in produkty), 1 "Vše", 2 "Kept elsewhere".
SHARED = ['Old product', 'Vše', 'Kept elsewhere']


def make_filled_workbook(path):
    """A workbook laid out like Example Search Enabled.xlsm, with one old product."""
    header = inline('A1', 'Kategorie') + ''.join(
        inline(f'{app.excel_column(i)}1', h) for i, h in enumerate(HEADERS, 2))
    header += '<c r="P1"><f>COUNTA(D2:D100001)</f><v>1</v></c>'
    old_row = (shared('A2', 1, ' s="5"') + '<c r="D2"><v>1</v></c>'
               + shared('E2', 0) + inline('O2', 'Status'))
    catalog = (f'<worksheet xmlns="{NS}"><dimension ref="A1:P2"/><sheetData>'
               f'<row r="1">{header}</row><row r="2">{old_row}</row>'
               '<row r="3"><c r="P3"><v>7</v></c></row></sheetData></worksheet>')
    settings = (f'<worksheet xmlns="{NS}"><sheetData><row r="1">{inline("A1", "Kategorie")}</row>'
                f'<row r="2">{shared("A2", 1)}</row><row r="3"><c r="A3" s="5"/></row>'
                f'<row r="4">{shared("B4", 2)}</row></sheetData></worksheet>')
    strings = ''.join(f'<si><t>{text}</t></si>' for text in SHARED)
    rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    with ZipFile(path, 'w') as book:
        book.writestr('xl/workbook.xml',
                      f'<workbook xmlns="{NS}" xmlns:r="{rel}"><sheets>'
                      '<sheet name="produkty" sheetId="1" r:id="rId1"/>'
                      '<sheet name="nastavení" sheetId="2" r:id="rId2"/></sheets>'
                      '<calcPr calcId="1"/></workbook>')
        book.writestr('xl/_rels/workbook.xml.rels',
                      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                      '<Relationship Id="rId1" Target="worksheets/sheet1.xml"/>'
                      '<Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>')
        book.writestr('xl/worksheets/sheet1.xml', catalog)
        book.writestr('xl/worksheets/sheet2.xml', settings)
        book.writestr('xl/sharedStrings.xml', f'<sst xmlns="{NS}" count="4" uniqueCount="3">{strings}</sst>')
        book.writestr('xl/vbaProject.bin', b'macros')


def cells(book, part):
    root = ET.fromstring(book.read(part))
    strings = app.shared_strings(book)
    values = {}
    for cell in root.iter(f'{{{NS}}}c'):
        values[cell.get('r')] = app.cell_text(cell, strings) or (cell.find(f'{{{NS}}}f') is not None and 'formula')
    return values


class UpdateWorkbookTests(unittest.TestCase):
    def setUp(self):
        self.folder = Path(tempfile.mkdtemp())
        self.filled = self.folder / 'filled.xlsm'
        make_filled_workbook(self.filled)
        self.template = self.folder / 'template.xlsm'
        make_template.empty_copy(self.filled, self.template)
        self.csv = self.folder / 'combined.csv'

    def write_csv(self, rows):
        with self.csv.open('w', encoding='utf-8-sig', newline='') as handle:
            csv.writer(handle).writerows([['Category', *HEADERS, 'Extra'], *rows])

    def row(self, category, code, name):
        return [category, '1', 'Group', code, name, ' ', '1,0', '1,00', '  5,00', 'ks', '0', '%', '5,00', 'x']

    def test_fills_copy_groups_categories_and_keeps_other_parts(self):
        self.write_csv([self.row('Category 2', '11022', 'A & B'), self.row('Category 3', '007', 'C'),
                        self.row('Category 2', '11022R', 'D')])
        output = self.folder / 'out.xlsm'
        count, repeats, categories, added = app.update_workbook(self.template, self.csv, output)

        self.assertEqual((count, repeats), (3, 0))
        self.assertEqual(categories, ['Kování a doplňkový materiál', 'Plošné materiály'])
        self.assertEqual(added, categories)
        with ZipFile(output) as book:
            catalog = cells(book, 'xl/worksheets/sheet1.xml')
            settings = cells(book, 'xl/worksheets/sheet2.xml')
            self.assertEqual(book.read('xl/vbaProject.bin'), b'macros')
            self.assertIn('fullCalcOnLoad="1"', book.read('xl/workbook.xml').decode())
            sheet = book.read('xl/worksheets/sheet1.xml').decode()
        # Same-category rows stay together, in their original order.
        self.assertEqual([catalog['E2'], catalog['E3'], catalog['E4']], ['A & B', 'D', 'C'])
        self.assertEqual(catalog['A4'], 'Plošné materiály')
        self.assertIn('<c r="D2"><v>11022</v></c>', sheet)  # Integer codes become numbers.
        self.assertEqual(catalog['D4'], '007')              # Leading zeros stay text.
        self.assertIn('<c r="A2" s="5" t="inlineStr">', sheet)
        self.assertNotIn('N2', catalog)                     # CSV columns after M are not copied.
        self.assertEqual((catalog['O2'], catalog['P3'], catalog['P1']), ('Status', '7', 'formula'))
        self.assertIn('<dimension ref="A1:P4"/>', sheet)
        self.assertEqual((settings['A3'], settings['A4']), tuple(categories))
        self.assertNotIn('Old product', catalog.values())

    def test_existing_category_is_not_added_twice(self):
        self.write_csv([self.row('Vše', '1', 'A')])
        _, _, _, added = app.update_workbook(self.template, self.csv, self.folder / 'out.xlsm')
        self.assertEqual(added, [])

    def test_mismatched_columns_create_no_output(self):
        self.write_csv([self.row('Category 2', '1', 'A')])
        with self.csv.open(encoding='utf-8-sig', newline='') as handle:
            rows = list(csv.reader(handle))
        rows[0][3] = 'Wrong'
        with self.csv.open('w', encoding='utf-8-sig', newline='') as handle:
            csv.writer(handle).writerows(rows)
        output = self.folder / 'out.xlsm'
        with self.assertRaises(RuntimeError):
            app.update_workbook(self.template, self.csv, output)
        self.assertFalse(output.exists())

    def test_never_overwrites_output(self):
        self.write_csv([self.row('Category 2', '1', 'A')])
        output = self.folder / 'out.xlsm'
        output.write_bytes(b'keep')
        with self.assertRaises(FileExistsError):
            app.update_workbook(self.template, self.csv, output)
        self.assertEqual(output.read_bytes(), b'keep')



class RepeatTests(unittest.TestCase):
    """Repeated products: same code and name once; same name with another code kept."""

    def test_repeats(self):
        rows = [['Category', *HEADERS]]
        for category, group, code, name in [('Category 2', '1', '10', 'Hinge'), ('Category 2', '2', '10', 'Hinge'),
                                            ('Category 3', '3', '10', 'Hinge'), ('Category 2', '1', '11', 'Hinge')]:
            rows.append([category, group, 'G', code, name, *[''] * 8])
        data, categories = app.catalog_rows(rows)
        self.assertEqual([(r[1], r[3]) for r in data], [('1', '10'), ('1', '11')])
        self.assertEqual(categories, ['Kování a doplňkový materiál'])


class TemplateTests(unittest.TestCase):
    def test_empty_copy_keeps_layout_and_prunes_strings(self):
        folder = Path(tempfile.mkdtemp())
        filled, empty = folder / 'filled.xlsm', folder / 'empty.xlsm'
        make_filled_workbook(filled)
        removed = make_template.empty_copy(filled, empty)
        self.assertEqual(removed, 1)  # "Old product" was only used by produkty.
        with ZipFile(empty) as book:
            catalog = cells(book, 'xl/worksheets/sheet1.xml')
            settings = cells(book, 'xl/worksheets/sheet2.xml')
            self.assertEqual(app.shared_strings(book), ['Vše', 'Kept elsewhere'])
            sheet = book.read('xl/worksheets/sheet1.xml').decode()
            self.assertEqual(book.read('xl/vbaProject.bin'), b'macros')
        self.assertEqual((settings['A2'], settings['B4']), ('Vše', 'Kept elsewhere'))
        self.assertEqual((catalog['O2'], catalog['P3'], catalog['P1']), ('Status', '7', 'formula'))
        self.assertIn('<c r="A2" s="5"/>', sheet)
        self.assertNotIn('D2', catalog)

    def test_template_gets_sample_products_which_real_data_replaces(self):
        folder = Path(tempfile.mkdtemp())
        filled, template = folder / 'filled.xlsm', folder / 'template.xlsm'
        make_filled_workbook(filled)
        removed, samples = make_template.make_template(filled, template)
        self.assertEqual((removed, samples), (1, 20))
        self.assertEqual(app.catalog_product_count(template), 20)
        with ZipFile(template) as book:
            catalog = cells(book, 'xl/worksheets/sheet1.xml')
            settings = cells(book, 'xl/worksheets/sheet2.xml')
        self.assertTrue(catalog['E2'].startswith('UKÁZKA'))
        self.assertEqual((settings['A3'], settings['A5']), ('Kování a doplňkový materiál', 'Hrany, lišty a lepidla'))

        source = folder / 'combined.csv'
        with source.open('w', encoding='utf-8-sig', newline='') as handle:
            csv.writer(handle).writerows([['Category', *HEADERS], ['Category 2', '1', 'G', '5', 'Real', *[''] * 8]])
        output = folder / 'out.xlsm'
        _, _, _, added = app.update_workbook(template, source, output)
        self.assertEqual(added, [])  # The sample data already listed the categories.
        with ZipFile(output) as book:
            catalog = cells(book, 'xl/worksheets/sheet1.xml')
        self.assertEqual(catalog['E2'], 'Real')
        self.assertNotIn('E3', catalog)  # Every sample row is gone.
        self.assertEqual(catalog['P3'], '7')

    def test_filled_workbook_is_rejected_as_template(self):
        folder = Path(tempfile.mkdtemp())
        filled, source = folder / 'filled.xlsm', folder / 'combined.csv'
        make_filled_workbook(filled)
        with source.open('w', encoding='utf-8-sig', newline='') as handle:
            csv.writer(handle).writerows([['Category', *HEADERS], ['Category 2', *['1'] * 12]])
        with patch.object(app, 'TEMPLATE_MAX_PRODUCTS', 0), \
             self.assertRaisesRegex(RuntimeError, 'looks like a filled workbook'):
            app.update_workbook(filled, source, folder / 'out.xlsm')


if __name__ == '__main__':
    unittest.main()
