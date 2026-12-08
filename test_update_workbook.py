"""Offline checks for update_workbook.py and make_template.py on a small synthetic workbook."""
import csv
import importlib.util
import re
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile
import xml.etree.ElementTree as ET

from unittest.mock import patch

import excel_addin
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
    """A workbook laid out like the kalkulace template, with one old product and old macros."""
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
                      '<definedNames><definedName name="ProductEntry">kalkulace!$C$32:$C$81</definedName>'
                      '</definedNames><calcPr calcId="1"/></workbook>')
        book.writestr('[Content_Types].xml',
                      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                      '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
                      '<Override PartName="/xl/workbook.xml" '
                      'ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/></Types>')
        book.writestr('_rels/.rels',
                      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                      'relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        book.writestr('xl/_rels/workbook.xml.rels',
                      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                      '<Relationship Id="rId1" Target="worksheets/sheet1.xml"/>'
                      '<Relationship Id="rId2" Target="worksheets/sheet2.xml"/>'
                      '<Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2006/'
                      'relationships/vbaProject" Target="vbaProject.bin"/></Relationships>')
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
        self.template = self.folder / 'template.xlsx'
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
        output = self.folder / 'out.xlsx'
        count, repeats, categories, added = app.update_workbook(self.template, self.csv, output)

        self.assertEqual((count, repeats), (3, 0))
        self.assertEqual(categories, ['Kování a doplňkový materiál', 'Plošné materiály'])
        self.assertEqual(added, categories)
        with ZipFile(output) as book:
            catalog = cells(book, 'xl/worksheets/sheet1.xml')
            settings = cells(book, 'xl/worksheets/sheet2.xml')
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
        _, _, _, added = app.update_workbook(self.template, self.csv, self.folder / 'out.xlsx')
        self.assertEqual(added, [])

    def test_mismatched_columns_create_no_output(self):
        self.write_csv([self.row('Category 2', '1', 'A')])
        with self.csv.open(encoding='utf-8-sig', newline='') as handle:
            rows = list(csv.reader(handle))
        rows[0][3] = 'Wrong'
        with self.csv.open('w', encoding='utf-8-sig', newline='') as handle:
            csv.writer(handle).writerows(rows)
        output = self.folder / 'out.xlsx'
        with self.assertRaises(RuntimeError):
            app.update_workbook(self.template, self.csv, output)
        self.assertFalse(output.exists())

    def test_a_save_that_fails_midway_leaves_no_workbook(self):
        self.write_csv([self.row('Category 2', '1', 'A')])
        output = self.folder / 'out.xlsx'

        def disk_full(source, target, *args):
            target.write(source.read(100))
            raise OSError('No space left on device')

        with patch.object(app.shutil, 'copyfileobj', disk_full), self.assertRaises(OSError):
            app.update_workbook(self.template, self.csv, output)
        self.assertEqual([p.name for p in self.folder.iterdir() if 'out' in p.name], [])   # nothing, hidden or not
        app.update_workbook(self.template, self.csv, output)                                # and it works afterwards
        self.assertTrue(output.is_file())

    def test_recalculation_flag_goes_where_the_format_wants_it(self):
        plain = '<workbook><sheets/></workbook>'
        self.assertEqual(app.recalculate_on_open(plain), '<workbook><sheets/><calcPr fullCalcOnLoad="1"/></workbook>')
        with_ext = '<workbook><sheets/><definedNames/><extLst><ext/></extLst></workbook>'
        self.assertEqual(app.recalculate_on_open(with_ext),
                         '<workbook><sheets/><definedNames/><calcPr fullCalcOnLoad="1"/><extLst><ext/></extLst></workbook>')
        existing = '<workbook><calcPr calcId="1" fullCalcOnLoad="0"/><extLst/></workbook>'
        self.assertEqual(app.recalculate_on_open(existing), '<workbook><calcPr fullCalcOnLoad="1" calcId="1"/><extLst/></workbook>')

    def test_never_overwrites_output(self):
        self.write_csv([self.row('Category 2', '1', 'A')])
        output = self.folder / 'out.xlsx'
        output.write_bytes(b'keep')
        with self.assertRaises(FileExistsError):
            app.update_workbook(self.template, self.csv, output)
        self.assertEqual(output.read_bytes(), b'keep')



class PlainWorkbookTests(unittest.TestCase):
    """Outputs are macro-free .xlsx files; workbooks (not templates) open the search panel."""

    def setUp(self):
        self.folder = Path(tempfile.mkdtemp())
        self.filled = self.folder / 'filled.xlsm'
        make_filled_workbook(self.filled)
        self.csv = self.folder / 'combined.csv'
        with self.csv.open('w', encoding='utf-8-sig', newline='') as handle:
            csv.writer(handle).writerows([['Category', *HEADERS], ['Category 2', '1', 'G', '5', 'Real', *[''] * 8]])

    def parts(self, path):
        with ZipFile(path) as book:
            return {name: book.read(name).decode('utf-8', 'replace') for name in book.namelist()}

    def test_workbook_from_a_macro_template_has_no_macros_and_opens_the_panel(self):
        output = self.folder / 'out.xlsx'
        app.update_workbook(self.filled, self.csv, output)
        parts = self.parts(output)
        self.assertNotIn('xl/vbaProject.bin', parts)
        self.assertNotIn('vbaProject', parts['[Content_Types].xml'] + parts['xl/_rels/workbook.xml.rels'])
        self.assertIn(excel_addin.XLSX_MAIN, parts['[Content_Types].xml'])
        self.assertIn('webextensiontaskpanes', parts['_rels/.rels'])
        addin_id, version = excel_addin.manifest_info(excel_addin.hosted_manifest())
        reference = parts['xl/webextensions/webextension1.xml']
        self.assertIn(f'<we:reference id="{addin_id}" version="{version}"', reference)
        self.assertIn('Office.AutoShowTaskpaneWithDocument', reference)
        for name, xml in parts.items():
            ET.fromstring(xml)

    def test_package_files_written_in_other_valid_ways_are_handled(self):
        # A prefixed namespace, single quotes, explicit end tags and an id that is already taken.
        types = ("<?xml version='1.0'?><ct:Types xmlns:ct='http://schemas.openxmlformats.org/package/2006/content-types'>"
                 "<ct:Default Extension='bin' ContentType='application/vnd.ms-office.vbaProject'></ct:Default>"
                 "<ct:Override PartName='/xl/workbook.xml' "
                 "ContentType='application/vnd.ms-excel.sheet.macroEnabled.main+xml'></ct:Override></ct:Types>")
        out = ET.fromstring(excel_addin.convert_part('[Content_Types].xml', types.encode()))
        kinds = {item.get('PartName'): item.get('ContentType') for item in out}
        self.assertEqual(kinds['/xl/workbook.xml'], excel_addin.XLSX_MAIN)
        self.assertNotIn(None, kinds)                                      # the vbaProject default is gone
        self.assertEqual(len([part for part in kinds if part.startswith('/xl/webextensions/')]), 2)

        rels = ("<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>"
                "<Relationship Id='rId1' Type='http://x/officeDocument' Target='xl/workbook.xml'></Relationship>"
                "<Relationship Id='rId2' Type='http://x/other' Target='docProps/app.xml'/></Relationships>")
        out = ET.fromstring(excel_addin.convert_part('_rels/.rels', rels.encode()))
        ids = [item.get('Id') for item in out]
        self.assertEqual(len(ids), len(set(ids)))
        self.assertEqual(ids[-1], 'rId3')
        self.assertEqual(out[-1].get('Target'), 'xl/webextensions/taskpanes.xml')

        workbook_rels = ("<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>"
                         "<Relationship Id='rId1' Target='worksheets/sheet1.xml' Type='http://x/worksheet'></Relationship>"
                         "<Relationship Target='vbaProject.bin' Id='rId9' "
                         "Type='http://schemas.microsoft.com/office/2006/relationships/vbaProject'></Relationship>"
                         "</Relationships>")
        out = ET.fromstring(excel_addin.convert_part('xl/_rels/workbook.xml.rels', workbook_rels.encode()))
        self.assertEqual([item.get('Target') for item in out], ['worksheets/sheet1.xml'])
        self.assertIsNone(excel_addin.convert_part('xl/_rels/vbaProject.bin.rels', b'<x/>'))

    def test_building_again_from_a_workbook_with_the_panel_does_not_duplicate_it(self):
        first, second = self.folder / 'first.xlsx', self.folder / 'second.xlsx'
        app.update_workbook(self.filled, self.csv, first)
        app.update_workbook(first, self.csv, second)
        parts = self.parts(second)
        self.assertEqual(parts['[Content_Types].xml'].count('/xl/webextensions/webextension1.xml'), 1)
        self.assertEqual(parts['_rels/.rels'].count('webextensiontaskpanes'), 1)

    def test_template_has_no_macros_panel_old_name_or_saved_path(self):
        template = self.folder / 'template.xlsx'
        make_template.make_template(self.filled, template)
        parts = self.parts(template)
        self.assertFalse([name for name in parts if 'vbaProject' in name or 'webextension' in name])
        self.assertNotIn('ProductEntry', parts['xl/workbook.xml'])
        self.assertNotIn('definedNames', parts['xl/workbook.xml'])

    def test_default_output_is_xlsx_and_never_an_existing_file(self):
        first = app.default_output(self.filled, self.folder)
        self.assertEqual((first.parent.name, first.suffix), ('output', '.xlsx'))
        self.assertTrue(first.name.startswith('filled 20'))
        first.parent.mkdir()
        first.write_bytes(b'x')
        second = app.default_output(self.filled, self.folder)
        self.assertNotEqual(first, second)
        second.write_bytes(b'x')
        self.assertNotIn(app.default_output(self.filled, self.folder), (first, second))


class ShippedTemplateTests(unittest.TestCase):
    """The templates in excel/ are public: sample products only, no macros, no names."""

    @classmethod
    def setUpClass(cls):
        root = Path(__file__).resolve().parent
        spec = importlib.util.spec_from_file_location('make_test_kit', root / 'addin/scripts/make_test_kit.py')
        cls.kit = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(cls.kit)
        cls.templates = sorted((root / 'excel').glob('*.xlsx'))

    def test_every_shipped_template_holds_only_the_sample_products(self):
        self.assertEqual([t.name for t in self.templates], ['Kalkulace - Kitchen.xlsx', 'Kalkulace.xlsx'])
        for template in self.templates:
            self.kit.check_sample_only(template)
            self.assertEqual(app.catalog_product_count(template), 20)
            with ZipFile(template) as book:
                names = book.namelist()
                self.assertFalse([n for n in names if 'vbaProject' in n or 'webextension' in n], template.name)
                self.assertNotIn('ProductEntry', book.read('xl/workbook.xml').decode())
                self.assertNotIn('absPath', book.read('xl/workbook.xml').decode())
                self.assertIn('<dc:creator></dc:creator>', book.read('docProps/core.xml').decode())

    def test_every_order_row_can_price_a_product(self):
        """Each order row needs the lookup helper (AI) its price formulas read, and the recap
        must add up the whole table: materials (sections A, B) and other costs (C, D)."""
        for template in self.templates:
            with ZipFile(template) as book:
                xml = book.read(app.sheet_part(book, 'kalkulace')).decode('utf-8')
            rows = {app.row_number(row): row for row in app.sheet_rows(xml)[1]}
            has = lambda column, number: re.search(rf'<c r="{column}{number}"[^>]*>\s*<f', rows[number]) is not None
            order = [number for number in rows if has('D', number)]
            self.assertEqual((order[0], order[-1], len(order)), (35, 181, 144), template.name)
            self.assertIsNone(make_template.FORMULA_RESULT.search(xml), template.name)   # no stored results
            for column in ('AI', 'E', 'H', 'L', 'N'):
                self.assertEqual([n for n in order if not has(column, n)], [], f'{template.name} column {column}')
            for cell, formula in (('E4', 'SUBTOTAL(9,L35:L163)'), ('E5', 'SUBTOTAL(9,L165:L181)'),
                                  ('N4', 'SUBTOTAL(9,AH35:AH163)'), ('N5', 'SUBTOTAL(9,AH165:AH181)')):
                self.assertIn(f'<f>{formula}</f>', rows[int(cell[1:])], f'{template.name} {cell}')

    def test_other_prices_in_the_sample_rows_are_caught(self):
        folder = Path(tempfile.mkdtemp())
        for cell, value in (('K2', '37'), ('M2', '      28,92'), ('E30', 'Tajný produkt'), ('R9', 'poznámka')):
            tampered = folder / f'{cell}.xlsx'
            with ZipFile(self.templates[-1]) as source, ZipFile(tampered, 'w') as target:
                part = app.sheet_part(source, app.CATALOG_SHEET)
                for item in source.infolist():
                    data = source.read(item.filename)
                    if item.filename == part:
                        xml = data.decode('utf-8')
                        number = int(cell[1:])
                        new = f'<c r="{cell}" t="inlineStr"><is><t>{value}</t></is></c>'
                        old = re.search(rf'<c r="{cell}"[^>]*?(?:/>|>.*?</c>)', xml, re.S)
                        if old:
                            xml = xml[:old.start()] + new + xml[old.end():]
                        else:
                            xml = xml.replace('</sheetData>', f'<row r="{number}">{new}</row></sheetData>')
                        data = xml.encode('utf-8')
                    target.writestr(item, data)
            with self.assertRaises(SystemExit, msg=cell) as refused:
                self.kit.check_sample_only(tampered)
            message = str(refused.exception).split('.xlsx: ', 1)[1]     # after the file's (random) path
            self.assertNotIn(value.strip(), message)                    # public logs: the place, not the value

    def test_hidden_leftovers_are_caught(self):
        folder = Path(tempfile.mkdtemp())

        def tampered(name, change):
            path = folder / name
            with ZipFile(self.templates[-1]) as source, ZipFile(path, 'w') as target:
                catalog = app.sheet_part(source, app.CATALOG_SHEET)
                for item in source.infolist():
                    text = source.read(item.filename)
                    if item.filename in (catalog, 'xl/sharedStrings.xml'):
                        text = change(item.filename, text.decode('utf-8')).encode('utf-8')
                    target.writestr(item, text)
            return path

        unused = tampered('unused.xlsx', lambda name, xml: xml.replace('</sst>', '<si><t>Tajná cena 123</t></si></sst>')
                          if name.endswith('sharedStrings.xml') else xml)
        formula = tampered('formula.xlsx', lambda name, xml: xml if name.endswith('sharedStrings.xml') else
                           xml.replace('</sheetData>', '<row r="40"><c r="B40"><f>"Tajná cena 123"</f></c></row></sheetData>'))
        heading = tampered('heading.xlsx', lambda name, xml: xml if name.endswith('sharedStrings.xml') else
                           re.sub(r'<c r="Q1"[^>]*?(?:/>|>.*?</c>)', '', xml).replace(
                               '</row>', '<c r="Q1" t="inlineStr"><is><t>Tajná cena 123</t></is></c></row>', 1))
        label = tampered('label.xlsx', lambda name, xml: xml.replace('Počet produktů', 'Tajná cena 123'))
        cached = folder / 'cached.xlsx'                       # saved in Excel: results stored with the formulas
        with ZipFile(self.templates[-1]) as source, ZipFile(cached, 'w') as target:
            part = app.sheet_part(source, 'kalkulace')
            for item in source.infolist():
                data = source.read(item.filename)
                if item.filename == part:
                    text = re.sub(r'(<c r="D40"[^>]*><f>.*?</f>)', lambda m: m[1] + '<v>Tajná cena 123</v>',
                                  data.decode('utf-8'), count=1, flags=re.S)
                    self.assertIn('Tajná cena 123', text)
                    data = text.encode('utf-8')
                target.writestr(item, data)
        for path in (unused, formula, heading, label, cached):
            with self.assertRaises(SystemExit, msg=path.name) as refused:
                self.kit.check_sample_only(path)
            self.assertNotIn('Tajná', str(refused.exception))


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
        filled, empty = folder / 'filled.xlsm', folder / 'empty.xlsx'
        make_filled_workbook(filled)
        removed = make_template.empty_copy(filled, empty)
        self.assertEqual(removed, 1)  # "Old product" was only used by produkty.
        with ZipFile(empty) as book:
            catalog = cells(book, 'xl/worksheets/sheet1.xml')
            settings = cells(book, 'xl/worksheets/sheet2.xml')
            self.assertEqual(app.shared_strings(book), ['Vše', 'Kept elsewhere'])
            sheet = book.read('xl/worksheets/sheet1.xml').decode()
            self.assertNotIn('xl/vbaProject.bin', book.namelist())
        self.assertEqual((settings['A2'], settings['B4']), ('Vše', 'Kept elsewhere'))
        self.assertEqual((catalog['O2'], catalog['P3'], catalog['P1']), ('Status', '7', 'formula'))
        self.assertIn('<c r="A2" s="5"/>', sheet)
        self.assertNotIn('D2', catalog)

    def test_template_gets_sample_products_which_real_data_replaces(self):
        folder = Path(tempfile.mkdtemp())
        filled, template = folder / 'filled.xlsm', folder / 'template.xlsx'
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
        output = folder / 'out.xlsx'
        _, _, _, added = app.update_workbook(template, source, output)
        self.assertEqual(added, [])  # The sample data already listed the categories.
        with ZipFile(output) as book:
            catalog = cells(book, 'xl/worksheets/sheet1.xml')
        self.assertEqual(catalog['E2'], 'Real')
        self.assertNotIn('E3', catalog)  # Every sample row is gone.
        self.assertEqual(catalog['P3'], '7')

    def test_template_does_not_keep_results_excel_stored_for_formulas(self):
        xml = ('<row r="4"><c r="A4" t="str"><f>B4&amp;"x"</f><v>Tajná cena</v></c><c r="B4"><v>7</v></c>'
               '<c r="C4"><f t="shared" si="1"/><v>12.5</v></c><c r="D4" t="str"><f>A4</f><v/></c>'
               '<c r="E4"><f t="shared" ref="E4:E9" si="2">D4*2</f><v>3</v></c></row>')
        cleared = make_template.clear_formula_results(xml)
        self.assertEqual(cleared, '<row r="4"><c r="A4" t="str"><f>B4&amp;"x"</f></c><c r="B4"><v>7</v></c>'
                                  '<c r="C4"><f t="shared" si="1"/></c><c r="D4" t="str"><f>A4</f></c>'
                                  '<c r="E4"><f t="shared" ref="E4:E9" si="2">D4*2</f></c></row>')

    def test_a_filled_workbook_works_as_a_template_and_its_old_price_list_is_left_out(self):
        folder = Path(tempfile.mkdtemp())
        filled, source, output = folder / 'filled.xlsm', folder / 'combined.csv', folder / 'out.xlsx'
        make_filled_workbook(filled)
        with source.open('w', encoding='utf-8-sig', newline='') as handle:
            csv.writer(handle).writerows([['Category', *HEADERS], ['Category 2', '1', 'G', '5', 'Real', *[''] * 8]])
        count = app.update_workbook(filled, source, output)[0]
        self.assertEqual(count, 1)
        with ZipFile(output) as book:
            catalog = cells(book, 'xl/worksheets/sheet1.xml')
            settings = cells(book, 'xl/worksheets/sheet2.xml')
            strings = app.shared_strings(book)
        self.assertEqual(catalog['E2'], 'Real')
        self.assertNotIn('Old product', catalog.values())
        self.assertEqual(strings, ['Vše', 'Kept elsewhere'])              # the old product's text is gone...
        self.assertEqual((settings['A2'], settings['B4']), ('Vše', 'Kept elsewhere'))   # ...other sheets still read theirs
        self.assertEqual((catalog['O2'], catalog['P3'], catalog['P1']), ('Status', '7', 'formula'))


if __name__ == '__main__':
    unittest.main()
