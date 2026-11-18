"""Offline checks: run with python -m unittest discover -s demos-python-export."""
import tempfile
import threading
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
from zipfile import ZipFile
import xml.etree.ElementTree as ET

import export_demos as app

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


class ExportTests(unittest.TestCase):
    def test_concurrent_downloads_have_separate_sessions_and_stable_order(self):
        barrier = threading.Barrier(3)
        sessions = []

        class Session:
            def __init__(self):
                self.headers = {}
                self.cookies = {}
                sessions.append(self)

            def __enter__(self):
                return self

            def __exit__(self, *args):
                pass

        def fake_export(session, category_id, output, timeout, alternative):
            barrier.wait(timeout=5)  # Sequential downloads would time out here.
            output.write_text('Code;Name\n001;Product\n', encoding='utf-8')

        with tempfile.TemporaryDirectory() as folder:
            with patch.object(app, 'requests', SimpleNamespace(Session=Session)), \
                 patch.object(app, 'login'), patch.object(app, 'export', fake_export):
                files = app.download_categories('user', 'secret', Path(folder), 10, False)
            rows = app.combine_categories(files)
            self.assertEqual([r[0] for r in rows], ['Category', 'Category 2', 'Category 3', 'Category 4'])
            self.assertEqual(len(sessions), 4)
            self.assertEqual(rows[1][1], '001')

    def test_custom_labels_and_header_mismatch(self):
        with tempfile.TemporaryDirectory() as folder:
            a, b = Path(folder) / 'a.csv', Path(folder) / 'b.csv'
            a.write_bytes('Code;Name\n001;žluťoučký\n'.encode('cp1250'))
            with patch.object(app, 'CATEGORY_COLUMN', 'Source'):
                rows = app.combine_categories([('Boards', a)])
                self.assertEqual(rows[0], ['Source', 'Code', 'Name'])
                self.assertEqual(rows[1], ['Boards', '001', 'žluťoučký'])
            b.write_text('Different;Header\n1;2\n')
            with self.assertRaisesRegex(RuntimeError, 'headers differ'):
                app.combine_categories([('A', a), ('B', b)])

    def test_fill_preserves_headers_names_macros_validation_and_other_parts(self):
        with tempfile.TemporaryDirectory() as folder:
            source, output = Path(folder) / 'source.xlsm', Path(folder) / 'output.xlsm'
            header = '<row r="1"><c r="A1" t="inlineStr" s="1"><is><t>Category</t></is></c><c r="B1" t="inlineStr"><is><t>Code</t></is></c></row>'
            parts = {
                'xl/workbook.xml': f'<workbook xmlns="{NS}" xmlns:r="{REL}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="Codes">Data!$B$2:$B$10000</definedName></definedNames></workbook>'.encode(),
                'xl/_rels/workbook.xml.rels': b'<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
                'xl/worksheets/sheet1.xml': f'<worksheet xmlns="{NS}"><dimension ref="A1:B1"/><sheetData>{header}</sheetData><dataValidations count="1"><dataValidation type="list" sqref="Z1"><formula1>Codes</formula1></dataValidation></dataValidations></worksheet>'.encode(),
                'xl/worksheets/sheet2.xml': b'unchanged worksheet including validation',
                'xl/vbaProject.bin': b'macro contents',
                'xl/styles.xml': b'original styles',
            }
            with ZipFile(source, 'w') as book:
                for name, content in parts.items():
                    book.writestr(name, content)
            original_bytes = source.read_bytes()
            app.validate_workbook(source)
            app.fill_data_sheet(source, output, [['Category', 'Code'], ['Category 2', '001'], ['Category 3', 'A&B']])
            with ZipFile(output) as book:
                for name, content in parts.items():
                    if name != 'xl/worksheets/sheet1.xml':
                        self.assertEqual(book.read(name), content)
                xml = book.read('xl/worksheets/sheet1.xml').decode()
                self.assertIn(header, xml)
                self.assertIn('sqref="Z1"', xml)
                self.assertIn('A&amp;B', xml)
                root = ET.fromstring(xml)
                self.assertEqual(root.find(f'{{{NS}}}dimension').get('ref'), 'A1:B3')
            with self.assertRaisesRegex(RuntimeError, 'already contains values'):
                app.validate_workbook(output)
            self.assertEqual(source.read_bytes(), original_bytes)

    def test_csv_only_mode_does_not_touch_excel(self):
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / 'combined.csv'
            with patch.object(app, 'parse_arguments', return_value=SimpleNamespace(excel=None, timeout=10, alternative_units=False)), \
                 patch.object(app, 'requests', object()), patch.object(app, 'BeautifulSoup', object()), \
                 patch.dict(app.os.environ, DEMOS_USERNAME='user', DEMOS_PASSWORD='secret'), \
                 patch.object(app, 'CSV_FILENAME', str(output)), \
                 patch.object(app, 'download_categories', return_value=[]), \
                 patch.object(app, 'combine_categories', return_value=[['Category', 'Code'], ['Category 2', '001']]), \
                 patch.object(app, 'fill_data_sheet') as fill:
                app.main()
                fill.assert_not_called()
                self.assertTrue(output.exists())


if __name__ == '__main__':
    unittest.main()
