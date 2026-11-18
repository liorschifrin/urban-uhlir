"""Checks that each vba/<template>/ folder matches the macros inside that template.

Fails when someone changed macros in Excel but forgot `python export_vba.py`,
or edited vba/ without importing the change into the workbook.
Skipped unless oletools is installed (requirements-dev.txt).
"""
import tempfile
import unittest
from pathlib import Path

import export_vba


@unittest.skipIf(export_vba.VBA_Parser is None, 'oletools is not installed')
class VbaInSyncTests(unittest.TestCase):
    def test_vba_folders_match_templates(self):
        for workbook in export_vba.templates():
            with self.subTest(template=workbook.name), tempfile.TemporaryDirectory() as folder:
                export_vba.export_modules(workbook, Path(folder))
                exported = {p.name: p.read_bytes() for p in Path(folder).iterdir()}
                committed_folder = export_vba.vba_folder(workbook)
                committed = {p.name: p.read_bytes() for p in committed_folder.glob('*')
                             if p.suffix.lower() in ('.bas', '.cls', '.frm')}
                self.assertEqual(sorted(committed), sorted(exported),
                                 f'Run python export_vba.py to create vba/{workbook.stem}/.')
                for name in exported:
                    self.assertEqual(committed[name], exported[name],
                                     f'vba/{workbook.stem}/{name} differs from the workbook. Run python '
                                     'export_vba.py, or import your vba/ edit into Excel and save.')

if __name__ == '__main__':
    unittest.main()
