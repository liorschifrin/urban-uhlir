"""Checks that vba/ matches the macros inside the template workbook.

Fails when someone changed macros in Excel but forgot `python export_vba.py`,
or edited vba/ without importing the change into the workbook.
Skipped unless oletools is installed (requirements-dev.txt).
"""
import tempfile
import unittest
from pathlib import Path

import export_vba

HERE = Path(__file__).resolve().parent


@unittest.skipIf(export_vba.VBA_Parser is None, 'oletools is not installed')
class VbaInSyncTests(unittest.TestCase):
    def test_vba_folder_matches_workbook(self):
        with tempfile.TemporaryDirectory() as folder:
            export_vba.export_modules(export_vba.WORKBOOK, Path(folder))
            exported = {p.name: p.read_bytes() for p in Path(folder).iterdir()}
        committed = {p.name: p.read_bytes() for p in export_vba.VBA_FOLDER.iterdir()
                     if p.suffix.lower() in ('.bas', '.cls', '.frm')}
        self.assertEqual(sorted(committed), sorted(exported))
        for name in exported:
            self.assertEqual(committed[name], exported[name],
                             f'vba/{name} differs from the workbook. Run python export_vba.py, '
                             'or import your vba/ edit into Excel and save.')


if __name__ == '__main__':
    unittest.main()
