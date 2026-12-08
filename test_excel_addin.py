"""Offline checks for excel_addin.py: the hosted manifest and installing it."""
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import excel_addin


class ManifestTests(unittest.TestCase):
    def test_hosted_manifest_points_to_the_published_panel(self):
        manifest = excel_addin.hosted_manifest()
        self.assertNotIn('localhost', manifest)
        self.assertIn(f'<SourceLocation DefaultValue="{excel_addin.ADDIN_URL}/taskpane.html"/>', manifest)
        self.assertIn('<AppDomain>https://liorschifrin.github.io</AppDomain>', manifest)
        addin_id, version = excel_addin.manifest_info(manifest)
        self.assertRegex(addin_id, r'^[0-9a-f-]{36}$')
        self.assertRegex(version, r'^\d+(\.\d+){3}$')

    def test_czech_names_are_in_the_manifest(self):
        self.assertIn('<Override Locale="cs-CZ" Value="Urban Uhlíř – Hledání produktů"/>',
                      excel_addin.hosted_manifest())


@unittest.skipUnless(sys.platform == 'darwin', 'Mac install')
class MacInstallTests(unittest.TestCase):
    def setUp(self):
        self.home = Path(tempfile.mkdtemp())
        self.wef = self.home / 'Containers/com.microsoft.Excel/Data/Documents/wef'
        patcher = patch.object(excel_addin, 'MAC_FOLDER', self.wef)
        patcher.start()
        self.addCleanup(patcher.stop)

    def test_excel_must_have_been_opened_once(self):
        with self.assertRaises(excel_addin.ExcelNotFound):
            excel_addin.install(self.home)

    def test_installs_into_excels_folder_and_replaces_older_copies(self):
        self.wef.mkdir(parents=True)
        manifest = excel_addin.hosted_manifest()
        (self.wef / 'manifest.xml').write_text(manifest.replace('1.0', '0.9'), encoding='utf-8')   # same add-in
        (self.wef / 'other.xml').write_text('<OfficeApp><Id>another-add-in</Id></OfficeApp>', encoding='utf-8')
        target = excel_addin.install(self.home)
        self.assertEqual(target.read_text(encoding='utf-8'), manifest)
        self.assertEqual(sorted(p.name for p in self.wef.iterdir()), ['other.xml', excel_addin.MANIFEST_NAME])

    def test_refused_install_saves_the_manifest_for_copying_by_hand(self):
        self.wef.parent.mkdir(parents=True)
        self.wef.parent.chmod(0o500)
        self.addCleanup(self.wef.parent.chmod, 0o700)
        with self.assertRaises(excel_addin.ManualInstall) as raised:
            excel_addin.install(self.home / 'data')
        self.assertEqual(raised.exception.manifest, self.home / 'data' / excel_addin.MANIFEST_NAME)
        self.assertTrue(raised.exception.manifest.is_file())
        self.assertEqual(raised.exception.folder, self.wef)


if __name__ == '__main__':
    unittest.main()
