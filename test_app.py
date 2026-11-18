"""Offline checks for the desktop app's data helpers (no window is opened)."""
import json
import tempfile
import threading
import unittest
from pathlib import Path
from unittest.mock import patch

try:
    import app
except ImportError as error:  # Python without Tk, e.g. Homebrew without python-tk.
    app = None
    REASON = str(error)

import download_categories


def make_run(root, stamp, rows=10, failures=(), interrupted=False, reparsed=False):
    folder = root / f'Demos_recursive_{stamp}'
    folder.mkdir()
    (folder / 'combined.csv').write_text('Category\n', encoding='utf-8')
    report = {'successful_downloads': [{}, {}], 'unresolved_failures': list(failures),
              'interrupted': interrupted, 'combined_rows': rows}
    (folder / 'report.json').write_text(json.dumps(report), encoding='utf-8')
    if reparsed:
        (folder / 'combined_reparsed.csv').write_text('Category\n', encoding='utf-8')
        (folder / 'reparse_report.json').write_text(json.dumps({'combined_rows': rows * 2}), encoding='utf-8')
    return folder


@unittest.skipIf(app is None, 'tkinter is not available')
class AppHelperTests(unittest.TestCase):
    def setUp(self):
        self.root = Path(tempfile.mkdtemp())

    def test_runs_are_newest_first_with_problems(self):
        make_run(self.root, '20261001T100000000000Z')
        make_run(self.root, '20261020T100000000000Z', failures=[{}], interrupted=True)
        (self.root / 'Demos_recursive_broken').mkdir()  # No report: ignored.
        runs = app.find_runs(self.root)
        self.assertEqual([r.when.day for r in runs], [20, 1])
        self.assertEqual(runs[0].problems, ['the download was stopped before finishing',
                                            '1 category could not be downloaded'])
        self.assertEqual(runs[1].problems, [])
        self.assertEqual(runs[1].downloaded, 2)

    def test_stopped_newer_run_does_not_hide_usable_one(self):
        make_run(self.root, '20261001T100000000000Z')
        empty = make_run(self.root, '20261020T100000000000Z', interrupted=True)
        (empty / 'combined.csv').unlink()
        runs = app.find_runs(self.root)
        self.assertIsNone(runs[0].csv)
        self.assertEqual(next(r for r in runs if r.csv).when.day, 1)

    def test_reparsed_csv_is_preferred(self):
        make_run(self.root, '20261001T100000000000Z', rows=5, reparsed=True)
        run = app.find_runs(self.root)[0]
        self.assertEqual((run.csv.name, run.rows), ('combined_reparsed.csv', 10))

    def test_template_status(self):
        ok, text = app.template_status(app.TEMPLATES / app.DEFAULT_TEMPLATE_NAME)
        self.assertTrue(ok, text)
        self.assertIn('20 sample products, macros included', text)
        self.assertFalse(app.template_status(self.root / 'missing.xlsm')[0])

    def test_login_is_saved_to_env_file(self):
        with patch.object(app, 'ENV_FILE', self.root / 'sub' / '.env'), \
             patch.dict('os.environ', {}, clear=True):
            self.assertEqual(app.read_login(), ('', ''))
            app.save_login('user', 'p@ss "word"')
            self.assertEqual(app.read_login(), ('user', 'p@ss "word"'))


@unittest.skipIf(app is None, 'tkinter is not available')
class SourceChoiceTests(unittest.TestCase):
    """The window itself: which download "Create workbook" uses (needs a display)."""

    def setUp(self):
        try:
            self.root = app.tk.Tk()
        except app.tk.TclError as error:
            self.skipTest(f'no display: {error}')
        self.data = Path(tempfile.mkdtemp())
        make_run(self.data, '20261001T100000000000Z', rows=100)
        make_run(self.data, '20261020T100000000000Z', rows=40, interrupted=True)  # stopped, has products
        patcher = patch.object(app, 'DATA', self.data)
        patcher.start()
        self.addCleanup(patcher.stop)
        self.addCleanup(self.root.destroy)
        self.window = app.App(self.root)

    def test_stopped_download_is_not_the_default(self):
        csv, description = self.window.source()
        self.assertIn('20261001', str(csv))
        self.assertIn('is not used: the download was stopped', self.window.download_warning.cget('text'))

    def test_developer_can_choose_any_download(self):
        self.window.dev.set(True)
        self.window.apply_mode()
        labels = self.window.source_box['values']
        self.assertTrue(labels[0].startswith('Newest finished download (01 Oct 2026'))
        stopped = next(i for i, label in enumerate(labels) if 'stopped' in label)
        self.window.source_box.current(stopped)
        self.window.choose_source(stopped)
        self.root.update()
        self.assertIn('20261020', str(self.window.source()[0]))
        self.window.choose_source(0)
        self.assertIn('20261001', str(self.window.source()[0]))



@unittest.skipIf(app is None, 'tkinter is not available')
class TemplateChoiceTests(unittest.TestCase):
    def setUp(self):
        try:
            self.root = app.tk.Tk()
        except app.tk.TclError as error:
            self.skipTest(f'no display: {error}')
        self.addCleanup(self.root.destroy)
        self.data = Path(tempfile.mkdtemp())
        self.templates = self.data / 'Templates'
        for name, value in (('DATA', self.data), ('TEMPLATES', self.templates),
                            ('SETTINGS_FILE', self.data / 'settings.json')):
            patcher = patch.object(app, name, value)
            patcher.start()
            self.addCleanup(patcher.stop)

    def test_shipped_templates_installed_once_without_overwriting(self):
        app.install_templates()
        shipped = app.BUNDLED_TEMPLATES / app.DEFAULT_TEMPLATE_NAME
        installed = self.templates / app.DEFAULT_TEMPLATE_NAME
        self.assertEqual(installed.read_bytes(), shipped.read_bytes())
        installed.write_bytes(b'changed by the user')
        app.install_templates()
        self.assertEqual(installed.read_bytes(), b'changed by the user')

    def test_copy_is_selected_and_remembered(self):
        window = app.App(self.root)
        self.assertEqual(window.template_name, app.DEFAULT_TEMPLATE_NAME)
        with patch.object(app.simpledialog, 'askstring', return_value='Kitchen: v2'):
            window.copy_template()
        self.assertEqual(window.template_name, 'Kitchen v2.xlsm')  # ":" is not allowed in file names
        self.assertEqual(list(window.template_box['values']), ['Example Search Enabled.xlsm', 'Kitchen v2.xlsm'])
        self.assertTrue(app.template_status(window.template)[0])
        self.assertEqual(app.App(app.tk.Toplevel(self.root)).template_name, 'Kitchen v2.xlsm')


class CancelTests(unittest.TestCase):
    def test_cancel_stops_before_next_category_and_saves_report(self):
        cancel = threading.Event()
        tree = {1: {'name': 'A', 'childIds': [], 'parentId': None},
                2: {'name': 'B', 'childIds': [], 'parentId': None}}

        def fake_export(session, category_id, path, timeout, alternative):
            path.write_text('Code;Name\n1;X\n', encoding='utf-8')
            cancel.set()  # User presses Stop while category 1 downloads.

        with tempfile.TemporaryDirectory() as folder, \
             patch.object(download_categories, 'START_CATEGORIES', [(1, 'One'), (2, 'Two')]), \
             patch.object(download_categories, 'export', fake_export):
            report = download_categories.download_tree(None, tree, Path(folder), 1, cancel=cancel)
            self.assertTrue(report['interrupted'])
            self.assertEqual([s['category_id'] for s in report['successful_downloads']], [1])
            self.assertTrue((Path(folder) / 'report.json').exists())


class ProgressTests(unittest.TestCase):
    def test_failed_category_share_is_split_among_children(self):
        tree = {1: {'name': 'A', 'childIds': [11, 12], 'parentId': None},
                11: {'name': 'A1', 'childIds': [], 'parentId': 1},
                12: {'name': 'A2', 'childIds': [], 'parentId': 1},
                2: {'name': 'B', 'childIds': [], 'parentId': None}}
        seen = []

        def fake_export(session, category_id, path, timeout, alternative):
            if category_id == 1:
                error = RuntimeError('HTTP 504')
                error.response = type('Response', (), {'status_code': 504})()
                raise error
            path.write_text('Code;Name\n1;X\n', encoding='utf-8')

        with tempfile.TemporaryDirectory() as folder, \
             patch.object(download_categories, 'START_CATEGORIES', [(1, 'One'), (2, 'Two')]), \
             patch.object(download_categories, 'export', fake_export):
            download_categories.download_tree(None, tree, Path(folder), 1,
                                              progress=lambda f, text: seen.append((round(f, 3), text)))
        # Root A (half) fails and is split: A1 and A2 each count a quarter.
        self.assertEqual([f for f, _ in seen], [0, 0, 0.25, 0.5, 1.0])
        self.assertEqual(seen[1][1], 'Downloading A1')



class TooBigTests(unittest.TestCase):
    TREE = {1: {'name': 'Big', 'childIds': [11, 12], 'parentId': None},
            11: {'name': 'B1', 'childIds': [], 'parentId': 1},
            12: {'name': 'B2', 'childIds': [], 'parentId': 1}}

    def download(self, too_big, skip=True):
        attempted = []

        def fake_export(session, category_id, path, timeout, alternative):
            attempted.append(category_id)
            if category_id == 1:
                error = RuntimeError('HTTP 504')
                error.response = type('Response', (), {'status_code': 504})()
                raise error
            path.write_text('Code;Name\n1;X\n', encoding='utf-8')

        with tempfile.TemporaryDirectory() as folder, \
             patch.object(download_categories, 'START_CATEGORIES', [(1, 'One')]), \
             patch.object(download_categories, 'export', fake_export):
            report = download_categories.download_tree(None, self.TREE, Path(folder), 1,
                                                       too_big=too_big, skip_too_big=skip)
        return attempted, report

    def test_skipped_after_two_server_failures_in_a_row(self):
        too_big = {}
        self.assertEqual(self.download(too_big)[0], [1, 11, 12])   # 1st failure: still tried
        self.assertEqual(self.download(too_big)[0], [1, 11, 12])   # 2nd failure: still tried
        attempted, report = self.download(too_big)                  # now skipped
        self.assertEqual(attempted, [11, 12])
        self.assertEqual((report['skipped_as_too_big'], report['fallback_branches']), ([1], [1]))
        self.assertEqual(report['unresolved_failures'], [])
        self.assertEqual(too_big['1']['server_failures'], 2)       # Skipping doesn't count.
        self.assertEqual(self.download(too_big, skip=False)[0], [1, 11, 12])

    def test_retried_after_retry_period_and_forgotten_on_success(self):
        too_big = {'1': {'name': 'Big', 'server_failures': 5, 'last_failed_utc': '2020-01-01T00:00:00+00:00'}}
        self.assertFalse(download_categories.is_too_big(too_big, 1))
        download_categories.record_outcome(too_big, 1, 'Big', False, None)
        self.assertEqual(too_big, {})

    def test_learned_from_earlier_runs(self):
        with tempfile.TemporaryDirectory() as root:
            for stamp, failed, succeeded in (('20261001T000000000000Z', [2, 15], []),
                                             ('20261002T000000000000Z', [2], [15]),
                                             ('20261003T000000000000Z', [2, 15], [])):
                run = Path(root) / f'Demos_recursive_{stamp}'
                run.mkdir()
                report = {'failed_attempts': [{'category_id': c, 'name': f'C{c}', 'outcome': 'server_failure',
                                               'started_utc': '2026-11-18T00:00:00+00:00'} for c in failed],
                          'successful_downloads': [{'category_id': c} for c in succeeded]}
                (run / 'report.json').write_text(json.dumps(report), encoding='utf-8')
            too_big = download_categories.load_too_big(root)
        self.assertEqual({k: v['server_failures'] for k, v in too_big.items()}, {'2': 3, '15': 1})


if __name__ == '__main__':
    unittest.main()
