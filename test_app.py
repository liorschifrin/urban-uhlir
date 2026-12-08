"""Offline checks for the desktop app's data helpers (no window is opened)."""
import csv as csv_module
import gc
import json
import os
import re
import shutil
import tempfile
import threading
import time
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

try:
    import app
except ImportError as error:  # Python without Tk, e.g. Homebrew without python-tk.
    app = None
    REASON = str(error)

import download_categories

if os.environ.get('CI'):   # A test that waits forever must end the run with a traceback, not hold the runner.
    import faulthandler
    faulthandler.dump_traceback_later(240, exit=True)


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

    def test_runs_are_newest_first_and_only_finished_ones_are_complete(self):
        make_run(self.root, '20261001T100000000000Z')
        make_run(self.root, '20261020T100000000000Z', failures=[{}], interrupted=True)
        make_run(self.root, '20261010T100000000000Z', failures=[{}, {}])
        (self.root / 'Demos_recursive_broken').mkdir()  # No report: ignored.
        runs = app.find_runs(self.root)
        self.assertEqual([r.when.day for r in runs], [20, 10, 1])
        self.assertEqual([r.complete for r in runs], [False, True, True])
        self.assertEqual([r.missing for r in runs], [1, 2, 0])
        self.assertEqual(runs[2].downloaded, 2)

    def test_run_without_products_is_not_complete(self):
        empty = make_run(self.root, '20261020T100000000000Z')
        (empty / 'combined.csv').unlink()
        self.assertFalse(app.find_runs(self.root)[0].complete)

    def test_a_download_without_any_products_is_not_complete(self):
        make_run(self.root, '20261020T100000000000Z', rows=0)             # Démos answered with headings only
        self.assertFalse(app.find_runs(self.root)[0].complete)

    def test_damaged_files_do_not_stop_the_app(self):
        run = make_run(self.root, '20261001T100000000000Z')
        (run / 'report.json').write_text('[]', encoding='utf-8')          # valid JSON, wrong shape
        self.assertEqual(app.find_runs(self.root), [])
        settings, env = self.root / 'settings.json', self.root / '.env'
        with patch.object(app, 'SETTINGS_FILE', settings), patch.object(app, 'ENV_FILE', env), \
             patch.dict('os.environ', {}, clear=True):
            for content in ('[]', '"text"', '{"language": ', ''):
                settings.write_text(content, encoding='utf-8')
                self.assertEqual(app.load_settings(), {}, content)
            app.save_settings(language='en')                              # and it can be written again
            self.assertEqual(app.load_settings(), {'language': 'en'})
            env.write_bytes(b'DEMOS_USERNAME=\xff\xfe\n')
            self.assertEqual(app.read_login(), ('', ''))
            env.unlink()
            app.save_login('user', 'pa${HOME}ss')                         # read back exactly as typed
            self.assertEqual(app.read_login(), ('user', 'pa${HOME}ss'))
        (self.root / download_categories.TOO_BIG_FILENAME).write_text('{"2": ', encoding='utf-8')   # cut short
        self.assertEqual(download_categories.load_too_big(self.root), {})
        download_categories.save_too_big(self.root, {'2': {'name': 'Big', 'server_failures': 1}})
        self.assertEqual(download_categories.load_too_big(self.root), {'2': {'name': 'Big', 'server_failures': 1}})
        self.assertEqual([p.name for p in self.root.glob('.*.tmp')], [])

    def test_reparsed_csv_is_preferred(self):
        make_run(self.root, '20261001T100000000000Z', rows=5, reparsed=True)
        run = app.find_runs(self.root)[0]
        self.assertEqual((run.csv.name, run.rows), ('combined_reparsed.csv', 10))

    def test_login_is_saved_to_env_file(self):
        with patch.object(app, 'ENV_FILE', self.root / 'sub' / '.env'), \
             patch.dict('os.environ', {}, clear=True):
            self.assertEqual(app.read_login(), ('', ''))
            app.save_login('user', 'p@ss "word"')
            self.assertEqual(app.read_login(), ('user', 'p@ss "word"'))

    def test_shipped_templates_are_installed_and_only_replaced_by_an_update(self):
        with patch.object(app, 'TEMPLATES', self.root / 'Templates'), \
             patch.object(app, 'SETTINGS_FILE', self.root / 'settings.json'):
            app.install_templates()
            shipped = sorted(p.name for p in app.BUNDLED_TEMPLATES.glob('*.xlsx'))
            self.assertEqual(shipped, ['Kalkulace - Kitchen.xlsx', 'Kalkulace.xlsx'])
            self.assertEqual(sorted(p.name for p in app.list_templates()), shipped)
            installed = app.TEMPLATES / app.TEMPLATE_NAME
            original = installed.read_bytes()
            installed.write_bytes(b'changed by the user')
            app.install_templates()                              # same app: the user's change is kept
            self.assertEqual(installed.read_bytes(), b'changed by the user')
            with patch.object(app, 'TEMPLATES_VERSION', app.TEMPLATES_VERSION + 1):
                app.install_templates()                          # an update with new templates replaces it
            self.assertEqual(installed.read_bytes(), original)
            kept = list((app.TEMPLATES / app.PREVIOUS_TEMPLATES).iterdir())
            self.assertEqual([p.read_bytes() for p in kept], [b'changed by the user'])   # ...but nothing is lost
            self.assertTrue(kept[0].name.startswith('Kalkulace 20'))
            self.assertEqual(sorted(p.name for p in app.list_templates()), shipped)       # and it isn't offered
            installed.write_bytes(b'changed again')
            app.install_templates(replace=True)                  # "Restore the original templates"
            self.assertEqual(installed.read_bytes(), original)
            self.assertEqual(len(list((app.TEMPLATES / app.PREVIOUS_TEMPLATES).iterdir())), 2)
            self.assertEqual(app.install_templates(replace=True), [])   # nothing changed: nothing to keep
            self.assertEqual(len(list((app.TEMPLATES / app.PREVIOUS_TEMPLATES).iterdir())), 2)

    def test_a_template_that_cannot_be_replaced_is_left_as_it_was_and_tried_again(self):
        with patch.object(app, 'TEMPLATES', self.root / 'Templates'), \
             patch.object(app, 'SETTINGS_FILE', self.root / 'settings.json'):
            self.assertEqual(app.install_templates(), [])
            installed = app.TEMPLATES / app.TEMPLATE_NAME
            original = installed.read_bytes()
            installed.write_bytes(b'open in Excel')
            rename = os.rename

            def locked(source, target):                          # Windows: a file open in Excel cannot be moved
                if Path(source) == installed:
                    raise PermissionError('in use')
                rename(source, target)

            with patch.object(app, 'TEMPLATES_VERSION', app.TEMPLATES_VERSION + 1), patch.object(app.os, 'rename', locked):
                self.assertEqual(app.install_templates(), [app.TEMPLATE_NAME])
                self.assertEqual(installed.read_bytes(), b'open in Excel')
                self.assertEqual(sorted(p.name for p in app.list_templates()), ['Kalkulace - Kitchen.xlsx', app.TEMPLATE_NAME])
                self.assertFalse(list(app.TEMPLATES.glob(app.STAGED_PREFIX + '*')))
                self.assertEqual(app.load_settings()['templates_version'], app.TEMPLATES_VERSION - 1)

            def fails_at_the_last_step(source, target):         # the old file moved away, the new one cannot arrive
                if Path(source).name.startswith(app.STAGED_PREFIX) and Path(target) == installed:
                    raise OSError('disk error')
                rename(source, target)

            with patch.object(app, 'TEMPLATES_VERSION', app.TEMPLATES_VERSION + 1), \
                 patch.object(app.os, 'rename', fails_at_the_last_step):
                self.assertEqual(app.install_templates(), [app.TEMPLATE_NAME])
                self.assertEqual(installed.read_bytes(), b'open in Excel')        # put back: never no template
                self.assertFalse(list(app.TEMPLATES.glob(app.STAGED_PREFIX + '*')))
            other = app.TEMPLATES / f'{app.STAGED_PREFIX}999-Kalkulace.xlsx'      # another window's, in use now
            other.write_bytes(b'x')
            with patch.object(app, 'TEMPLATES_VERSION', app.TEMPLATES_VERSION + 1):
                self.assertEqual(app.install_templates(), [])    # Excel closed: the next start finishes the update
                self.assertTrue(other.exists())                  # ...without touching the other window's file
                other.unlink()
                self.assertEqual(installed.read_bytes(), original)
                self.assertEqual(app.load_settings()['templates_version'], app.TEMPLATES_VERSION)

    def test_every_text_has_both_languages_with_the_same_placeholders(self):
        for key, (czech, english) in app.TEXT.items():
            self.assertTrue(czech and english, key)
            self.assertEqual(sorted(re.findall(r'{(\w+)}', czech)), sorted(re.findall(r'{(\w+)}', english)), key)
        for key in app.PROGRESS.values():
            self.assertIn(key, app.TEXT)

    def test_dates_and_numbers_follow_the_language(self):
        when = datetime(2026, 11, 8, 9, 5)
        self.assertEqual(app.friendly_time(when, 'cs'), '8. 11. 2026 09:05')
        self.assertEqual(app.friendly_time(when, 'en'), '08 Nov 2026, 09:05')
        self.assertEqual(app.friendly_number(52268, 'cs'), '52\u00a0268')
        self.assertEqual(app.friendly_number(52268, 'en'), '52,268')

    def test_output_a_console_cannot_show_still_reaches_the_log(self):
        class Console:                                   # a Windows console in a Western code page
            def write(self, text):
                text.encode('cp1252')

        messages = app.queue.Queue()
        writer = app.QueueWriter(messages, Console())
        writer.write('Wrote 20 products to Kuchyně 2026-12-08.xlsx\n')
        self.assertIn('Kuchyně', messages.get_nowait()[1])

    def test_known_errors_are_explained(self):
        self.assertEqual(app.error_key(RuntimeError('Login was not confirmed. Check credentials.')), 'e_login')
        self.assertEqual(app.error_key(ConnectionError('no route')), 'e_network')
        self.assertIsNone(app.error_key(ValueError('something else')))


@unittest.skipIf(app is None, 'tkinter is not available')
class WindowTests(unittest.TestCase):
    """The window itself (needs a display)."""

    def setUp(self):
        try:
            self.root = app.tk.Tk()
        except app.tk.TclError as error:
            self.skipTest(f'no display: {error}')
        self.addCleanup(self.close_window)
        self.data = Path(tempfile.mkdtemp())
        for name, value in (('DATA', self.data), ('TEMPLATES', self.data / 'Templates'),
                            ('SETTINGS_FILE', self.data / 'settings.json'), ('ENV_FILE', self.data / '.env')):
            patcher = patch.object(app, name, value)
            patcher.start()
            self.addCleanup(patcher.stop)
        patcher = patch.object(app, 'addin_installed', lambda: True)
        patcher.start()
        self.addCleanup(patcher.stop)
        # A real dialog would wait for a click nobody makes: any dialog a test does not expect is an error.
        for name in ('showerror', 'showwarning', 'showinfo', 'askyesno'):
            patcher = patch.object(app.messagebox, name, side_effect=AssertionError(f'unexpected dialog: {name}'))
            patcher.start()
            self.addCleanup(patcher.stop)
        self.old = make_run(self.data, '20261001T100000000000Z', rows=100)
        self.new = make_run(self.data, '20261015T100000000000Z', rows=52268, failures=[{}])
        make_run(self.data, '20261020T100000000000Z', rows=40, interrupted=True)   # stopped: never offered
        self.window = app.App(self.root)
        # Let Tk show the window now: one destroyed before it was ever shown crashes Tk 9 on a Mac
        # when a later test processes events.
        self.root.update()

    def close_window(self):
        """Tk objects must be destroyed and freed on this thread, with no worker thread left running:
        freed from another thread, or by a later test, Tk aborts the whole test run."""
        window = getattr(self, 'window', None)
        if window is not None and window.worker is not None:
            window.worker.join(10)
        self.root.update()
        self.root.destroy()
        self.window = self.root = window = None
        gc.collect()

    def test_a_failing_follow_up_does_not_stop_the_window(self):
        def broken(result):
            raise OSError('nothing is registered to open this file')

        with patch.object(app.messagebox, 'showerror') as showerror:
            self.window.start('build', lambda: 1, broken)
            self.wait_until_idle()
        showerror.assert_called_once()
        self.window.start('build', lambda: 2, lambda result: self.window.set_status('done'))
        self.wait_until_idle()                                  # a later task still reports back
        self.assertEqual(self.window.status.cget('text'), 'Hotovo.')

    def test_czech_by_default_and_choices_are_the_complete_downloads(self):
        labels = list(self.window.source_box['values'])
        self.assertEqual(len(labels), 3)
        self.assertIn('52\u00a0268 položek (nejnovější) · chybí 1 kategorií', labels[0])
        self.assertEqual(labels[2], 'Stáhnout nový ceník a použít ho')
        self.assertEqual(self.window.chosen_run().folder, self.new)
        self.assertIn('nebylo dokončeno', self.window.download_warning.cget('text'))

    def test_language_switch_keeps_the_choice_and_is_remembered(self):
        self.window.source_box.current(1)
        self.window.source_chosen()
        self.window.set_language('en')
        self.assertEqual(self.window.chosen_run().folder, self.old)
        self.assertEqual(self.window.build_button.cget('text'), 'Create Excel workbook')
        self.assertIn('100 items', self.window.source_box.get())
        self.assertEqual(app.load_settings()['language'], 'en')
        self.assertEqual(app.App(app.tk.Toplevel(self.root)).lang, 'en')

    def test_new_download_choice_downloads_first(self):
        self.window.source_box.current(2)
        self.window.source_chosen()
        with patch.object(self.window, 'download') as download, patch.object(self.window, 'build_from') as build:
            self.window.create_excel()
        download.assert_called_once_with(then=build)
        build.assert_not_called()

    def test_create_excel_builds_a_macro_free_workbook_that_opens_the_panel(self):
        sample = (app.BUNDLED_TEMPLATES / 'sample_products.csv').read_bytes()
        (self.old / 'combined.csv').write_bytes(sample)
        self.window.source_box.current(1)
        self.window.source_chosen()
        with patch.object(app.messagebox, 'askyesno', return_value=False):
            self.window.create_excel()
            self.wait_until_idle()
        workbook = app.newest_workbook(self.data)
        self.assertIsNotNone(workbook)
        self.assertEqual(workbook.suffix, '.xlsx')
        with ZipFile(workbook) as book:
            names = book.namelist()
        self.assertIn('xl/webextensions/webextension1.xml', names)
        self.assertFalse(any('vbaProject' in name for name in names))
        self.assertIn(workbook.name, self.window.status.cget('text'))
        self.assertIn(workbook.name, self.window.workbook_info.cget('text'))

    def wait_until_idle(self):
        """Let the window's own timer collect the worker thread's result."""
        for _ in range(600):
            self.root.update()
            if not self.window.busy and not self.window.worker.is_alive() and self.window.messages.empty():
                return
            time.sleep(0.02)
        self.fail('the task did not finish')

    def test_template_can_be_chosen_and_is_remembered(self):
        self.assertEqual(list(self.window.template_box['values']), ['Kalkulace - Kitchen.xlsx', app.TEMPLATE_NAME])
        shutil.copy2(app.TEMPLATES / app.TEMPLATE_NAME, app.TEMPLATES / 'Kuchyně.xlsx')
        (app.TEMPLATES / '~$Kuchyně.xlsx').write_bytes(b'lock file')      # Excel's lock file: not a template
        self.window.refresh()
        self.assertEqual(list(self.window.template_box['values']), ['Kalkulace - Kitchen.xlsx', app.TEMPLATE_NAME, 'Kuchyně.xlsx'])
        self.window.template_box.set('Kuchyně.xlsx')
        self.window.template_chosen()
        self.assertEqual(self.window.template, app.TEMPLATES / 'Kuchyně.xlsx')
        self.assertEqual(app.App(app.tk.Toplevel(self.root)).template_name, 'Kuchyně.xlsx')
        (app.TEMPLATES / 'Kuchyně.xlsx').unlink()                          # deleted: back to the original
        self.window.refresh()
        self.assertEqual(self.window.template_name, app.TEMPLATE_NAME)

    def test_workbook_is_created_from_the_chosen_template(self):
        shutil.copy2(app.TEMPLATES / app.TEMPLATE_NAME, app.TEMPLATES / 'Kuchyně.xlsx')
        (self.new / 'combined.csv').write_bytes((app.BUNDLED_TEMPLATES / 'sample_products.csv').read_bytes())
        self.window.select_template('Kuchyně.xlsx')
        with patch.object(app.messagebox, 'askyesno', return_value=True), patch.object(app, 'open_path'):
            self.window.create_excel()
            self.wait_until_idle()
        self.assertTrue(app.newest_workbook(self.data).name.startswith('Kuchyně 20'))

    def test_add_template_from_a_filled_workbook(self):
        filled = self.data / 'Zakázka Novák.xlsx'
        csv = self.data / 'many.csv'
        with (app.BUNDLED_TEMPLATES / 'sample_products.csv').open(encoding='utf-8-sig', newline='') as handle:
            header, first = list(csv_module.reader(handle))[:2]
        with csv.open('w', encoding='utf-8-sig', newline='') as handle:
            csv_module.writer(handle).writerows(
                [header, *([*first[:3], str(100000 + n), f'Produkt {n}', *first[5:]] for n in range(250))])
        app.update_workbook.update_workbook(app.TEMPLATES / app.TEMPLATE_NAME, csv, filled)
        self.assertEqual(app.check_template(filled), 250)
        with patch.object(app.filedialog, 'askopenfilename', return_value=str(filled)):
            self.window.add_template()
            self.wait_until_idle()
        added = app.TEMPLATES / 'Zakázka Novák.xlsx'
        self.assertEqual(self.window.template, added)
        self.assertEqual(app.check_template(added), 20)                    # now the sample products
        with ZipFile(added) as book:
            self.assertFalse([name for name in book.namelist() if 'webextension' in name])
        with patch.object(app.filedialog, 'askopenfilename', return_value=str(filled)):
            self.window.add_template()                                     # same name again: kept apart
            self.wait_until_idle()
        self.assertEqual(self.window.template_name, 'Zakázka Novák (2).xlsx')
        self.assertFalse(list(app.TEMPLATES.glob(app.STAGED_PREFIX + '*')))            # nothing half-made is left

    def test_a_failed_add_leaves_no_file_and_touches_no_template(self):
        before = {p.name: p.read_bytes() for p in app.list_templates()}
        source = self.data / 'Kalkulace.xlsx'                              # same name as a shipped template
        shutil.copy2(app.TEMPLATES / app.TEMPLATE_NAME, source)
        with patch.object(app.filedialog, 'askopenfilename', return_value=str(source)), \
             patch.object(app.make_template, 'make_template', side_effect=OSError('disk full')), \
             patch.object(app.messagebox, 'showerror') as showerror:
            self.window.add_template()
            self.wait_until_idle()
        showerror.assert_called_once()
        self.assertEqual({p.name: p.read_bytes() for p in app.list_templates()}, before)
        self.assertFalse(list(app.TEMPLATES.glob(app.STAGED_PREFIX + '*')))

    def test_a_file_that_is_not_a_kalkulace_workbook_is_refused(self):
        other = self.data / 'notes.xlsx'
        with ZipFile(other, 'w') as book:
            book.writestr('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/'
                          '2006/main"><sheets><sheet name="List1" sheetId="1"/></sheets></workbook>')
        with patch.object(app.filedialog, 'askopenfilename', return_value=str(other)), \
             patch.object(app.messagebox, 'showerror') as showerror:
            self.window.add_template()
        showerror.assert_called_once()
        self.assertIn('„produkty“', showerror.call_args[0][1])
        self.assertEqual(len(self.window.template_box['values']), 2)

    def test_details_are_hidden_until_asked_for(self):
        self.assertFalse(self.window.log_frame.winfo_manager())
        self.window.toggle_details()
        self.assertEqual(self.window.log_frame.winfo_manager(), 'grid')
        self.assertEqual(self.window.details_button.cget('text'), 'Skrýt podrobnosti')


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
