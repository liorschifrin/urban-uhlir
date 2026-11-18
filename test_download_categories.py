"""Offline tests for recursive fallback; no credentials or network required."""
import csv
import json
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import download_categories as app


class ServerFailure(RuntimeError):
    """Mimic requests.HTTPError without needing installed network packages."""
    def __init__(self, status):
        super().__init__(f'HTTP {status}')
        self.response = SimpleNamespace(status_code=status)


def tree_fixture():
    """Provide three roots and two nested fallback levels."""
    return app.validate_tree([
        {'id': 2}, {'id': 20, 'parentId': 2}, {'id': 21, 'parentId': 20},
        {'id': 22, 'parentId': 20}, {'id': 3}, {'id': 30, 'parentId': 3},
        {'id': 4}, {'id': 40, 'parentId': 4},
    ])


class DownloadTests(unittest.TestCase):
    def test_csv_escaped_quotes_after_sniffer_sample(self):
        # The initial sample has no escaped quotes; later product names do.
        for separator in (',', ';', '\t'):
            with self.subTest(separator=separator), tempfile.TemporaryDirectory() as folder:
                path = Path(folder) / 'category.csv'
                rows = [['Code', 'Name']] + [['001', 'Product ' + 'x' * 100] for _ in range(700)]
                rows.append(['002', 'Mounting plate "Hettich Direkt", D=5.0 mm\nSecond line'])
                with path.open('w', encoding='utf-8-sig', newline='') as handle:
                    csv.writer(handle, delimiter=separator).writerows(rows)
                self.assertEqual(app.read_csv(path), rows)

    def test_csv_still_rejects_inconsistent_columns(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'category.csv'
            path.write_text('Code,Name\n001,Product,Extra\n')
            with self.assertRaisesRegex(RuntimeError, 'Inconsistent column counts'):
                app.read_csv(path)

    def test_recursive_server_fallback_and_retained_files(self):
        calls = []

        def export(session, category_id, path, timeout, alternative):
            calls.append(category_id)
            if category_id in (2, 20, 22):
                raise ServerFailure(504)
            path.write_text(f'Code;Name\n00{category_id};Product\n', encoding='utf-8')

        with tempfile.TemporaryDirectory() as folder:
            folder = Path(folder)
            with patch.object(app, 'export', export), patch.object(app.time, 'perf_counter', side_effect=range(0, 1000, 31)):
                report = app.download_tree(None, tree_fixture(), folder, 600)
            self.assertEqual(calls, [2, 20, 21, 22, 3, 4])
            self.assertEqual([r['category_id'] for r in report['unresolved_failures']], [22])
            self.assertEqual(report['fallback_branches'], [2, 20])
            self.assertEqual(report['combined_rows'], 3)
            self.assertEqual(len(list((folder / 'downloads').glob('*.csv'))), 3)
            self.assertEqual(len(app.read_csv(folder / 'slow_server_failures.csv')), 4)
            combined = (folder / 'combined.csv').read_text(encoding='utf-8-sig')
            self.assertIn('Category 2,0021', combined)
            self.assertTrue((folder / 'report.json').exists())

    def test_non_server_failure_does_not_expand_and_fast_server_failure_not_slow(self):
        calls = []

        def export(session, category_id, path, timeout, alternative):
            calls.append(category_id)
            if category_id == 2:
                raise RuntimeError('Local connection timed out')
            if category_id == 3:
                raise ServerFailure(500)
            path.write_text('Code\n001\n')

        with tempfile.TemporaryDirectory() as folder:
            folder = Path(folder)
            with patch.object(app, 'export', export):
                app.download_tree(None, tree_fixture(), folder, 600)
            self.assertEqual(calls, [2, 3, 30, 4])
            self.assertFalse((folder / 'slow_server_failures.csv').exists())

    def test_rate_limit_stops_without_fanout_and_reports_no_combined_file(self):
        with tempfile.TemporaryDirectory() as folder:
            folder = Path(folder)
            with patch.object(app, 'export', side_effect=ServerFailure(429)) as export:
                report = app.download_tree(None, tree_fixture(), folder, 600)
            self.assertEqual(export.call_count, 1)
            self.assertTrue(report['stopped_for_login_or_rate_limit'])
            self.assertFalse((folder / 'combined.csv').exists())

    def test_interrupt_still_merges_successes(self):
        def export(session, category_id, path, timeout, alternative):
            if category_id == 3:
                raise KeyboardInterrupt
            path.write_text('Code\n001\n')

        with tempfile.TemporaryDirectory() as folder:
            with patch.object(app, 'export', export):
                report = app.download_tree(None, tree_fixture(), Path(folder), 600)
            self.assertTrue(report['interrupted'])
            self.assertEqual(report['combined_rows'], 1)

    def test_heading_and_nested_child_discovery(self):
        # Headings are siblings of their category lists, not ancestor list items.
        html = ''.join(f'''<div class="js-price-list-main-category">
        <h2 class="js-price-list-category-item" data-category-id="{i}">Root</h2>
        <ul><li class="js-price-list-category-item" data-category-id="{i}0">
        <span class="js-price-list-category-name">Child</span>
        <ul><li class="js-price-list-category-item" data-category-id="{i}1">
        <span class="js-price-list-category-name">Leaf</span></li></ul></li></ul></div>'''
                       for i in (2, 3, 4))
        tree = app.discover_categories(html)
        self.assertEqual(tree[2]['childIds'], [20])
        self.assertEqual(tree[20]['childIds'], [21])
        self.assertEqual(tree[21]['childIds'], [])

    def test_map_rejects_cycles(self):
        with self.assertRaisesRegex(RuntimeError, 'cycle'):
            app.validate_tree([{'id': 2, 'parentId': 20}, {'id': 20, 'parentId': 2}])


if __name__ == '__main__':
    unittest.main()
