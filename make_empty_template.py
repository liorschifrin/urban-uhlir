#!/usr/bin/env python3
"""Write a copy of a workbook with the produkty tab emptied, for use as the template.

Keeps the produkty headers, column styles and status cells (O1:P3), and the
nastavení category list. Unused text left behind by the old products is removed
from the shared string table so the template stays small.
"""
import argparse
import re
import shutil
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED

import update_workbook as wb


def clear_catalog(xml):
    """Remove produkty's product cells, keeping row 1, row 2's styles and status cells."""
    before, rows, after = wb.sheet_rows(xml)
    kept = []
    for row in rows:
        number = wb.row_number(row)
        if number == 1:
            kept.append(row)
            continue
        cells = []
        for cell in wb.row_cells(row):
            reference = re.search(r'\br="([A-Z]+\d+)"', cell)[1]
            if wb.column_index(reference) > wb.CATALOG_COLUMNS:
                cells.append(cell)
            elif number == 2 and (style := re.search(r'\ss="\d+"', cell)):
                cells.append(f'<c r="{reference}"{style[0]}/>')  # Style only, so new rows match.
        if cells:
            kept.append(f'<row r="{number}">' + ''.join(cells) + '</row>')
    last = max(wb.row_number(r) for r in kept)
    before = re.sub(r'<dimension\b[^>]*/>', f'<dimension ref="A1:P{last}"/>', before, count=1)
    return before + '<sheetData>' + ''.join(kept) + '</sheetData>' + after


SHARED_CELL = re.compile(r'(<c\b[^>]*\bt="s"[^>]*>(?:(?!</c>).)*?<v>)(\d+)(</v>)', re.S)


def prune_shared_strings(parts):
    """Drop shared strings no worksheet uses and renumber the cells that remain."""
    used = sorted({int(m[2]) for name, xml in parts.items() if name.startswith('xl/worksheets/')
                   for m in SHARED_CELL.finditer(xml)})
    new_index = {old: new for new, old in enumerate(used)}
    for name, xml in parts.items():
        if name.startswith('xl/worksheets/'):
            parts[name] = SHARED_CELL.sub(lambda m: f'{m[1]}{new_index[int(m[2])]}{m[3]}', xml)
    table = parts['xl/sharedStrings.xml']
    start = table.index('>', table.index('<sst')) + 1
    items = re.findall(r'<si\b[^>]*?(?:/>|>.*?</si>)', table, re.S)
    header = re.sub(r'\s(?:count|uniqueCount)="\d+"', '', table[:start])
    header = header.replace('<sst', f'<sst count="{len(used)}" uniqueCount="{len(used)}"', 1)
    parts['xl/sharedStrings.xml'] = header + ''.join(items[i] for i in used) + '</sst>'
    return len(items) - len(used)


def make_empty_template(source, destination):
    with ZipFile(source) as original:
        catalog = wb.sheet_part(original, wb.CATALOG_SHEET)
        parts = {n: original.read(n).decode('utf-8') for n in original.namelist()
                 if n.startswith('xl/worksheets/sheet') or n == 'xl/sharedStrings.xml'}
        parts[catalog] = clear_catalog(parts[catalog])
        # Cached results such as the product count are stale until Excel recalculates.
        parts['xl/workbook.xml'] = wb.recalculate_on_open(original.read('xl/workbook.xml').decode('utf-8'))
        removed = prune_shared_strings(parts) if 'xl/sharedStrings.xml' in parts else 0
        for xml in parts.values():
            ET.fromstring(xml)  # Catch malformed XML before saving the copy.

        with tempfile.TemporaryFile() as staged:
            with ZipFile(staged, 'w', ZIP_DEFLATED) as updated:
                updated.comment = original.comment
                for item in original.infolist():
                    content = parts.get(item.filename)
                    updated.writestr(item, content.encode('utf-8') if content else original.read(item.filename))
            staged.seek(0)
            with destination.open('xb') as handle:
                shutil.copyfileobj(staged, handle)
    return removed


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path, help='Workbook with products in produkty')
    parser.add_argument('output', type=Path, help='Path for the emptied copy (must not exist)')
    args = parser.parse_args()
    removed = make_empty_template(args.workbook, args.output)
    print(f'Wrote empty template ({removed:,} unused strings removed): {args.output.resolve()}')


if __name__ == '__main__':
    try:
        main()
    except Exception as error:
        print(f'Error: {error}', file=sys.stderr)
        sys.exit(1)
