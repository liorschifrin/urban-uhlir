#!/usr/bin/env python3
"""Turn a copy of a workbook into a template: produkty holds only sample products.

Keeps the produkty headers, column styles and status cells (O1:P3), and the
nastavení category list. Unused text left behind by the old products is removed
from the shared string table so the template stays small. The sample products
(excel/sample_products.csv) let the search panel be tried on the template;
update_workbook.py replaces them with the real price list.

The template is a plain .xlsx: macros, any add-in reference saved by Excel, the
old ProductEntry name and the folder path Excel records are left out. So are the
results Excel stored for every formula: in a workbook that was a real quote they
hold real prices, and Excel works them out again when the file is opened.
"""
import argparse
import re
import shutil
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED

import excel_addin
import update_workbook as wb

SAMPLE_CSV = Path(__file__).resolve().with_name('excel') / 'sample_products.csv'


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


FORMULA_RESULT = re.compile(r'(<c\b[^>]*>\s*<f\b(?:[^>]*/>|[^>]*>(?:(?!</f>).)*</f>))\s*(?:<v>[^<]*</v>|<v/>)', re.S)


def clear_formula_results(xml):
    """Remove the stored result from every formula cell of a worksheet."""
    return FORMULA_RESULT.sub(r'\1', xml)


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


def tidy_workbook_xml(xml):
    """Drop what a template shouldn't carry: the folder it was saved in and the
    ProductEntry name the old macro used (the add-in finds the rows by their header)."""
    xml = re.sub(r'<mc:AlternateContent\b(?:(?!</mc:AlternateContent>).)*?x15ac:absPath.*?</mc:AlternateContent>',
                 '', xml, flags=re.S)
    xml = re.sub(r'<definedName\b[^>]*\bname="ProductEntry"[^>]*>.*?</definedName>', '', xml, flags=re.S)
    return re.sub(r'<definedNames>\s*</definedNames>', '', xml)


def make_template(source, destination, sample_csv=SAMPLE_CSV):
    """Write the template to destination; returns (unused strings removed, sample products)."""
    if not sample_csv:
        return empty_copy(source, destination), 0
    with tempfile.TemporaryDirectory() as folder:
        empty = Path(folder) / ('empty' + Path(destination).suffix)
        removed = empty_copy(source, empty)
        count = wb.update_workbook(empty, sample_csv, destination, panel=False)[0]
    return removed, count


def empty_copy(source, destination):
    """Write a copy of source with produkty emptied; returns the unused strings removed."""
    with ZipFile(source) as original:
        catalog = wb.sheet_part(original, wb.CATALOG_SHEET)
        parts = {n: original.read(n).decode('utf-8') for n in original.namelist()
                 if n.startswith('xl/worksheets/sheet') or n == 'xl/sharedStrings.xml'}
        parts[catalog] = clear_catalog(parts[catalog])
        for name in parts:
            if name.startswith('xl/worksheets/'):
                parts[name] = clear_formula_results(parts[name])
        # Cached results such as the product count are stale until Excel recalculates.
        parts['xl/workbook.xml'] = tidy_workbook_xml(
            wb.recalculate_on_open(original.read('xl/workbook.xml').decode('utf-8')))
        removed = prune_shared_strings(parts) if 'xl/sharedStrings.xml' in parts else 0
        for xml in parts.values():
            ET.fromstring(xml)  # Catch malformed XML before saving the copy.

        with tempfile.TemporaryFile() as staged:
            with ZipFile(staged, 'w', ZIP_DEFLATED) as updated:
                updated.comment = original.comment
                for item in original.infolist():
                    content = parts.get(item.filename)
                    data = excel_addin.convert_part(
                        item.filename, content.encode('utf-8') if content else original.read(item.filename), False)
                    if data is not None:
                        updated.writestr(item, data)
            staged.seek(0)
            with destination.open('xb') as handle:
                shutil.copyfileobj(staged, handle)
    return removed


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path, help='Workbook to make the template from (e.g. a filled one)')
    parser.add_argument('output', type=Path, help='Path for the template (must not exist)')
    parser.add_argument('--empty', action='store_true', help='Leave produkty empty instead of adding sample products')
    args = parser.parse_args()
    removed, samples = make_template(args.workbook, args.output, None if args.empty else SAMPLE_CSV)
    print(f'Wrote template with {samples} sample products ({removed:,} unused strings removed): '
          f'{args.output.resolve()}')


if __name__ == '__main__':
    try:
        main()
    except Exception as error:
        print(f'Error: {error}', file=sys.stderr)
        sys.exit(1)
