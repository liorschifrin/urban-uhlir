#!/usr/bin/env python3
"""Copy the kalkulace workbook and replace its produkty tab with a combined CSV.

The template is never modified. Only the produkty rows, the category list on
nastavení and a recalculate-on-open flag change; formulas, formatting,
validation and other sheets are copied unchanged. The copy is always a plain
.xlsx: macros are left out, and the search add-in's panel opens with the file.
"""
import argparse
import csv
import os
import posixpath
import re
import shutil
import sys
import tempfile
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZIP_DEFLATED

import excel_addin

# --------------------------- EDIT THESE SETTINGS ---------------------------
TEMPLATE = Path(__file__).resolve().with_name('excel') / 'Kalkulace.xlsx'
OUTPUT_FILENAME = 'output/{workbook} {timestamp}.xlsx'  # Relative to the current folder.
CATALOG_SHEET = 'produkty'
CATEGORY_LIST_SHEET = 'nastavení'
CATEGORY_LIST_FIRST_ROW = 3   # nastavení!A2 holds "Vše"; real categories start below it.
CATEGORY_LIST_LAST_ROW = 60   # The kalkulace dropdown reads nastavení!A2:A60.
CATALOG_COLUMNS = 13          # produkty A..M: Kategorie + the first 12 CSV columns.
CODE_COLUMN, NAME_COLUMN = 4, 5  # produkty D (Cislo_zbozi2) and E (Nazev_sortimentu).
# The CSV's Category labels written into produkty column A. Unlisted labels are kept as-is.
CATEGORY_NAMES = {
    'Category 2': 'Kování a doplňkový materiál',
    'Category 3': 'Plošné materiály',
    'Category 4': 'Hrany, lišty a lepidla',
}
# ---------------------------------------------------------------------------

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
INTEGER = re.compile(r'-?(0|[1-9]\d{0,14})')  # Same values the template stores as numbers.
BAD_CHARACTERS = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]')


def excel_column(index):
    """Convert a one-based column number into an Excel letter, e.g. 28 -> AB."""
    name = ''
    while index:
        index, remainder = divmod(index - 1, 26)
        name = chr(65 + remainder) + name
    return name


def column_index(reference):
    """Convert a cell reference such as P12 into its one-based column number."""
    index = 0
    for letter in re.match(r'[A-Z]+', reference)[0]:
        index = index * 26 + ord(letter) - 64
    return index


def sheet_part(book, name):
    """Find a worksheet's XML file by following the workbook relationships."""
    sheets = ET.fromstring(book.read('xl/workbook.xml')).find(f'{{{NS}}}sheets')
    sheet = next((s for s in sheets if s.get('name') == name), None)
    if sheet is None:
        raise RuntimeError(f'The workbook has no "{name}" sheet.')
    rid = sheet.get(f'{{{REL}}}id')
    relationship = next(r for r in ET.fromstring(book.read('xl/_rels/workbook.xml.rels'))
                        if r.get('Id') == rid)
    target = relationship.get('Target')
    return posixpath.normpath(target.lstrip('/') if target.startswith('/') else 'xl/' + target)


def shared_strings(book):
    """Read the shared string table used by cells with t="s"."""
    if 'xl/sharedStrings.xml' not in book.namelist():
        return []
    root = ET.fromstring(book.read('xl/sharedStrings.xml'))
    return [''.join(t.text or '' for t in item.iter(f'{{{NS}}}t')) for item in root]


def parse_cell(cell_xml):
    """Parse one <c> element cut out of a worksheet (it lacks the namespace declaration)."""
    return ET.fromstring(cell_xml.replace('<c ', f'<c xmlns="{NS}" ', 1))


def cell_text(cell, strings):
    """Return a cell's displayed text, or '' for empty and formula cells."""
    value = cell.find(f'{{{NS}}}v')
    if cell.get('t') == 'inlineStr':
        return ''.join(t.text or '' for t in cell.iter(f'{{{NS}}}t'))
    if value is None or cell.find(f'{{{NS}}}f') is not None:
        return ''
    return strings[int(value.text)] if cell.get('t') == 's' else value.text or ''


def sheet_rows(xml):
    """Split a worksheet into the text before, inside and after <sheetData>."""
    match = re.search(r'<sheetData(?:\s[^>]*)?>(.*?)</sheetData>|<sheetData\s*/>', xml, re.S)
    if match is None:
        raise RuntimeError('Unsupported worksheet XML layout.')
    rows = re.findall(r'<row\b[^>]*?(?:/>|>.*?</row>)', match[1] or '', re.S)
    return xml[:match.start()], rows, xml[match.end():]


def row_number(row_xml):
    return int(re.search(r'\br="(\d+)"', row_xml)[1])


def row_cells(row_xml):
    return re.findall(r'<c\b[^>]*?(?:/>|>.*?</c>)', row_xml, re.S)


def cell_xml(reference, value, style):
    """Write integers as numbers and everything else as text, like the template."""
    if INTEGER.fullmatch(value):
        return f'<c r="{reference}"{style}><v>{value}</v></c>'
    return (f'<c r="{reference}"{style} t="inlineStr"><is>'
            f'<t xml:space="preserve">{escape(value)}</t></is></c>')


def read_combined_csv(path):
    """Read the combined CSV written by download_categories.py."""
    with open(path, encoding='utf-8-sig', newline='') as handle:
        rows = [row for row in csv.reader(handle, strict=True) if any(v.strip() for v in row)]
    if len(rows) < 2:
        raise RuntimeError(f'{path} has no data rows.')
    if any(len(row) != len(rows[0]) for row in rows):
        raise RuntimeError(f'{path} has rows with different column counts.')
    if len(rows[0]) < CATALOG_COLUMNS:
        raise RuntimeError(f'{path} needs at least {CATALOG_COLUMNS} columns.')
    for row in rows:
        for value in row[:CATALOG_COLUMNS]:
            if len(value) > 32767 or BAD_CHARACTERS.search(value):
                raise RuntimeError('The CSV contains text Excel cannot store.')
    return rows


def catalog_rows(rows):
    """Keep produkty's columns, drop repeats, rename categories and group by category.

    Démos lists a product once per catalogue group and bundle item, so the same
    code and name can appear on many rows. Only the first is kept. Products that
    share a name but have different codes are all kept: either may be current.
    The workbook's produkty!P2 check expects each category in one contiguous block.
    """
    data, seen = [], set()
    for row in rows[1:]:
        key = (row[CODE_COLUMN - 1].strip(), row[NAME_COLUMN - 1].strip())
        if key not in seen:
            seen.add(key)
            data.append([CATEGORY_NAMES.get(row[0], row[0]), *row[1:CATALOG_COLUMNS]])
    order = {}
    for row in data:
        order.setdefault(row[0], len(order))
    data.sort(key=lambda row: order[row[0]])  # Stable: original order within each category.
    return data, list(order)


def replace_catalog(xml, strings, csv_headers, data):
    """Rebuild produkty rows 2+, keeping row 1 and the status cells beyond column M."""
    before, rows, after = sheet_rows(xml)
    header = next((r for r in rows if row_number(r) == 1), None)
    if header is None:
        raise RuntimeError(f'{CATALOG_SHEET} is missing its header row.')
    headers = [cell_text(parse_cell(c), strings) for c in row_cells(header)
               if column_index(re.search(r'\br="([A-Z]+)', c)[1]) <= CATALOG_COLUMNS]
    if headers[1:] != csv_headers[1:CATALOG_COLUMNS]:
        raise RuntimeError(f'CSV columns B..M do not match {CATALOG_SHEET}: '
                           f'{csv_headers[1:CATALOG_COLUMNS]} vs {headers[1:]}')

    # Template styles per column, and cells to the right of the data (O2, P2, ...).
    # Existing product rows (sample data, or a whole earlier price list) are replaced.
    styles, extras = {}, {}
    for row in rows:
        number = row_number(row)
        for cell in row_cells(row) if number > 1 else ():
            column = column_index(re.search(r'\br="([A-Z]+)', cell)[1])
            if column > CATALOG_COLUMNS:
                extras.setdefault(number, []).append(cell)
            elif number == 2:
                style = re.search(r'\ss="\d+"', cell)
                styles[column] = style[0] if style else ''
    out = [header]
    last = max([len(data) + 1, *extras])
    for number in range(2, last + 1):
        values = data[number - 2] if number - 2 < len(data) else []
        cells = [cell_xml(f'{excel_column(col)}{number}', value, styles.get(col, ''))
                 for col, value in enumerate(values, 1) if value != '']
        cells += extras.get(number, [])
        if cells:
            out.append(f'<row r="{number}">' + ''.join(cells) + '</row>')
    width = max(CATALOG_COLUMNS, *(column_index(re.search(r'\br="([A-Z]+)', c)[1])
                                   for c in row_cells(header)))
    before = re.sub(r'<dimension\b[^>]*/>', f'<dimension ref="A1:{excel_column(width)}{last}"/>',
                    before, count=1)
    return before + '<sheetData>' + ''.join(out) + '</sheetData>' + after


def add_categories(xml, strings, categories):
    """Append categories missing from nastavení's dropdown list, below the last entry."""
    before, rows, after = sheet_rows(xml)
    by_number = {row_number(r): r for r in rows}
    existing, last_used = set(), CATEGORY_LIST_FIRST_ROW - 1
    # Start one row early so the "Vše" entry is never added again as a category.
    for number in range(CATEGORY_LIST_FIRST_ROW - 1, CATEGORY_LIST_LAST_ROW + 1):
        cell = re.search(rf'<c\b[^>]*\br="A{number}"[^>]*?(?:/>|>.*?</c>)', by_number.get(number, ''), re.S)
        text = cell_text(parse_cell(cell[0]), strings) if cell else ''
        if text.strip():
            existing.add(text.strip())
            last_used = max(last_used, number)
    missing = [c for c in categories if c not in existing]
    if last_used + len(missing) > CATEGORY_LIST_LAST_ROW:
        raise RuntimeError(f'Not enough room in {CATEGORY_LIST_SHEET}!A{CATEGORY_LIST_FIRST_ROW}:'
                           f'A{CATEGORY_LIST_LAST_ROW} for categories {missing}.')

    for number, category in enumerate(missing, last_used + 1):
        row = by_number.get(number, f'<row r="{number}"></row>')
        old = re.search(rf'<c\b[^>]*\br="A{number}"[^>]*?(?:/>|>.*?</c>)', row, re.S)
        style = re.search(r'\ss="\d+"', old[0]) if old else None
        new = (f'<c r="A{number}"{style[0] if style else ""} t="inlineStr"><is>'
               f'<t xml:space="preserve">{escape(category)}</t></is></c>')
        if old:
            row = row[:old.start()] + new + row[old.end():]
        elif row.endswith('/>'):
            row = row[:-2] + '>' + new + '</row>'
        else:
            row = re.sub(r'(<row\b[^>]*>)', lambda m: m[1] + new, row, count=1)  # Column A comes first.
        by_number[number] = row
    rows = [by_number[n] for n in sorted(by_number)]
    return before + '<sheetData>' + ''.join(rows) + '</sheetData>' + after, missing


SHARED_CELL = re.compile(r'(<c\b[^>]*\bt="s"[^>]*>(?:(?!</c>).)*?<v>)(\d+)(</v>)', re.S)


def prune_shared_strings(parts):
    """Drop shared strings no worksheet uses and renumber the cells that remain.

    parts maps file names to XML text and must hold every worksheet and
    xl/sharedStrings.xml; it is changed in place. Returns how many were dropped.
    """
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


def recalculate_on_open(xml):
    """Ask Excel to recalculate every formula when the copy is first opened."""
    if re.search(r'<calcPr\b', xml):
        xml = re.sub(r'\sfullCalcOnLoad="[^"]*"', '', xml)
        return re.sub(r'<calcPr\b', '<calcPr fullCalcOnLoad="1"', xml, count=1)
    # A workbook without the element: it belongs before these, in the order the format prescribes.
    later = re.search(r'<(?:oleSize|customWorkbookViews|pivotCaches|smartTagPr|smartTagTypes|webPublishing|'
                      r'fileRecoveryPr|webPublishObjects|extLst)\b|</workbook>', xml)
    return xml[:later.start()] + '<calcPr fullCalcOnLoad="1"/>' + xml[later.start():]


def publish(staged, destination):
    """Give a finished file its final name without ever replacing an existing file.

    staged must be in destination's folder. Raises FileExistsError when the name is
    taken, leaving that file alone; the staged file is removed in every case.
    """
    try:
        if os.name == 'nt':
            os.rename(staged, destination)          # On Windows this refuses to replace a file.
            return
        try:
            os.link(staged, destination)            # Refuses too.
        except FileExistsError:
            raise
        except OSError:                             # A disk without hard links: create the name, then fill it.
            with destination.open('xb') as target:
                try:
                    with staged.open('rb') as source:
                        shutil.copyfileobj(source, target)
                except BaseException:
                    target.close()
                    destination.unlink(missing_ok=True)
                    raise
    finally:
        Path(staged).unlink(missing_ok=True)


def update_workbook(template, csv_path, destination, progress=None, panel=True):
    """Write a filled copy of template to destination and return a short summary.

    progress(fraction, text), if given, is called as each stage starts. With
    panel=False the copy has no reference to the search add-in (for templates).
    """
    progress = progress or (lambda fraction, text: None)
    progress(0.0, 'Reading the CSV')
    rows = read_combined_csv(csv_path)
    data, categories = catalog_rows(rows)
    if len(data) + 1 > 100001:
        raise RuntimeError('produkty formulas only cover rows 2..100001.')

    with ZipFile(template) as original:
        if any(n.startswith('_xmlsignatures/') for n in original.namelist()):
            raise RuntimeError('A digitally signed workbook cannot be modified safely.')
        progress(0.3, 'Filling the produkty tab')
        strings = shared_strings(original)
        catalog_part = sheet_part(original, CATALOG_SHEET)
        list_part = sheet_part(original, CATEGORY_LIST_SHEET)
        changed = {
            catalog_part: replace_catalog(original.read(catalog_part).decode('utf-8'),
                                          strings, rows[0], data),
            'xl/workbook.xml': recalculate_on_open(original.read('xl/workbook.xml').decode('utf-8')),
        }
        changed[list_part], added = add_categories(original.read(list_part).decode('utf-8'),
                                                   strings, categories)
        # A template that held a price list of its own (any workbook can be a template) would
        # carry all of that list's texts along, unused: leave them out of the copy.
        old_catalog = original.read(catalog_part).decode('utf-8')
        if ('xl/sharedStrings.xml' in original.namelist()
                and len(SHARED_CELL.findall(old_catalog)) > len(SHARED_CELL.findall(changed[catalog_part]))):
            progress(0.5, 'Tidying up')
            parts = {name: changed.get(name) or original.read(name).decode('utf-8') for name in original.namelist()
                     if (name.startswith('xl/worksheets/') and name.endswith('.xml')) or name == 'xl/sharedStrings.xml'}
            prune_shared_strings(parts)
            changed.update(parts)
        for xml in changed.values():
            ET.fromstring(xml)  # Catch malformed XML before saving the copy.

        # Stage the archive first. A failed export must not leave a partial workbook.
        progress(0.6, 'Saving the workbook')
        destination.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryFile() as staged:
            with ZipFile(staged, 'w', ZIP_DEFLATED) as updated:
                updated.comment = original.comment
                for item in original.infolist():
                    content = changed.get(item.filename)
                    part = excel_addin.convert_part(
                        item.filename, content.encode('utf-8') if content else original.read(item.filename), panel)
                    if part is not None:
                        updated.writestr(item, part)
                for name, part in (excel_addin.panel_parts() if panel else {}).items():
                    updated.writestr(name, part)
            staged.seek(0)
            # Written in full under a hidden name next to the destination, and only then given
            # its name: a disk that fills up never leaves half a workbook behind.
            if destination.exists():
                raise FileExistsError(str(destination))
            hidden = destination.with_name(f'.{destination.name}.{os.getpid()}.tmp')
            try:
                with hidden.open('wb') as handle:
                    shutil.copyfileobj(staged, handle)
            except BaseException:
                hidden.unlink(missing_ok=True)
                raise
            publish(hidden, destination)
    return len(data), len(rows) - 1 - len(data), categories, added


def default_output(template, folder='.'):
    """Where a new filled copy goes: OUTPUT_FILENAME, relative to folder."""
    stamp = datetime.now().strftime('%Y-%m-%d %H.%M')
    path = Path(folder) / OUTPUT_FILENAME.format(workbook=Path(template).stem, timestamp=stamp)
    number = 2
    while path.exists():   # A second workbook in the same minute.
        path = path.with_name(f'{path.stem.split(" (")[0]} ({number}){path.suffix}')
        number += 1
    return path


def catalog_product_count(template):
    """How many rows below the headers of the workbook's produkty tab hold products."""
    with ZipFile(template) as book:
        xml = book.read(sheet_part(book, CATALOG_SHEET)).decode('utf-8')
    return sum(1 for row in sheet_rows(xml)[1] if row_number(row) > 1 and any(
        column_index(re.search(r'\br="([A-Z]+)', c)[1]) <= CATALOG_COLUMNS and re.search(r'<v>|<is>', c)
        for c in row_cells(row)))


def parse_arguments():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('csv', type=Path, help='Combined CSV from download_categories.py')
    parser.add_argument('--template', type=Path, default=TEMPLATE,
                        help=f'Workbook to copy (default: {TEMPLATE.name} in excel/)')
    parser.add_argument('--output', type=Path,
                        help='Output workbook path (default: OUTPUT_FILENAME in the current folder)')
    return parser.parse_args()


def main():
    args = parse_arguments()
    if not args.template.is_file() or args.template.suffix.lower() not in ('.xlsx', '.xlsm'):
        raise RuntimeError(f'Template not found or not .xlsx/.xlsm: {args.template}')
    output = args.output or default_output(args.template)
    if output.suffix.lower() != '.xlsx':
        raise RuntimeError('The output must end in .xlsx.')
    if output.exists():
        raise RuntimeError(f'Output already exists: {output}')
    count, repeats, categories, added = update_workbook(args.template, args.csv, output)
    print(f'Wrote {count:,} products in {len(categories)} categories '
          f'({repeats:,} repeated rows skipped): {output.resolve()}')
    if added:
        print(f'Added to {CATEGORY_LIST_SHEET} dropdown list: {", ".join(added)}')


if __name__ == '__main__':
    try:
        main()
    except Exception as error:
        print(f'Error: {error}', file=sys.stderr)
        sys.exit(1)
