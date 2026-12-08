"""Builds the tester kit for the Excel add-in.

    python addin/scripts/make_test_kit.py --manifest addin/manifest-hosted.xml --out <folder>

With --workbook <a full workbook from the app> it makes a private kit instead
(test-kit-full.zip, no index.html) whose test workbook has the whole price
list. That one has the account's prices: share it privately, never publish it.

Writes into <folder>:
  index.html                 the instructions page (from addin/kit/install.html)
  test-kit.zip               everything a tester needs, in one folder:
      Instructions.html
      manifest.xml           the hosted manifest
      Product Search test.xlsx
      Install for Windows.cmd / Uninstall for Windows.cmd

The test workbook is the template with its sample products and with the
add-in's panel set to open when the file opens. Only the standard library is
used, so it runs in CI.
"""
import argparse
import csv
import io
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
import excel_addin  # noqa: E402  (the repo root must be on the path first)
import make_template  # noqa: E402
import update_workbook  # noqa: E402

TEMPLATE = ROOT / 'excel' / 'Kalkulace.xlsx'
KIT = ROOT / 'addin' / 'kit'
KIT_FOLDER = 'Product Search test kit'
WORKBOOK_NAME = 'Product Search test.xlsx'

SAMPLE_CSV = ROOT / 'excel' / 'sample_products.csv'
# The status cells beside the price list (P1 and P2 are formulas).
STATUS_LABELS = {'O1': 'Počet produktů', 'O2': 'Řazení kategorií', 'O3': 'Duplicity',
                 'P3': 'duplicitní kódy se zvýrazní červeně ve sloupci D'}


NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
      'pr': 'http://schemas.openxmlformats.org/package/2006/relationships'}


def _text(el) -> str:
    """All <t> text inside a shared-string item or inline string (rich text runs joined)."""
    return ''.join(t.text or '' for t in el.iter(f'{{{NS["m"]}}}t'))


def produkty_cells(workbook: Path):
    """{(row, column letter): text} for every cell of the produkty sheet (parsed as XML)."""
    with zipfile.ZipFile(workbook) as z:
        wbxml = ET.fromstring(z.read('xl/workbook.xml'))
        sheet_el = next(sh for sh in wbxml.iter(f'{{{NS["m"]}}}sheet') if sh.get('name') == 'produkty')
        rid = sheet_el.get(f'{{{NS["r"]}}}id')
        rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        target = next(r.get('Target') for r in rels.iter(f'{{{NS["pr"]}}}Relationship') if r.get('Id') == rid)
        sheet = ET.fromstring(z.read('xl/' + target.lstrip('/').removeprefix('xl/')))
        shared = []
        if 'xl/sharedStrings.xml' in z.namelist():
            shared = [_text(si) for si in ET.fromstring(z.read('xl/sharedStrings.xml')).iter(f'{{{NS["m"]}}}si')]
    cells = {}
    for c in sheet.iter(f'{{{NS["m"]}}}c'):
        ref = re.fullmatch(r'([A-Z]+)(\d+)', c.get('r') or '')
        v = c.find('m:v', NS)
        kind = c.get('t')
        if kind == 'inlineStr':
            value = _text(c)
        elif v is None:
            value = ''
        elif kind == 's':
            value = shared[int(v.text)]
        else:
            value = v.text or ''
        if not ref:
            if value:      # a populated cell without a position: can't be checked, so refuse
                raise SystemExit(f'{workbook}: a produkty cell has no position; cannot check it is sample data.')
            continue
        cells[(int(ref.group(2)), ref.group(1))] = value
    return cells


def check_sample_only(workbook: Path):
    """The public kit (and the public repository) may only hold the sample products.

    produkty must be exactly what update_workbook.py writes from
    excel/sample_products.csv: the headings, the same rows in every column A to M
    (discounts and net prices included), and nothing else beside or below them
    except the status cells O1:P3 with their known labels. No formulas outside
    those, no text left over in the workbook that no cell uses (what a removed
    price list leaves), and no stored formula results on any sheet (in a workbook
    that was a real quote they hold real prices).
    Messages name the place only, never the value: they end up in public logs.
    """
    rows = update_workbook.read_combined_csv(SAMPLE_CSV)
    expected, _ = update_workbook.catalog_rows(rows)
    width = update_workbook.CATALOG_COLUMNS
    headings = ['Kategorie', *rows[0][1:width]]
    cells = {key: value.strip() for key, value in produkty_cells(workbook).items() if value.strip()}

    def same(found, wanted):
        if found == wanted.strip():
            return True
        try:   # Excel may store 20 where the CSV says "20".
            return float(found) == float(wanted)
        except ValueError:
            return False

    def refuse(why):
        raise SystemExit(f'{workbook}: {why} The public kit must only have the sample products from '
                         f'{SAMPLE_CSV.name}; make the template again with make_template.py before publishing.')

    for (row, column) in sorted(cells):
        index = update_workbook.column_index(column)
        if (index > width and not (row <= 3 and column in ('O', 'P'))) or row > len(expected) + 1:
            refuse(f'produkty {column}{row} holds something outside the sample products.')
    for cell, wanted in STATUS_LABELS.items():
        if cells.get((int(cell[1:]), cell[0]), '') != wanted:
            refuse(f'produkty {cell} is not the expected label.')
    for index, wanted in enumerate(headings, 1):
        column = update_workbook.excel_column(index)
        if cells.get((1, column), '') != wanted:
            refuse(f'produkty {column}1 is not the expected heading.')
    for number, wanted in enumerate(expected, 2):
        for index, value in enumerate(wanted, 1):
            column = update_workbook.excel_column(index)
            if not same(cells.get((number, column), ''), value):
                refuse(f'produkty {column}{number} differs from the sample product.')

    with zipfile.ZipFile(workbook) as z:
        catalog = z.read(update_workbook.sheet_part(z, update_workbook.CATALOG_SHEET)).decode('utf-8')
        formulas = re.findall(r'<c\b[^>]*\br="([A-Z]+\d+)"[^>]*>\s*<f\b', catalog)
        for reference in formulas:
            if reference not in ('P1', 'P2'):
                refuse(f'produkty {reference} holds a formula outside the status cells.')
        if sorted(formulas) != ['P1', 'P2']:
            refuse('produkty P1 and P2 must hold the status formulas.')
        sheets = [z.read(n).decode('utf-8') for n in z.namelist() if n.startswith('xl/worksheets/') and n.endswith('.xml')]
        if any(make_template.FORMULA_RESULT.search(xml) for xml in sheets):
            refuse('A sheet stores formula results (the workbook was saved in Excel).')
        used = {int(m) for xml in sheets for m in re.findall(r'<c\b[^>]*\bt="s"[^>]*>(?:(?!</c>).)*?<v>(\d+)</v>', xml, re.S)}
        total = len(update_workbook.shared_strings(z))
    if len(used) != total:
        refuse(f'{total - len(used)} texts are stored in the workbook that no cell uses.')


def test_workbook(template: Path, manifest: str) -> bytes:
    """The workbook as a macro-free .xlsx whose add-in panel opens with the file.
    A workbook saved from Excel with the add-in already has add-in parts: they are
    replaced by a fresh reference (current version, opens with the file)."""
    out = io.BytesIO()
    with zipfile.ZipFile(template) as src, zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename == 'xl/workbook.xml':     # Formulas are worked out when the file is opened.
                data = update_workbook.recalculate_on_open(data.decode('utf-8')).encode('utf-8')
            data = excel_addin.convert_part(info.filename, data)
            if data is not None:
                dst.writestr(info, data)
        for name, data in excel_addin.panel_parts(manifest).items():
            dst.writestr(name, data)
    return out.getvalue()


def windows_script(name: str, addin_id: str) -> bytes:
    text = (KIT / name).read_text(encoding='utf-8').replace('{{ADDIN_ID}}', addin_id)
    return text.replace('\r\n', '\n').replace('\n', '\r\n').encode('utf-8')   # cmd wants CRLF


FULL_NOTE = ('<p class="muted">This test workbook has the whole D\u00e9mos price list with your '
             'prices. Please don\'t share it outside the company.</p>')


def instructions_for(html: str, full: bool) -> str:
    """The instructions page; the full-list kit drops the sample-product notes."""
    if not full:
        return html.replace('<!--SAMPLE-->', '').replace('<!--/SAMPLE-->', '')
    html = re.sub(r'<!--SAMPLE--><p.*?<!--/SAMPLE-->', FULL_NOTE, html, flags=re.S)
    return re.sub(r'<!--SAMPLE-->.*?<!--/SAMPLE-->', '', html, flags=re.S)


def main():
    ap = argparse.ArgumentParser(description=__doc__.split('\n')[0])
    ap.add_argument('--manifest', required=True, type=Path, help='the hosted manifest (from make-manifest.mjs)')
    ap.add_argument('--out', required=True, type=Path, help='folder to write the kit into')
    ap.add_argument('--workbook', type=Path,
                    help='a full workbook from the app for a private kit; default: the template')
    args = ap.parse_args()
    full = args.workbook is not None

    manifest = args.manifest.read_text(encoding='utf-8')
    if 'localhost' in manifest:
        raise SystemExit(f'{args.manifest} still points to localhost: make a hosted manifest first.')
    addin_id, version = excel_addin.manifest_info(manifest)
    if not full:
        check_sample_only(TEMPLATE)
    source = args.workbook or TEMPLATE
    instructions = instructions_for((KIT / 'install.html').read_text(encoding='utf-8'), full)
    workbook = test_workbook(source, manifest)

    args.out.mkdir(parents=True, exist_ok=True)
    if not full:
        (args.out / 'index.html').write_text(instructions, encoding='utf-8')
    zip_path = args.out / ('test-kit-full.zip' if full else 'test-kit.zip')
    with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as z:
        writestr = z.writestr

        def readable(name, data):                     # rw-r--r-- when unzipped on a Mac
            info = zipfile.ZipInfo(name, date_time=__import__('time').localtime()[:6])
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16
            writestr(info, data)
        z.writestr = readable
        z.writestr(f'{KIT_FOLDER}/Instructions.html', instructions)
        z.writestr(f'{KIT_FOLDER}/manifest.xml', manifest)
        z.writestr(f'{KIT_FOLDER}/{WORKBOOK_NAME}', workbook)
        z.writestr(f'{KIT_FOLDER}/Install for Windows.cmd', windows_script('Install for Windows.cmd', addin_id))
        z.writestr(f'{KIT_FOLDER}/Uninstall for Windows.cmd', windows_script('Uninstall for Windows.cmd', addin_id))
    print(f'Wrote {zip_path}' + ('' if full else f' and {args.out / "index.html"}')
          + f' (add-in {addin_id}, version {version})')


if __name__ == '__main__':
    main()
