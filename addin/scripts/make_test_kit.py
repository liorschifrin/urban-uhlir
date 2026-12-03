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

The test workbook is the template with its sample products, without macros
(so Excel shows no macro warning) and with the add-in's panel set to open
when the file opens. Only the standard library is used, so it runs in CI.
"""
import argparse
import csv
import html
import io
import re
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
TEMPLATE = ROOT / 'excel' / 'Example Search Enabled.xlsm'
KIT = ROOT / 'addin' / 'kit'
KIT_FOLDER = 'Product Search test kit'
WORKBOOK_NAME = 'Product Search test.xlsx'

XLSX_MAIN = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
XLSM_MAIN = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'

TASKPANES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<wetp:taskpanes xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:wetp="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11">'
    '<wetp:taskpane dockstate="right" visibility="1" width="350" row="1">'
    '<wetp:webextensionref r:id="rId1"/></wetp:taskpane></wetp:taskpanes>'
)
TASKPANES_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" '
    'Target="webextension1.xml"/></Relationships>'
)
WEBEXTENSION_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" '
    'id="{{{guid}}}">'
    # store="developer" + storeType="Registry" = a sideloaded add-in (Mac wef folder, Windows registry).
    '<we:reference id="{id}" version="{version}" store="developer" storeType="Registry"/>'
    # The property Microsoft documents for opening the pane with the document.
    '<we:alternateReferences/><we:properties>'
    '<we:property name="Office.AutoShowTaskpaneWithDocument" value="true"/></we:properties><we:bindings/>'
    '<we:snapshot xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>'
    '</we:webextension>'
)
CONTENT_TYPES_ADD = (
    '<Override PartName="/xl/webextensions/taskpanes.xml" '
    'ContentType="application/vnd.ms-office.webextensiontaskpanes+xml"/>'
    '<Override PartName="/xl/webextensions/webextension1.xml" '
    'ContentType="application/vnd.ms-office.webextension+xml"/>'
)
ROOT_REL_ADD = (
    '<Relationship Id="rIdWebExtTaskpanes" '
    'Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" '
    'Target="xl/webextensions/taskpanes.xml"/>'
)


SAMPLE_CSV = ROOT / 'excel' / 'sample_products.csv'


def produkty_cells(workbook: Path):
    """{(row, column letter): text} for the produkty sheet (shared and inline strings, numbers)."""
    with zipfile.ZipFile(workbook) as z:
        wbxml = z.read('xl/workbook.xml').decode('utf-8')
        rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
        rid = re.search(r'<sheet [^>]*name="produkty"[^>]*r:id="([^"]+)"', wbxml).group(1)
        rel = next(m for m in re.finditer(r'<Relationship [^>]*>', rels) if f'Id="{rid}"' in m.group(0))
        target = re.search(r'Target="([^"]+)"', rel.group(0)).group(1)
        sheet = z.read('xl/' + target.lstrip('/').removeprefix('xl/')).decode('utf-8')
        shared = []
        if 'xl/sharedStrings.xml' in z.namelist():
            for si in re.findall(r'<si>(.*?)</si>', z.read('xl/sharedStrings.xml').decode('utf-8'), flags=re.S):
                shared.append(html.unescape(''.join(re.findall(r'<t[^>]*>(.*?)</t>', si, flags=re.S))))
    cells = {}
    for m in re.finditer(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', sheet, flags=re.S):
        col, row, attrs, body = m.group(1), int(m.group(2)), m.group(3), m.group(4) or ''
        v = re.search(r'<v>(.*?)</v>', body, flags=re.S)
        if 't="s"' in attrs and v:
            cells[(row, col)] = shared[int(v.group(1))]
        elif 't="inlineStr"' in attrs:
            cells[(row, col)] = html.unescape(''.join(re.findall(r'<t[^>]*>(.*?)</t>', body, flags=re.S)))
        elif v:
            cells[(row, col)] = html.unescape(v.group(1))
    return cells


def check_sample_only(workbook: Path):
    """The public kit may only hold the sample products: every produkty row must be one of
    excel/sample_products.csv, with the same code, name and price."""
    with SAMPLE_CSV.open(encoding='utf-8-sig', newline='') as f:
        rows = list(csv.reader(f))[1:]
    norm = lambda s: re.sub(r'\s+', '', str(s)).replace(',', '.')
    allowed = {(norm(r[3]), r[4].strip(), norm(r[8])) for r in rows}
    cells = produkty_cells(workbook)
    for row in sorted({r for r, _ in cells if r > 1}):
        code, name, price = cells.get((row, 'D'), ''), cells.get((row, 'E'), ''), cells.get((row, 'I'), '')
        if not (code or name or price):
            continue
        try:
            price = norm(f'{float(norm(price)):.2f}')
        except ValueError:
            price = norm(price)
        if (norm(code), name.strip(), price) not in allowed:
            raise SystemExit(f'{workbook}: produkty row {row} ({code} {name!r}) is not one of the sample products in '
                             f'{SAMPLE_CSV.name}. The public kit must only have sample data; reset the template '
                             'with make_template.py before publishing.')


def manifest_info(manifest: str):
    addin_id = re.search(r'<Id>([^<]+)</Id>', manifest).group(1).strip()
    version = re.search(r'<Version>([^<]+)</Version>', manifest).group(1).strip()
    return addin_id, version


def test_workbook(template: Path, addin_id: str, version: str) -> bytes:
    """The template as a macro-free .xlsx whose add-in panel opens with the file."""
    out = io.BytesIO()
    with zipfile.ZipFile(template) as src:
        if any(n.startswith('xl/webextensions/') for n in src.namelist()):
            raise SystemExit(f'{template} already has add-in parts (a test workbook?). Use a workbook from the app or update_workbook.py.')
    with zipfile.ZipFile(template) as src, zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            name = info.filename
            if name.startswith('xl/vbaProject'):
                continue                                  # the macros
            data = src.read(name)
            if name == '[Content_Types].xml':
                s = data.decode('utf-8')
                s = s.replace(XLSM_MAIN, XLSX_MAIN)
                s = re.sub(r'<Default Extension="bin" ContentType="application/vnd\.ms-office\.vbaProject"/>', '', s)
                s = s.replace('</Types>', CONTENT_TYPES_ADD + '</Types>')
                data = s.encode('utf-8')
            elif name == 'xl/_rels/workbook.xml.rels':
                s = data.decode('utf-8')
                s = re.sub(r'<Relationship [^>]*relationships/vbaProject"[^>]*/>', '', s)
                data = s.encode('utf-8')
            elif name == '_rels/.rels':
                s = data.decode('utf-8')
                s = s.replace('</Relationships>', ROOT_REL_ADD + '</Relationships>')
                data = s.encode('utf-8')
            elif name == 'docProps/core.xml':
                s = data.decode('utf-8')                  # no personal names in a shared file
                s = re.sub(r'<dc:creator>[^<]*</dc:creator>', '<dc:creator></dc:creator>', s)
                s = re.sub(r'<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', '<cp:lastModifiedBy></cp:lastModifiedBy>', s)
                data = s.encode('utf-8')
            dst.writestr(info, data)
        dst.writestr('xl/webextensions/taskpanes.xml', TASKPANES_XML)
        dst.writestr('xl/webextensions/_rels/taskpanes.xml.rels', TASKPANES_RELS)
        dst.writestr('xl/webextensions/webextension1.xml',
                     WEBEXTENSION_XML.format(guid=addin_id.upper(), id=addin_id, version=version))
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
                    help='a full workbook (.xlsm or .xlsx from the app) for a private kit; default: the template')
    args = ap.parse_args()
    full = args.workbook is not None

    manifest = args.manifest.read_text(encoding='utf-8')
    if 'localhost' in manifest:
        raise SystemExit(f'{args.manifest} still points to localhost: make a hosted manifest first.')
    addin_id, version = manifest_info(manifest)
    if not full:
        check_sample_only(TEMPLATE)
    instructions = instructions_for((KIT / 'install.html').read_text(encoding='utf-8'), full)
    workbook = test_workbook(args.workbook or TEMPLATE, addin_id, version)

    args.out.mkdir(parents=True, exist_ok=True)
    if not full:
        (args.out / 'index.html').write_text(instructions, encoding='utf-8')
    zip_path = args.out / ('test-kit-full.zip' if full else 'test-kit.zip')
    with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr(f'{KIT_FOLDER}/Instructions.html', instructions)
        z.writestr(f'{KIT_FOLDER}/manifest.xml', manifest)
        z.writestr(f'{KIT_FOLDER}/{WORKBOOK_NAME}', workbook)
        z.writestr(f'{KIT_FOLDER}/Install for Windows.cmd', windows_script('Install for Windows.cmd', addin_id))
        z.writestr(f'{KIT_FOLDER}/Uninstall for Windows.cmd', windows_script('Uninstall for Windows.cmd', addin_id))
    print(f'Wrote {zip_path}' + ('' if full else f' and {args.out / "index.html"}')
          + f' (add-in {addin_id}, version {version})')


if __name__ == '__main__':
    main()
