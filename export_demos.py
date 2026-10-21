#!/usr/bin/env python3
"""Attempt Demos form login and export categories 2, 3 and 4 to a combined CSV and Excel Data sheet."""
import argparse
import csv
import io
import tempfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZIP_DEFLATED
import getpass
import os
import re
import sys
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup

BASE = 'https://www.demos24plus.com'
CONFIG = BASE + '/price-list-configuration/'
PREFIX = 'price_list_config_form'


def checked(response):
    response.raise_for_status()
    return response


def same_site(url):
    parsed = urlparse(url)
    if parsed.scheme != 'https' or parsed.netloc != 'www.demos24plus.com':
        raise RuntimeError('Unexpected form destination; credentials were not submitted.')
    return url


def configurator(session, timeout):
    response = checked(session.get(CONFIG, timeout=timeout))
    soup = BeautifulSoup(response.text, 'html.parser')
    control = soup.find('input', attrs={'name': re.compile(
        r'^price_list_config_form\[categoriesIndexedById\]')})
    return response, soup, control is not None


def login(session, username, password, timeout):
    page, soup, logged_in = configurator(session, timeout)
    if logged_in:
        return
    page = checked(session.get(BASE + '/login/', timeout=timeout))
    page_url = page.url
    soup = BeautifulSoup(page.text, 'html.parser')
    form = soup.find('form', attrs={'name': 'front_login_form'})
    if form is None:
        password_input = soup.find('input', attrs={'type': 'password'})
        form = password_input.find_parent('form') if password_input else None
    if form is None:
        title = soup.title.get_text(' ', strip=True) if soup.title else '(no title)'
        raise RuntimeError(
            f'Login form not present in HTTP response. Status: {page.status_code}; '
            f'path: {urlparse(page.url).path}; title: {title}. '
            'The Python response may differ from the browser page.'
        )
    password_input = form.find('input', attrs={'name': 'front_login_form[password]'})
    if password_input is None:
        password_input = form.find('input', attrs={'type': 'password'})
    if password_input is None:
        raise RuntimeError('Login form found, but no password field was present.')
    if form.get('method', 'get').lower() != 'post':
        raise RuntimeError('Login form is not POST; stopped before submitting credentials.')

    fields = {i['name']: i.get('value', '') for i in form.find_all('input')
              if i.get('name') and i.get('type', '').lower() == 'hidden'}
    candidates = [i for i in form.find_all('input')
                  if i.get('name') and i.get('type', 'text').lower() in ('text', 'email')]
    user_input = next((i for i in candidates
                       if i.get('autocomplete') == 'username'
                       or re.search(r'user|login|email', i['name'], re.I)), None)
    if user_input is None and len(candidates) == 1:
        user_input = candidates[0]
    if user_input is None or not password_input.get('name'):
        raise RuntimeError('Could not identify username/password field names.')
    fields[user_input['name']] = username
    fields[password_input['name']] = password
    submit = form.find(['button', 'input'], attrs={'type': 'submit'})
    if submit and submit.get('name'):
        fields[submit['name']] = submit.get('value', '')
    action = same_site(urljoin(page_url, form.get('action') or page_url))
    # Do not forward credentials through an unexpected POST redirect.
    response = checked(session.post(action, data=fields,
                                    headers={'Referer': page_url, 'Origin': BASE},
                                    timeout=timeout, allow_redirects=False))
    if response.status_code in (307, 308):
        raise RuntimeError('Unexpected login POST redirect; stopped.')
    _, _, logged_in = configurator(session, timeout)
    if not logged_in:
        raise RuntimeError('Login was not confirmed. Check credentials or login-form behaviour.')


def export(session, category_id, output, timeout, alternative):
    _, soup, logged_in = configurator(session, timeout)
    if not logged_in:
        raise RuntimeError('Configurator is inaccessible after login.')
    token = soup.find('input', attrs={'name': PREFIX + '[_token]'})
    if token is None:
        raise RuntimeError('Configurator form token not found.')
    fields = {
        f'{PREFIX}[categoriesIndexedById][{category_id}]': '1',
        f'{PREFIX}[exportAllAvailabilities]': '1',
        f'{PREFIX}[exportWithoutDiscounts]': '0',
        f'{PREFIX}[orderMode]': '0',
        f'{PREFIX}[unitMode]': '20' if alternative else '10',
        f'{PREFIX}[format]': 'csv',
        f'{PREFIX}[brandNamesSeparatedByComma]': '',
        f'{PREFIX}[_token]': token.get('value', ''),
    }
    print(f'Generating category {category_id}…', flush=True)
    response = checked(session.post(CONFIG, data=fields, timeout=timeout,
                       headers={'X-Requested-With': 'XMLHttpRequest',
                                'Referer': CONFIG, 'Origin': BASE}))
    try:
        result = response.json()
    except ValueError:
        text = BeautifulSoup(response.text, 'html.parser').get_text(' ', strip=True)
        if 'Překročili jste limit pro export' in text:
            raise RuntimeError('Server rejected the export-selection size.')
        raise RuntimeError('Generation returned HTML instead of JSON; login or form token may need browser handling.')
    if not isinstance(result, dict) or not result.get('keyOfFile'):
        raise RuntimeError('Generation did not return a file key.')
    download = checked(session.get(BASE + '/price-list-configuration-filter/download-file',
                       params={'keyOfFile': result['keyOfFile'], 'format': 'csv',
                               'contentType': 'text/csv'}, timeout=timeout))
    if 'text/csv' not in download.headers.get('Content-Type', '').lower():
        raise RuntimeError('Download was not CSV; file was not saved.')
    if not download.content:
        raise RuntimeError('Download was empty.')
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open('xb') as file:
        file.write(download.content)
    print(f'Saved {output.resolve()} ({len(download.content):,} bytes)')


def read_csv(path):
    """Decode common Démos CSV encodings without silently losing characters."""
    raw = path.read_bytes()
    for encoding in ('utf-8-sig', 'cp1250'):
        try:
            text = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise RuntimeError(f'Cannot decode {path.name}.')
    try:
        dialect = csv.Sniffer().sniff(text[:65536], delimiters=';,\t')
    except csv.Error:
        dialect = csv.excel
    rows = list(csv.reader(io.StringIO(text, newline=''), dialect))
    rows = [row for row in rows if any(value.strip() for value in row)]
    if not rows or not rows[0] or len(set(rows[0])) != len(rows[0]):
        raise RuntimeError(f'Missing or duplicate CSV headers in {path.name}.')
    if 'Category' in rows[0]:
        raise RuntimeError('Source already contains a Category column.')
    if any(len(row) != len(rows[0]) for row in rows[1:]):
        raise RuntimeError(f'Inconsistent column counts in {path.name}.')
    return rows


def combine_csv(files, output):
    combined = []
    headers = None
    for category_id, path in files:
        rows = read_csv(path)
        if headers is None:
            headers = rows[0]
        elif rows[0] != headers:
            raise RuntimeError('Category CSV headers differ; stopped to prevent misaligned data.')
        combined.extend([[f'Category {category_id}', *row] for row in rows[1:]])
    rows = [['Category', *headers], *combined]
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open('x', encoding='utf-8-sig', newline='') as handle:
        csv.writer(handle).writerows(rows)
    return rows


def add_data_sheet(source, destination, rows):
    """Add one OOXML part, preserving existing worksheet/format/validation bytes."""
    ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    relns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    if len(rows) > 1048576 or max(map(len, rows)) > 16384:
        raise RuntimeError('Combined data exceeds Excel worksheet limits.')
    with ZipFile(source) as original:
        if any(n.startswith('_xmlsignatures/') for n in original.namelist()):
            raise RuntimeError('Workbook is digitally signed; adding a sheet would invalidate its signature.')
        workbook = original.read('xl/workbook.xml').decode('utf-8')
        root = ET.fromstring(workbook)
        sheets = root.find(f'{{{ns}}}sheets')
        if any(s.attrib['name'].casefold() == 'data' for s in sheets):
            raise RuntimeError('Workbook already has a Data sheet; choose a source without one.')
        sheet_id = max(int(s.attrib['sheetId']) for s in sheets) + 1
        rels = original.read('xl/_rels/workbook.xml.rels').decode('utf-8')
        used_ids = {r.attrib['Id'] for r in ET.fromstring(rels)}
        i = 1
        while f'rId{i}' in used_ids:
            i += 1
        rid = f'rId{i}'
        part = f'xl/worksheets/demos_data_{sheet_id}.xml'
        while part in original.namelist():
            sheet_id += 1
            part = f'xl/worksheets/demos_data_{sheet_id}.xml'
        # Existing sheet-scoped names and view indices must still refer to the same sheets.
        workbook = re.sub(r'localSheetId="(\d+)"', lambda m: f'localSheetId="{int(m[1]) + 1}"', workbook)
        workbook = re.sub(r'(activeTab|firstSheet)="(\d+)"', lambda m: f'{m[1]}="{int(m[2]) + 1}"', workbook)
        workbook = workbook.replace('<sheets>', f'<sheets><sheet name="Data" sheetId="{sheet_id}" r:id="{rid}"/>', 1)
        rels = rels.replace('</Relationships>', f'<Relationship Id="{rid}" Type="{relns}/worksheet" Target="{part[3:]}"/></Relationships>')
        types = original.read('[Content_Types].xml').decode('utf-8')
        types = types.replace('</Types>', f'<Override PartName="/{part}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
        replacements = {'xl/workbook.xml': workbook.encode(), 'xl/_rels/workbook.xml.rels': rels.encode(), '[Content_Types].xml': types.encode()}
        def column(index):
            name = ''
            while index:
                index, remainder = divmod(index - 1, 26)
                name = chr(65 + remainder) + name
            return name
        # Inline strings retain product codes/leading zeros and prevent formula injection.
        with destination.open('xb') as handle, ZipFile(handle, 'w', ZIP_DEFLATED) as updated:
            for item in original.infolist():
                updated.writestr(item, replacements.get(item.filename, original.read(item.filename)))
            with updated.open(part, 'w') as sheet:
                sheet.write(f'<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="{ns}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetData>'.encode())
                for number, row in enumerate(rows, 1):
                    cells = []
                    for col, value in enumerate(row, 1):
                        if len(value) > 32767 or re.search(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', value):
                            raise RuntimeError('CSV contains text Excel cannot store.')
                        cells.append(f'<c r="{column(col)}{number}" t="inlineStr"><is><t xml:space="preserve">{escape(value)}</t></is></c>')
                    sheet.write((f'<row r="{number}">' + ''.join(cells) + '</row>').encode('utf-8'))
                sheet.write(b'</sheetData></worksheet>')
    print(f'Saved workbook {destination.resolve()}')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--username', help='Otherwise prompted or read from DEMOS_USERNAME')
    parser.add_argument('--output', type=Path, help='Combined CSV destination (must not exist)')
    parser.add_argument('--workbook', type=Path, default=Path(__file__).resolve().parent.parent / 'calculation kitchen 260217.xlsm')
    parser.add_argument('--excel-output', type=Path, help='Updated workbook destination (must not exist)')
    parser.add_argument('--timeout', type=float, default=600)
    parser.add_argument('--alternative-units', action='store_true')
    args = parser.parse_args()
    if args.timeout <= 0:
        parser.error('Timeout must be positive.')
    if not args.workbook.is_file():
        parser.error(f'Workbook not found: {args.workbook}')
    stamp = datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%S%fZ')
    output = args.output or args.workbook.parent / f'Demos_categories_2_3_4_{stamp}.csv'
    excel_output = args.excel_output or args.workbook.with_name(f'{args.workbook.stem}_with_Data_{stamp}{args.workbook.suffix}')
    if output.exists() or excel_output.exists() or output.resolve() == excel_output.resolve():
        parser.error('Outputs must be distinct new files; existing files are never overwritten.')
    if excel_output.suffix.lower() != args.workbook.suffix.lower():
        parser.error('Excel output must keep the source workbook extension.')
    # Check the source before requesting exports.
    with ZipFile(args.workbook) as book:
        root = ET.fromstring(book.read('xl/workbook.xml'))
        if any(s.get('name', '').casefold() == 'data' for s in root.iter()):
            parser.error('Source workbook already has a Data sheet.')
    username = args.username or os.environ.get('DEMOS_USERNAME') or input('Démos username: ')
    password = getpass.getpass('Démos password: ')
    with tempfile.TemporaryDirectory(prefix='demos-export-') as folder, requests.Session() as session:
        session.headers['User-Agent'] = 'DemosCategoryExporter/2.0'
        print('Attempting login…', flush=True)
        login(session, username, password, args.timeout)
        print('Login confirmed.', flush=True)
        files = []
        for category_id in (2, 3, 4):
            path = Path(folder) / f'category_{category_id}.csv'
            export(session, category_id, path, args.timeout, args.alternative_units)
            files.append((category_id, path))
        rows = combine_csv(files, output)
        excel_output.parent.mkdir(parents=True, exist_ok=True)
        add_data_sheet(args.workbook, excel_output, rows)
        print(f'Combined {len(rows) - 1:,} rows into {output.resolve()}')


if __name__ == '__main__':
    try:
        main()
    except (requests.RequestException, RuntimeError, OSError, ValueError) as error:
        print(f'Error: {error}', file=sys.stderr)
        sys.exit(1)
