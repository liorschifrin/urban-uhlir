#!/usr/bin/env python3
"""Download configured Démos categories to one CSV; optionally fill an Excel template."""
import argparse
import csv
import io
import tempfile
import shutil
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZIP_DEFLATED
import os
import re
import sys
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urljoin, urlparse
import posixpath
from concurrent.futures import ThreadPoolExecutor

# Missing packages are reported by main(), so --help still works without them.
try:
    import requests
    from bs4 import BeautifulSoup
except ImportError:
    requests = None
    BeautifulSoup = None

# --------------------------- EDIT THESE SETTINGS ---------------------------
# Each pair contains a Démos category ID and the label written into the CSV.
CATEGORIES = [
    (2, 'Category 2'),
    (3, 'Category 3'),
    (4, 'Category 4'),
]
CATEGORY_COLUMN = 'Category'
DATA_SHEET = 'Data'
# Files are saved in the shell's current folder. {timestamp} prevents collisions.
CSV_FILENAME = 'Demos_combined_{timestamp}.csv'
EXCEL_FILENAME = '{workbook}_with_Data_{timestamp}{extension}'
NETWORK_TIMEOUT = 3600  # Seconds of inactivity, not a total run time limit.
# --------------------------------------------------------------------------

BASE = 'https://www.demos24plus.com'
CONFIG = BASE + '/price-list-configuration/'
PREFIX = 'price_list_config_form'


def checked(response):
    """Stop on an HTTP error; otherwise return the response for further reading."""
    response.raise_for_status()
    return response


def same_site(url):
    """Check the login destination before sending account credentials."""
    parsed = urlparse(url)
    if parsed.scheme != 'https' or parsed.netloc != 'www.demos24plus.com':
        raise RuntimeError('Unexpected form destination; credentials were not submitted.')
    return url


def configurator(session, timeout):
    """Read the export form and report whether category controls are accessible."""
    response = checked(session.get(CONFIG, timeout=timeout))
    soup = BeautifulSoup(response.text, 'html.parser')
    control = soup.find('input', attrs={'name': re.compile(
        r'^price_list_config_form\[categoriesIndexedById\]')})
    return response, soup, control is not None


def login(session, username, password, timeout):
    """Sign in using the website's form and verify access to category exports."""
    # First check whether this session already has access to the export form.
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
    # Identify the password and username fields in the returned login form.
    password_input = form.find('input', attrs={'name': 'front_login_form[password]'})
    if password_input is None:
        password_input = form.find('input', attrs={'type': 'password'})
    if password_input is None:
        raise RuntimeError('Login form found, but no password field was present.')
    if form.get('method', 'get').lower() != 'post':
        raise RuntimeError('Login form is not POST; stopped before submitting credentials.')

    # Keep hidden form fields (including security tokens), then add credentials.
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
    """Generate one category on Démos and save its CSV to a temporary file."""
    # Obtain a fresh security token for this category's export request.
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
    # Ask Démos to generate the selected category using the chosen export settings.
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
    # Download the generated file only after the server returns a file key.
    download = checked(session.get(BASE + '/price-list-configuration-filter/download-file',
                       params={'keyOfFile': result['keyOfFile'], 'format': 'csv',
                               'contentType': 'text/csv'}, timeout=timeout))
    if 'text/csv' not in download.headers.get('Content-Type', '').lower():
        raise RuntimeError('Download was not CSV; file was not saved.')
    if not download.content:
        raise RuntimeError('Download was empty.')
    # Keep each category in temporary storage until all downloads are validated.
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open('xb') as file:
        file.write(download.content)
    print(f'Downloaded category {category_id} ({len(download.content):,} bytes)', flush=True)


def read_csv(path):
    """Decode common Démos CSV encodings without silently losing characters."""
    # Prefer UTF-8; older Czech exports may use Windows-1250 instead.
    raw = path.read_bytes()
    for encoding in ('utf-8-sig', 'cp1250'):
        try:
            text = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise RuntimeError(f'Cannot decode {path.name}.')
    # Detect separators while letting the CSV reader handle quotes and newlines.
    try:
        dialect = csv.Sniffer().sniff(text[:65536], delimiters=';,\t')
    except csv.Error:
        dialect = csv.excel
    # Sniffer can miss escaped quotes in its sample. Démos uses standard
    # doubled quotes, including in product names containing commas.
    rows = list(csv.reader(io.StringIO(text, newline=''), dialect,
                           doublequote=True, strict=True))
    rows = [row for row in rows if any(value.strip() for value in row)]
    if not rows or not rows[0] or len(set(rows[0])) != len(rows[0]):
        raise RuntimeError(f'Missing or duplicate CSV headers in {path.name}.')
    # Reject malformed rows so values cannot slip into the wrong columns.
    if CATEGORY_COLUMN in rows[0]:
        raise RuntimeError('Source already contains a Category column.')
    if any(len(row) != len(rows[0]) for row in rows[1:]):
        raise RuntimeError(f'Inconsistent column counts in {path.name}.')
    return rows


def download_category(category_id, cookies, headers, folder, timeout, alternative):
    """Download one category with its own HTTP session, safe for concurrent use."""
    # Separate sessions avoid sharing mutable HTTP connection/cookie state.
    with requests.Session() as session:
        session.headers.update(headers)
        session.cookies.update(cookies)
        path = folder / f'category_{category_id}.csv'
        export(session, category_id, path, timeout, alternative)
        return path


def download_categories(username, password, folder, timeout, alternative):
    """Log in once, then download configured categories concurrently in list order."""
    # Reuse authenticated cookies, but never share a live Session across threads.
    with requests.Session() as session:
        session.headers['User-Agent'] = 'DemosCategoryExporter/3.0'
        print('Signing in...', flush=True)
        login(session, username, password, timeout)
        cookies = session.cookies.copy()
        headers = dict(session.headers)

    # All requests start together; collecting in list order keeps output predictable.
    print(f'Downloading {len(CATEGORIES)} categories concurrently...', flush=True)
    with ThreadPoolExecutor(max_workers=len(CATEGORIES)) as pool:
        jobs = [pool.submit(download_category, category_id, cookies, headers,
                            folder, timeout, alternative)
                for category_id, _ in CATEGORIES]
        return [(label, job.result()) for (_, label), job in zip(CATEGORIES, jobs)]


def combine_categories(files):
    """Validate matching CSV headers and prepend each category's configured label."""
    headers = None
    combined = []
    # Check each source's structure before adding its rows to the combined result.
    for label, path in files:
        rows = read_csv(path)
        if headers is None:
            headers = rows[0]
        elif rows[0] != headers:
            raise RuntimeError('Category CSV headers differ; no combined file was saved.')
        combined.extend([[label, *row] for row in rows[1:]])
    return [[CATEGORY_COLUMN, *headers], *combined]


def save_csv(rows, destination):
    """Save one combined UTF-8 CSV without overwriting an existing file."""
    # The UTF-8 marker helps Windows Excel recognize Czech characters correctly.
    destination.parent.mkdir(parents=True, exist_ok=True)
    with destination.open('x', encoding='utf-8-sig', newline='') as handle:
        csv.writer(handle).writerows(rows)


def excel_column(index):
    """Convert a one-based column number into an Excel letter, e.g. 28 -> AB."""
    name = ''
    while index:
        index, remainder = divmod(index - 1, 26)
        name = chr(65 + remainder) + name
    return name


def data_sheet_part(book):
    """Locate the existing Data worksheet inside an .xlsx or .xlsm archive."""
    ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    relns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    # Follow the workbook's relationship rather than guessing a sheet filename.
    root = ET.fromstring(book.read('xl/workbook.xml'))
    sheets = root.find(f'{{{ns}}}sheets')
    sheet = next((s for s in sheets if s.get('name', '').casefold() == DATA_SHEET.casefold()), None)
    if sheet is None:
        raise RuntimeError(f'Add a worksheet named "{DATA_SHEET}" with CSV headers in row 1 first.')
    rid = sheet.get(f'{{{relns}}}id')
    relationships = ET.fromstring(book.read('xl/_rels/workbook.xml.rels'))
    relationship = next(r for r in relationships if r.get('Id') == rid)
    if relationship.get('TargetMode') == 'External':
        raise RuntimeError('The Data worksheet must be inside the supplied workbook.')
    target = relationship.get('Target')
    return posixpath.normpath(target.lstrip('/') if target.startswith('/') else 'xl/' + target)


def template_headers(book, part):
    """Read Data's first-row headers and verify that the template has no data yet."""
    ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    root = ET.fromstring(book.read(part))
    # Excel can store text directly in a cell or in a shared strings lookup file.
    strings = []
    if 'xl/sharedStrings.xml' in book.namelist():
        shared = ET.fromstring(book.read('xl/sharedStrings.xml'))
        strings = [''.join(t.text or '' for t in item.iter(ns + 't')) for item in shared]
    values = {}
    for row in root.findall(f'{ns}sheetData/{ns}row'):
        for cell in row.findall(ns + 'c'):
            value = cell.find(ns + 'v')
            inline = cell.find(ns + 'is')
            formula = cell.find(ns + 'f')
            if formula is not None:
                raise RuntimeError('Data must be a headers-only template, without formulas.')
            if value is None and inline is None:
                continue  # Empty cells with formatting are fine.
            if row.get('r') != '1':
                raise RuntimeError('Data already contains values below its headers. Use the empty template.')
            text = value.text or '' if value is not None else ''.join(t.text or '' for t in inline.iter(ns + 't'))
            if cell.get('t') == 's':
                text = strings[int(text)]
            values[cell.get('r')] = text
    # Header positions matter: A1 must be the configured category column.
    headers = [values.get(f'{excel_column(i)}1', '') for i in range(1, len(values) + 1)]
    if not headers or any(not h for h in headers):
        raise RuntimeError('Data needs contiguous, nonempty headers starting at A1.')
    if root.find(ns + 'tableParts') is not None or root.find(ns + 'mergeCells') is not None:
        raise RuntimeError('Use ordinary unmerged cells on Data, rather than an Excel Table.')
    return headers


def fill_data_sheet(source, destination, rows):
    """Fill an existing headers-only Data tab in a new copy, preserving other parts.

    Only Data's cell area and dimension are updated. Existing headers, workbook
    names, macros, other sheets, formatting and validation are copied unchanged.
    Values are text, preserving product codes and leading zeros.
    """
    # Validate Excel limits and characters before creating the output file.
    if len(rows) > 1048576 or max(map(len, rows)) > 16384:
        raise RuntimeError('Combined data exceeds Excel worksheet limits.')
    for row in rows:
        for value in row:
            if len(value) > 32767 or re.search(r'[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]', value):
                raise RuntimeError('CSV contains text Excel cannot store.')

    with ZipFile(source) as original:
        part = data_sheet_part(original)
        if template_headers(original, part) != rows[0]:
            raise RuntimeError(f'{DATA_SHEET} headers must exactly match the combined CSV: {rows[0]}')
        xml = original.read(part).decode('utf-8')

        # Retain the original header XML, including its styles and text references.
        match = re.search(r'<sheetData(?:\s[^>]*)?>(.*?)</sheetData>', xml, re.S)
        if match is None:
            raise RuntimeError('Unsupported Data worksheet XML layout.')
        header = re.search(r'<row\b[^>]*\br="1"[^>]*>.*?</row>', match[1], re.S)
        if header is None:
            raise RuntimeError('Data is missing its header row.')
        cells_xml = [header[0]]
        for number, row in enumerate(rows[1:], 2):
            cells = [f'<c r="{excel_column(col)}{number}" t="inlineStr"><is><t xml:space="preserve">{escape(value)}</t></is></c>'
                     for col, value in enumerate(row, 1)]
            cells_xml.append(f'<row r="{number}">' + ''.join(cells) + '</row>')
        xml = xml[:match.start()] + '<sheetData>' + ''.join(cells_xml) + '</sheetData>' + xml[match.end():]
        xml = re.sub(r'<dimension\b[^>]*/>', f'<dimension ref="A1:{excel_column(len(rows[0]))}{len(rows)}"/>', xml, count=1)
        ET.fromstring(xml)  # Catch malformed XML before saving the copy.

        # Stage the archive first. A failed export must not leave a partial workbook.
        destination.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryFile() as staged:
            with ZipFile(staged, 'w', ZIP_DEFLATED) as updated:
                updated.comment = original.comment
                for item in original.infolist():
                    content = xml.encode('utf-8') if item.filename == part else original.read(item.filename)
                    updated.writestr(item, content)
            staged.seek(0)
            with destination.open('xb') as handle:
                shutil.copyfileobj(staged, handle)


def validate_workbook(path):
    """Check the optional Excel template before starting network downloads."""
    if not path.is_file() or path.suffix.lower() not in ('.xlsx', '.xlsm'):
        raise RuntimeError('Supply an existing .xlsx or .xlsm file with --excel.')
    with ZipFile(path) as book:
        if any(n.startswith('_xmlsignatures/') for n in book.namelist()):
            raise RuntimeError('A digitally signed workbook cannot be modified safely.')
        template_headers(book, data_sheet_part(book))


def parse_arguments():
    """Read shell options; no arguments means a combined CSV without Excel."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--excel', '--workbook', dest='excel', type=Path,
                        help='Optional .xlsx/.xlsm template with a headers-only Data tab')
    parser.add_argument('--timeout', type=float, default=NETWORK_TIMEOUT,
                        help=f'Network inactivity timeout in seconds (default {NETWORK_TIMEOUT})')
    parser.add_argument('--alternative-units', action='store_true',
                        help='Use alternative units instead of basic units')
    args = parser.parse_args()
    if args.timeout <= 0:
        parser.error('--timeout must be positive.')
    return args


def main():
    """Check setup, download concurrently, save CSV, and optionally fill Excel."""
    args = parse_arguments()

    # Report setup problems with an actionable command rather than a traceback.
    if requests is None or BeautifulSoup is None:
        requirements = Path(__file__).resolve().with_name('requirements.txt')
        raise RuntimeError('Missing requirements. Install them with:\n'
                           f'  "{sys.executable}" -m pip install -r "{requirements}"')
    username = os.environ.get('DEMOS_USERNAME')
    password = os.environ.get('DEMOS_PASSWORD')
    if not username or not password:
        raise RuntimeError('Set both DEMOS_USERNAME and DEMOS_PASSWORD in your shell. '
                           'See README.md for Windows PowerShell and macOS examples.')
    if not CATEGORIES or any(not isinstance(i, int) or i <= 0 or not isinstance(label, str) or not label
                             for i, label in CATEGORIES):
        raise RuntimeError('CATEGORIES must contain positive IDs and nonempty text labels.')
    if len({i for i, _ in CATEGORIES}) != len(CATEGORIES) or not CATEGORY_COLUMN:
        raise RuntimeError('Use unique IDs in CATEGORIES and a nonempty CATEGORY_COLUMN.')

    # Resolve output filenames from the settings at the top of this file.
    stamp = datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%S%fZ')
    csv_output = Path(CSV_FILENAME.format(timestamp=stamp))
    excel_output = None
    if args.excel:
        validate_workbook(args.excel)
        excel_output = Path(EXCEL_FILENAME.format(timestamp=stamp,
                            workbook=args.excel.stem, extension=args.excel.suffix))
        if excel_output.suffix.lower() != args.excel.suffix.lower():
            raise RuntimeError('EXCEL_FILENAME must keep the template extension.')
    for path in (csv_output, excel_output):
        if path and path.exists():
            raise RuntimeError(f'Output already exists: {path}. Change the filename setting.')
    if excel_output and csv_output.resolve() == excel_output.resolve():
        raise RuntimeError('CSV and Excel outputs must have different filenames.')

    # Individual category files exist only during this run and are cleaned up.
    with tempfile.TemporaryDirectory(prefix='demos-export-') as folder:
        files = download_categories(username, password, Path(folder), args.timeout, args.alternative_units)
        rows = combine_categories(files)
        save_csv(rows, csv_output)
        print(f'Saved {len(rows) - 1:,} rows: {csv_output.resolve()}', flush=True)

        # Excel is optional; the CSV is still available if template headers mismatch.
        if args.excel:
            fill_data_sheet(args.excel, excel_output, rows)
            print(f'Saved Excel copy: {excel_output.resolve()}', flush=True)


if __name__ == '__main__':
    try:
        main()
    except KeyboardInterrupt:
        print('Cancelled.', file=sys.stderr)
        sys.exit(130)
    except Exception as error:
        # Keep normal CLI failures readable; account credentials are never printed.
        print(f'Error: {error}', file=sys.stderr)
        sys.exit(1)
