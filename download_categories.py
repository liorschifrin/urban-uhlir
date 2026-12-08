#!/usr/bin/env python3
"""Sequential Démos exports with recursive subcategory fallback and saved reports."""
import argparse
import csv
import io
import re
import json
import os
import sys
import time
from datetime import datetime, timezone
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import urljoin, urlparse
from dotenv import load_dotenv

# Missing packages are reported by main(), so --help still works without them.
try:
    import requests
    from bs4 import BeautifulSoup
except ImportError:
    requests = None
    BeautifulSoup = None

# --------------------------- EDIT THESE SETTINGS ---------------------------
START_CATEGORIES = [(2, 'Category 2'), (3, 'Category 3'), (4, 'Category 4')]
CATEGORY_COLUMN = 'Category'
OUTPUT_FOLDER = 'Demos_recursive_{timestamp}'
COMBINED_FILENAME = 'combined.csv'
TIMEOUT = 600  # Network inactivity timeout; a server's own timeout may be shorter.
SLOW_FAILURE_SECONDS = 30
# Categories the server keeps refusing (HTTP 5xx, usually a 504 after ~30 s) are
# remembered in this file next to the run folders, and skipped straight to their
# subcategories. A success forgets them; after the retry period they are tried again.
TOO_BIG_FILENAME = 'known_too_big.json'
TOO_BIG_AFTER_FAILURES = 2   # Server failures in a row before a category is skipped.
TOO_BIG_RETRY_DAYS = 30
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
    """Generate one category on Démos and save its original CSV."""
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
    # Retain the original category CSV for inspection and the final merge.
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


class HtmlNode:
    """Store enough HTML structure to identify categories and their parents."""

    def __init__(self, tag, attrs=(), parent=None):
        self.tag = tag
        self.attrs = dict(attrs)
        self.parent = parent
        self.children = []
        self.text = ''

    def has_class(self, name):
        """Check a CSS class without assuming any particular class order."""
        return name in self.attrs.get('class', '').split()

    def walk(self):
        """Visit this node and all descendants in page order."""
        yield self
        for child in self.children:
            yield from child.walk()

    def content(self):
        """Collect readable category-label text from this subtree."""
        return self.text + ''.join(child.content() for child in self.children)


class CategoryParser(HTMLParser):
    """Build a small HTML tree using only Python's standard library."""
    VOID = {'input', 'img', 'br', 'hr', 'meta', 'link', 'source', 'wbr',
            'area', 'base', 'embed', 'param', 'track', 'col'}

    def __init__(self):
        super().__init__()
        self.root = HtmlNode('root')
        self.stack = [self.root]

    def handle_starttag(self, tag, attrs):
        """Attach an element to its parent; void tags do not open a new level."""
        node = HtmlNode(tag, attrs, self.stack[-1])
        self.stack[-1].children.append(node)
        if tag not in self.VOID:
            self.stack.append(node)

    def handle_startendtag(self, tag, attrs):
        """Handle self-closing markup without changing the open-element stack."""
        self.stack[-1].children.append(HtmlNode(tag, attrs, self.stack[-1]))

    def handle_endtag(self, tag):
        """Close the matching element, tolerating omitted HTML closing tags."""
        for index in range(len(self.stack) - 1, 0, -1):
            if self.stack[index].tag == tag:
                self.stack = self.stack[:index]
                break

    def handle_data(self, text):
        """Retain text for category labels."""
        self.stack[-1].text += text


def discover_categories(html):
    """Extract real direct-child relationships, including headings without inputs.

    Main heading IDs 2/3/4 sit beside their lists in the configurator HTML.
    This handles that structure explicitly instead of treating them as leaves.
    """
    parser = CategoryParser()
    parser.feed(html)
    nodes = [n for n in parser.root.walk()
             if n.has_class('js-price-list-category-item') and n.attrs.get('data-category-id')]
    records = []
    for node in nodes:
        category_id = int(node.attrs['data-category-id'])
        parent_id = None
        if node.tag == 'li':
            # Nested list items use the nearest ancestor category. Direct children
            # use their surrounding main-category container's heading instead.
            parent = node.parent
            while parent:
                if parent.has_class('js-price-list-category-item') and parent.attrs.get('data-category-id'):
                    parent_id = int(parent.attrs['data-category-id'])
                    break
                if parent.has_class('js-price-list-main-category'):
                    heading = next((n for n in parent.children
                                    if n.has_class('js-price-list-category-item')
                                    and n.attrs.get('data-category-id')), None)
                    if heading:
                        parent_id = int(heading.attrs['data-category-id'])
                    break
                parent = parent.parent
        label = next((n for n in node.walk() if n.has_class('js-price-list-category-name')), node)
        records.append({'id': category_id, 'name': ' '.join(label.content().split()),
                        'parentId': parent_id})
    return validate_tree(records)


def validate_tree(records):
    """Validate saved/live category maps so recursion cannot follow broken links."""
    tree = {}
    for record in records:
        category_id = record['id']
        if not isinstance(category_id, int) or category_id <= 0 or category_id in tree:
            raise RuntimeError('Category map has invalid or duplicate IDs.')
        tree[category_id] = {'id': category_id, 'name': record.get('name', ''),
                             'parentId': record.get('parentId'), 'childIds': []}
    # Rebuild direct children from parent links, never from guessed ID ranges.
    for category_id, node in tree.items():
        parent = node['parentId']
        if parent is not None:
            if parent not in tree:
                raise RuntimeError(f'Category {category_id} has an unknown parent.')
            tree[parent]['childIds'].append(category_id)
        seen = {category_id}
        while parent is not None:
            if parent in seen or parent not in tree:
                raise RuntimeError('Category map has a cycle or unknown parent.')
            seen.add(parent)
            parent = tree[parent]['parentId']
    for category_id, _ in START_CATEGORIES:
        if category_id not in tree or not tree[category_id]['childIds']:
            raise RuntimeError(f'Cannot find category {category_id} and its children in the category map.')
    return tree


def classify_failure(error):
    """Distinguish server export failures from login, rate-limit and local errors.

    Only server errors trigger smaller exports. Client connection/timeouts do not
    prove server rejection; login/rate-limit errors stop further requests.
    """
    response = getattr(error, 'response', None)
    status = getattr(response, 'status_code', None)
    if status in (401, 403, 429):
        return 'stop', status
    if status is not None and 500 <= status <= 599:
        return 'server', status
    # The existing exporter recognizes explicit export rejection in an HTTP-200 page.
    if str(error) == 'Server rejected the export-selection size.':
        return 'server', status
    if 'login' in str(error).lower() or 'token' in str(error).lower():
        return 'stop', status
    return 'other', status


def append_log(path, record):
    """Append and close each CSV log immediately so progress survives interruption."""
    with path.open('a', encoding='utf-8-sig', newline='') as handle:
        writer = csv.DictWriter(handle, fieldnames=list(record))
        if handle.tell() == 0:
            writer.writeheader()
        writer.writerow(record)


def combine_downloads(successes, destination):
    """Stream accepted CSVs into one file, retaining root-category labels and duplicates."""
    if not successes:
        return 0
    count = 0
    # Children replace failed parents; successful parents never also add children.
    with destination.open('x', encoding='utf-8-sig', newline='') as handle:
        writer = csv.writer(handle)
        for index, item in enumerate(successes):
            rows = read_csv(Path(item['file']))
            if index == 0:
                writer.writerow([CATEGORY_COLUMN, *rows[0]])
            for row in rows[1:]:
                writer.writerow([item['label'], *row])
                count += 1
    return count


def record_outcome(too_big, category_id, name, server_failed, when):
    """Count a category's server failures in a row; a success forgets it."""
    key = str(category_id)
    if server_failed:
        entry = too_big.setdefault(key, {'name': name, 'server_failures': 0})
        entry['server_failures'] += 1
        entry['last_failed_utc'] = when
    else:
        too_big.pop(key, None)


def is_too_big(too_big, category_id, now=None):
    """True if the category failed often enough, recently enough, to skip it."""
    entry = too_big.get(str(category_id))
    if not entry or entry['server_failures'] < TOO_BIG_AFTER_FAILURES:
        return False
    age = (now or datetime.now(timezone.utc)) - datetime.fromisoformat(entry['last_failed_utc'])
    return age.days < TOO_BIG_RETRY_DAYS


def load_too_big(root):
    """Read the known-too-big list, or learn it from earlier runs' reports on first use."""
    path = Path(root) / TOO_BIG_FILENAME
    if path.exists():
        try:
            known = json.loads(path.read_text(encoding='utf-8'))
            if isinstance(known, dict) and all(isinstance(entry, dict) for entry in known.values()):
                return known
        except (OSError, ValueError):
            pass   # A damaged file (e.g. cut short by a power loss): learn the list again below.
    too_big = {}
    # Run folder names start with a timestamp, so sorting replays them oldest first.
    for report_path in sorted(Path(root).glob(OUTPUT_FOLDER.format(timestamp='*') + '/report.json')):
        try:
            report = json.loads(report_path.read_text(encoding='utf-8'))
        except (OSError, ValueError):
            continue
        if not isinstance(report, dict):
            continue
        for attempt in report.get('failed_attempts', []):
            if attempt.get('outcome') == 'server_failure':
                record_outcome(too_big, attempt['category_id'], attempt.get('name', ''), True,
                               attempt['started_utc'])
        for success in report.get('successful_downloads', []):
            record_outcome(too_big, success['category_id'], '', False, None)
    return too_big


def save_too_big(root, too_big):
    """Replace the file in one step, so an interrupted save cannot leave half a file."""
    path = Path(root) / TOO_BIG_FILENAME
    staged = path.with_name(f'.{path.name}.{os.getpid()}.tmp')
    staged.write_text(json.dumps(too_big, ensure_ascii=False, indent=2), encoding='utf-8')
    os.replace(staged, path)


def download_tree(session, tree, folder, timeout, alternative=False, cancel=None, progress=None,
                  too_big=None, skip_too_big=True):
    """Try roots sequentially, recursively splitting server-failed categories.

    All successful original CSVs remain in downloads/. Attempts are logged as they
    finish. A final report and combined CSV are produced even after Ctrl+C, or
    after `cancel` (a threading.Event) is set; that takes effect between categories.
    progress(fraction, text), if given, gets an estimate: each root category is an
    equal share, and a failed category's share is split among its children.
    too_big, if given, is the known-too-big dict (see load_too_big); it is updated
    with this run's outcomes, and its categories are skipped unless skip_too_big is False.
    """
    downloads = folder / 'downloads'
    downloads.mkdir()
    successes, failures, fallback_branches, skipped = [], [], [], []
    expected_headers = None
    visited = set()
    stopped = False
    interrupted = False
    finished = 0.0

    def report_progress(text):
        if progress:
            progress(min(finished, 1.0), text)

    def visit(category_id, root_id, label, share):
        """Attempt this node once; only visit children when its server export fails."""
        nonlocal expected_headers, stopped, finished
        if stopped or category_id in visited:
            finished += share
            return
        if cancel is not None and cancel.is_set():
            raise KeyboardInterrupt
        visited.add(category_id)
        node = tree[category_id]
        path = downloads / f'category_{category_id}.csv'
        report_progress(f'Downloading {node["name"]}')
        started = time.perf_counter()
        record = {'category_id': category_id, 'root_id': root_id, 'name': node['name'],
                  'started_utc': datetime.now(timezone.utc).isoformat(),
                  'seconds': 0, 'outcome': '', 'http_status': '', 'error': '', 'file': ''}
        if too_big is not None and skip_too_big and node['childIds'] and is_too_big(too_big, category_id):
            failed = too_big[str(category_id)]['server_failures']
            record.update(outcome='skipped_too_big',
                          error=f'Server refused it in the last {failed} runs; using subcategories')
            append_log(folder / 'attempts.csv', record)
            skipped.append(category_id)
            fallback_branches.append(category_id)
            print(f'Category {category_id}: known to be too big, trying its children: {node["childIds"]}', flush=True)
            for child_id in node['childIds']:
                visit(child_id, root_id, label, share / len(node['childIds']))
            return
        try:
            export(session, category_id, path, timeout, alternative)
            # A downloaded CSV stays on disk even if its schema is incompatible.
            rows = read_csv(path)
            if expected_headers is not None and rows[0] != expected_headers:
                raise RuntimeError('CSV headers differ from previous downloads; file retained but excluded from combined CSV.')
            expected_headers = rows[0]
        except KeyboardInterrupt:
            # Keep the unfinished category visible in the report before finalizing.
            record.update(seconds=round(time.perf_counter() - started, 3),
                          outcome='interrupted', error='Cancelled by user')
            append_log(folder / 'attempts.csv', record)
            failures.append(dict(record))
            raise
        except Exception as error:
            kind, status = classify_failure(error)
            record.update(outcome=kind + '_failure', http_status=status or '', error=str(error))
            record['seconds'] = round(time.perf_counter() - started, 3)
            if path.exists():
                record['file'] = str(path)
            append_log(folder / 'attempts.csv', record)
            failures.append(dict(record))
            print(f'Category {category_id}: {record["outcome"]} after {record["seconds"]}s: {error}', flush=True)
            if too_big is not None and kind == 'server':
                record_outcome(too_big, category_id, node['name'], True, record['started_utc'])

            # Record only server failures lasting more than the configured threshold.
            if kind == 'server' and record['seconds'] > SLOW_FAILURE_SECONDS:
                append_log(folder / 'slow_server_failures.csv', record)
            if kind == 'stop':
                stopped = True
            elif kind == 'server' and node['childIds']:
                fallback_branches.append(category_id)
                print(f'Trying direct children of {category_id}: {node["childIds"]}', flush=True)
                for child_id in node['childIds']:
                    visit(child_id, root_id, label, share / len(node['childIds']))
                return
            finished += share
            return

        # Successful parents end their branch to avoid combining them with children.
        record.update(seconds=round(time.perf_counter() - started, 3), outcome='success', file=str(path))
        append_log(folder / 'attempts.csv', record)
        successes.append({'category_id': category_id, 'root_id': root_id, 'label': label, 'file': str(path)})
        if too_big is not None:
            record_outcome(too_big, category_id, node['name'], False, None)
        finished += share

    try:
        for root_id, label in START_CATEGORIES:
            visit(root_id, root_id, label, 1 / len(START_CATEGORIES))
    except KeyboardInterrupt:
        interrupted = True
        print('Interrupted; saving the completed downloads and report.', flush=True)
    finally:
        # Classify uncovered branches separately from parents recovered via children.
        unresolved = [r for r in failures if r['category_id'] not in fallback_branches]
        report = {'successful_downloads': successes, 'failed_attempts': failures,
                  'fallback_branches': fallback_branches, 'unresolved_failures': unresolved,
                  'skipped_as_too_big': skipped,
                  'stopped_for_login_or_rate_limit': stopped, 'interrupted': interrupted,
                  'categories_not_individually_attempted': [i for i in tree if i not in visited],
                  'coverage': 'not_verified',
                  'coverage_note': 'Child exports may omit products assigned only to a failed parent.',
                  'combined_rows': 0}
        # Save the failure report before merging so it survives any merge/disk error.
        report_path = folder / 'report.json'
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
        report_progress('Combining the downloaded files')
        report['combined_rows'] = combine_downloads(successes, folder / COMBINED_FILENAME)
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    return report


def run(username, password, timeout=TIMEOUT, alternative=False, category_map=None,
        output_root='.', cancel=None, progress=None, retry_too_big=False):
    """Sign in, read the hierarchy, download everything into a new run folder.

    Returns (folder, report). Used by main() and by the desktop app.
    """
    if requests is None or BeautifulSoup is None:
        raise RuntimeError(f'Missing requirements. Run:\n  "{sys.executable}" -m pip install "requests>=2.32,<3" "beautifulsoup4>=4.12,<5"')
    if not username or not password:
        raise RuntimeError('Set DEMOS_USERNAME and DEMOS_PASSWORD first (see README.md).')
    if not START_CATEGORIES or len({i for i, _ in START_CATEGORIES}) != len(START_CATEGORIES):
        raise RuntimeError('START_CATEGORIES must contain unique category IDs.')

    # Read fresh parent links after login, or explicitly use a supplied saved map.
    with requests.Session() as session:
        session.headers['User-Agent'] = 'DemosRecursiveExporter/1.0'
        print('Signing in...', flush=True)
        login(session, username, password, timeout)
        if category_map:
            tree = validate_tree(json.loads(Path(category_map).read_text(encoding='utf-8-sig')))
        else:
            response, _, logged_in = configurator(session, timeout)
            if not logged_in:
                raise RuntimeError('Login expired while reading categories.')
            tree = discover_categories(response.text)

        # A new run folder keeps all category files, the hierarchy snapshot and reports.
        stamp = datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%S%fZ')
        folder = (Path(output_root) / OUTPUT_FOLDER.format(timestamp=stamp)).resolve()
        folder.mkdir(parents=True, exist_ok=False)
        (folder / 'category_map.json').write_text(json.dumps(list(tree.values()), ensure_ascii=False, indent=2), encoding='utf-8')
        print(f'Saving this run to {folder}', flush=True)
        too_big = load_too_big(output_root)
        report = download_tree(session, tree, folder, timeout, alternative, cancel, progress,
                               too_big, skip_too_big=not retry_too_big)
        save_too_big(output_root, too_big)
        print(f'Finished: {len(report["successful_downloads"])} CSVs, {report["combined_rows"]:,} combined rows. See report.json.')
        if report['fallback_branches']:
            print('Coverage warning: subcategories may omit parent-only products. See fallback_branches in report.json.')
        if not report['successful_downloads']:
            print('No usable CSVs downloaded; no combined CSV was created.')
        return folder, report


def main():
    """Check setup, discover the hierarchy, and run the separate CSV downloader."""
    load_dotenv()
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--timeout', type=float, default=TIMEOUT, help='Network inactivity timeout in seconds')
    parser.add_argument('--alternative-units', action='store_true')
    parser.add_argument('--category-map', type=Path,
                        help='Optional saved category-map JSON instead of reading the live hierarchy')
    parser.add_argument('--retry-too-big', action='store_true',
                        help=f'Also try categories listed in {TOO_BIG_FILENAME} instead of skipping them')
    args = parser.parse_args()
    if args.timeout <= 0:
        parser.error('--timeout must be positive.')
    _, report = run(os.environ.get('DEMOS_USERNAME'), os.environ.get('DEMOS_PASSWORD'),
                    args.timeout, args.alternative_units, args.category_map,
                    retry_too_big=args.retry_too_big)
    return 2 if (report['failed_attempts'] or report['interrupted']) else 0


if __name__ == '__main__':
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print('Cancelled before exports started.', file=sys.stderr)
        sys.exit(130)
    except Exception as error:
        print(f'Error: {error}', file=sys.stderr)
        sys.exit(1)
