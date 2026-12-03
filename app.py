#!/usr/bin/env python3
"""Desktop app: download the Démos price list and build the product-search workbook.

Run with `python app.py`, or `python app.py --dev` for the developer tools
(all download runs, any CSV or template, VBA export, tests). Dev mode can also
be switched on from the View menu.
"""
from __future__ import annotations

import argparse
import json
import os
import queue
import shutil
import subprocess
import sys
import threading
import traceback
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

from dotenv import dotenv_values, set_key

import download_categories
import make_template
import update_workbook

APP_NAME = 'Démos katalog'
FROZEN = getattr(sys, 'frozen', False)  # True inside the packaged .app / .exe
SOURCE = Path(__file__).resolve().parent
BUNDLE = Path(getattr(sys, '_MEIPASS', SOURCE))
# The packaged app keeps downloads and workbooks in Documents; from source, in the repo.
DATA = Path.home() / 'Documents' / 'Urban Uhlir' if FROZEN else SOURCE
# Templates: excel/ in the repo. The packaged app copies the ones it ships with into
# Documents/Urban Uhlir/Templates, where users can open, copy and change them.
TEMPLATES = DATA / 'Templates' if FROZEN else SOURCE / 'excel'
BUNDLED_TEMPLATES = BUNDLE / 'excel'
DEFAULT_TEMPLATE_NAME = 'Example Search Enabled.xlsm'
SETTINGS_FILE = DATA / 'settings.json'
ENV_FILE = DATA / '.env'
RUN_PREFIX = 'Demos_recursive_'
RECENT_WORKBOOKS = 8


# ------------------------------- data helpers -------------------------------

@dataclass
class DownloadRun:
    folder: Path
    when: datetime         # local time
    csv: Path | None       # None when nothing usable was downloaded
    rows: int
    downloaded: int        # category CSVs that succeeded
    missing: int           # categories that failed with no successful subcategories
    interrupted: bool
    report: dict

    @property
    def problems(self):
        notes = []
        if self.interrupted:
            notes.append('the download was stopped before finishing')
        if self.missing:
            notes.append(f'{self.missing} categor{"y" if self.missing == 1 else "ies"} could not be downloaded')
        if self.csv is None:
            notes.append('no products were downloaded')
        return notes


def run_time(folder):
    """Read the UTC timestamp in a run folder's name, as local time."""
    stamp = folder.name[len(RUN_PREFIX):]
    for pattern in ('%Y%m%dT%H%M%S%fZ', '%Y%m%dT%H%M%SZ'):
        try:
            return datetime.strptime(stamp, pattern).replace(tzinfo=timezone.utc).astimezone()
        except ValueError:
            continue
    return datetime.fromtimestamp(folder.stat().st_mtime).astimezone()


def read_run(folder):
    """Summarize one download_categories.py run folder, or None if it has no report."""
    try:
        report = json.loads((folder / 'report.json').read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return None
    csv, rows = folder / download_categories.COMBINED_FILENAME, report.get('combined_rows', 0)
    # Older runs were re-read once with a CSV quoting fix; prefer that file.
    reparsed = folder / 'combined_reparsed.csv'
    if reparsed.exists():
        csv = reparsed
        try:
            rows = json.loads((folder / 'reparse_report.json').read_text(encoding='utf-8'))['combined_rows']
        except (OSError, ValueError, KeyError):
            pass
    return DownloadRun(folder=folder, when=run_time(folder), csv=csv if csv.exists() else None,
                       rows=rows, downloaded=len(report.get('successful_downloads', [])),
                       missing=len(report.get('unresolved_failures', [])),
                       interrupted=bool(report.get('interrupted')), report=report)


def find_runs(root=DATA):
    """All download runs under root, newest first."""
    runs = [read_run(f) for f in root.glob(RUN_PREFIX + '*') if f.is_dir()]
    return sorted((r for r in runs if r), key=lambda r: r.when, reverse=True)


def recent_workbooks(root=DATA, limit=RECENT_WORKBOOKS):
    folder = root / Path(update_workbook.OUTPUT_FILENAME).parent
    files = [p for p in folder.glob('*.xls[xm]') if not p.name.startswith('~$')]
    return sorted(files, key=lambda p: p.stat().st_mtime, reverse=True)[:limit]


def list_templates():
    """Template workbooks in the templates folder (not Excel's ~$ lock files)."""
    return sorted((p for p in TEMPLATES.glob('*.xls[xm]') if not p.name.startswith('~$')),
                  key=lambda p: p.name.casefold())


def install_templates():
    """Packaged app: copy shipped templates the user doesn't have yet. Never overwrites."""
    if TEMPLATES.resolve() == BUNDLED_TEMPLATES.resolve():
        return
    TEMPLATES.mkdir(parents=True, exist_ok=True)
    for template in BUNDLED_TEMPLATES.glob('*.xls[xm]'):
        if not (TEMPLATES / template.name).exists():
            shutil.copy2(template, TEMPLATES / template.name)


def load_settings():
    try:
        return json.loads(SETTINGS_FILE.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return {}


def save_settings(**changes):
    settings = {**load_settings(), **changes}
    try:
        SETTINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
        SETTINGS_FILE.write_text(json.dumps(settings, ensure_ascii=False, indent=2), encoding='utf-8')
    except OSError:
        pass  # Remembering the choice is a convenience only.


def template_status(path):
    """(ok, text) describing whether path can be used as a template."""
    if not path or not path.is_file():
        return False, 'No template selected' if not path else 'File not found'
    try:
        with update_workbook.ZipFile(path) as book:
            has_macros = 'xl/vbaProject.bin' in book.namelist()
        count = update_workbook.catalog_product_count(path)
    except Exception as error:
        return False, f'Cannot read workbook: {error}'
    if count > update_workbook.TEMPLATE_MAX_PRODUCTS:
        return False, (f'Has {count:,} products, so it looks like a filled workbook, not a template. '
                       'Developer mode → Reset sample data fixes it.')
    products = f'{count} sample products' if count else 'no sample products'
    return True, f'Ready: {products}' + (', macros included' if has_macros else ', but it has NO macros')


def safe_name(text):
    """A file name from user input: no folder separators or characters Windows forbids."""
    return ''.join(c for c in text.strip() if c not in '\\/:*?"<>|').strip(' .')


def read_login():
    """Username and password from .env, falling back to environment variables."""
    values = dotenv_values(ENV_FILE) if ENV_FILE.exists() else {}
    return (values.get('DEMOS_USERNAME') or os.environ.get('DEMOS_USERNAME') or '',
            values.get('DEMOS_PASSWORD') or os.environ.get('DEMOS_PASSWORD') or '')


def save_login(username, password):
    """Store the login in .env next to the data, readable only by this user."""
    ENV_FILE.parent.mkdir(parents=True, exist_ok=True)
    ENV_FILE.touch(exist_ok=True)
    set_key(ENV_FILE, 'DEMOS_USERNAME', username)
    set_key(ENV_FILE, 'DEMOS_PASSWORD', password)
    if os.name != 'nt':
        ENV_FILE.chmod(0o600)


def open_path(path):
    """Open a file or folder with its default app (Excel, Finder, Explorer)."""
    if sys.platform == 'darwin':
        subprocess.Popen(['open', str(path)])
    elif os.name == 'nt':
        os.startfile(path)  # noqa: S606 - opening the user's own file
    else:
        subprocess.Popen(['xdg-open', str(path)])


def reveal(path):
    """Show a file selected in Finder or Explorer."""
    if sys.platform == 'darwin':
        # macOS won't let a background helper bring Finder forward, so the window would
        # open behind this app: activate Finder explicitly once it has revealed the file.
        threading.Thread(target=lambda: (subprocess.run(['open', '-R', str(path)]),
                                         subprocess.run(['open', '-a', 'Finder'])), daemon=True).start()
    elif os.name == 'nt':
        subprocess.Popen(['explorer', '/select,', str(path)])
    else:
        open_path(path.parent)


def run_problems(run):
    """Short problem summary for tables: e.g. "stopped, 8 missing"."""
    parts = (['stopped'] if run.interrupted else []) + ([f'{run.missing} missing'] if run.missing else [])
    return ', '.join(parts) if run.csv else 'no products'


def friendly_time(when):
    return when.strftime('%d %b %Y, %H:%M')


class QueueWriter:
    """Stands in for sys.stdout so the scripts' print() output reaches the log panel."""

    def __init__(self, messages, original):
        self.messages, self.original = messages, original

    def write(self, text):
        if text:
            self.messages.put(('log', text))
            if self.original:
                self.original.write(text)

    def flush(self):
        if self.original:
            self.original.flush()


# ----------------------------------- GUI ------------------------------------

class Tooltip:
    """A small explanation that appears after hovering over a widget for half a second."""

    def __init__(self, widget, text, delay=500):
        self.widget, self.text, self.delay = widget, text, delay
        self.window = self.pending = None
        widget.bind('<Enter>', self.schedule, add='+')
        widget.bind('<Leave>', self.hide, add='+')
        widget.bind('<ButtonPress>', self.hide, add='+')

    def schedule(self, _=None):
        self.hide()
        self.pending = self.widget.after(self.delay, self.show)

    def show(self):
        self.pending = None
        x = self.widget.winfo_rootx() + 12
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        self.window = tk.Toplevel(self.widget)
        self.window.wm_overrideredirect(True)
        tk.Label(self.window, text=self.text, justify='left', wraplength=320, padx=8, pady=5,
                 background='#ffffe0', foreground='black', relief='solid', borderwidth=1).pack()
        # Buttons on the right of the window: end the tip at the button's right edge.
        self.window.update_idletasks()
        right = self.widget.winfo_rootx() + self.widget.winfo_width()
        x = max(4, min(x, right - self.window.winfo_reqwidth()))
        self.window.wm_geometry(f'+{x}+{y}')

    def hide(self, _=None):
        if self.pending:
            self.widget.after_cancel(self.pending)
            self.pending = None
        if self.window:
            self.window.destroy()
            self.window = None


def tip(widget, text):
    Tooltip(widget, text)
    return widget


class LoginDialog(tk.Toplevel):
    def __init__(self, parent, username=''):
        super().__init__(parent)
        self.title('Démos login')
        self.resizable(False, False)
        self.transient(parent)
        self.result = None
        frame = ttk.Frame(self, padding=16)
        frame.grid(sticky='nsew')
        ttk.Label(frame, text='Your demos24plus.com login. It is saved on this computer only.',
                  wraplength=320).grid(row=0, column=0, columnspan=2, sticky='w', pady=(0, 12))
        self.username = tk.StringVar(value=username)
        self.password = tk.StringVar()
        ttk.Label(frame, text='Username').grid(row=1, column=0, sticky='w', pady=4)
        user_entry = ttk.Entry(frame, textvariable=self.username, width=30)
        user_entry.grid(row=1, column=1, pady=4)
        ttk.Label(frame, text='Password').grid(row=2, column=0, sticky='w', pady=4)
        password_entry = ttk.Entry(frame, textvariable=self.password, show='•', width=30)
        password_entry.grid(row=2, column=1, pady=4)
        buttons = ttk.Frame(frame)
        buttons.grid(row=3, column=0, columnspan=2, sticky='e', pady=(12, 0))
        ttk.Button(buttons, text='Cancel', command=self.destroy).pack(side='right')
        ttk.Button(buttons, text='Save', command=self.save, default='active').pack(side='right', padx=(0, 8))
        self.bind('<Return>', lambda _: self.save())
        self.bind('<Escape>', lambda _: self.destroy())
        (password_entry if username else user_entry).focus_set()
        self.wait_visibility()
        self.grab_set()

    def save(self):
        if self.username.get().strip() and self.password.get():
            self.result = (self.username.get().strip(), self.password.get())
            self.destroy()


class App(ttk.Frame):
    def __init__(self, root, dev=False):
        super().__init__(root, padding=12)
        self.root = root
        self.messages = queue.Queue()
        self.busy = False
        self.started_at = None
        self.task = None            # Identifies the running task; results of an abandoned one are ignored.
        self.cancel = threading.Event()
        install_templates()
        names = [p.name for p in list_templates()]
        remembered = load_settings().get('template')
        self.template_name = (remembered if remembered in names else
                              DEFAULT_TEMPLATE_NAME if DEFAULT_TEMPLATE_NAME in names else
                              names[0] if names else None)
        self.source_csv = None      # dev mode: a CSV picked by hand instead of a run
        self.last_workbook = None
        self.runs = []
        self.dev = tk.BooleanVar(value=dev)
        self.show_log = tk.BooleanVar(value=dev)
        self.alternative_units = tk.BooleanVar(value=False)
        self.timeout = tk.StringVar(value=str(download_categories.TIMEOUT))
        self.reuse_map = tk.BooleanVar(value=False)
        self.retry_too_big = tk.BooleanVar(value=False)

        root.title(APP_NAME)
        root.minsize(720, 0)
        # The packaged Windows app has no console: sys.__stdout__ and __stderr__ are None there.
        sys.stdout = QueueWriter(self.messages, sys.__stdout__)
        sys.stderr = QueueWriter(self.messages, sys.__stderr__)
        self.grid(sticky='nsew')
        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)
        self.build_menu()
        self.build_download()
        self.build_template()
        self.build_workbook()
        self.build_dev()
        self.build_log()
        self.build_progress()
        self.apply_mode()
        self.refresh()
        self.after(100, self.pump)
        self.after(1000, self.tick)

    # ---- layout ----

    def build_menu(self):
        menu = tk.Menu(self.root)
        view = tk.Menu(menu, tearoff=False)
        view.add_checkbutton(label='Developer mode', variable=self.dev, command=self.apply_mode)
        view.add_checkbutton(label='Show details log', variable=self.show_log, command=self.apply_mode)
        view.add_separator()
        view.add_command(label='Refresh', command=self.refresh, accelerator='F5')
        view.add_command(label='Open data folder', command=lambda: open_path(DATA))
        menu.add_cascade(label='View', menu=view)
        account = tk.Menu(menu, tearoff=False)
        account.add_command(label='Change Démos login…', command=self.ask_login)
        menu.add_cascade(label='Account', menu=account)
        self.root.config(menu=menu)
        self.root.bind('<F5>', lambda _: self.refresh())

    def section(self, row, title):
        frame = ttk.LabelFrame(self, text=title, padding=10)
        frame.grid(row=row, column=0, sticky='ew', pady=(0, 10))
        frame.columnconfigure(0, weight=1)
        return frame

    def build_download(self):
        frame = self.section(0, '1. Price list from Démos')
        self.download_info = ttk.Label(frame, text='', justify='left')
        self.download_info.grid(row=0, column=0, sticky='w')
        self.download_warning = ttk.Label(frame, text='', foreground='#b35c00', justify='left')
        self.download_warning.grid(row=1, column=0, sticky='w')
        self.login_info = ttk.Label(frame, text='', foreground='gray')
        self.login_info.grid(row=2, column=0, sticky='w', pady=(4, 0))
        buttons = ttk.Frame(frame)
        buttons.grid(row=0, column=1, rowspan=3, sticky='ne')
        self.download_button = tip(ttk.Button(buttons, text='Download new price list', command=self.download),
                                   'Signs in to demos24plus.com and downloads the whole price list again. '
                                   'Takes several minutes; the result is kept next to earlier downloads.')
        self.download_button.pack(fill='x')
        self.cancel_button = tip(ttk.Button(buttons, text='Stop download', command=self.stop_download),
                                 'Stops after the category being downloaded now finishes. '
                                 'Everything downloaded so far is kept.')
        self.cancel_button.pack(fill='x', pady=(4, 0))
        self.download_folder_button = tip(ttk.Button(buttons, text='Show files', command=self.show_run_folder),
                                          "Opens the download's folder: the combined CSV, each category's "
                                          'CSV, and report.json with any failures.')
        self.download_folder_button.pack(fill='x', pady=(4, 0))

    def build_template(self):
        frame = self.section(1, '2. Excel template')
        row = ttk.Frame(frame)
        row.grid(row=0, column=0, sticky='ew')
        row.columnconfigure(1, weight=1)
        ttk.Label(row, text='Template').grid(row=0, column=0, padx=(0, 8))
        self.template_box = tip(ttk.Combobox(row, state='readonly'),
                                'The workbook that "Create workbook" copies. Each template has a few sample '
                                'products so its search macro can be tried; they are replaced by the real '
                                'price list in the copy.')
        self.template_box.grid(row=0, column=1, sticky='ew')
        self.template_box.bind('<<ComboboxSelected>>', lambda _: self.select_template(self.template_box.get()))
        self.template_info = ttk.Label(frame, text='', justify='left', wraplength=480, foreground='gray')
        self.template_info.grid(row=1, column=0, sticky='w', pady=(6, 0))
        self.template_state = ttk.Label(frame, text='', justify='left', wraplength=480)
        self.template_state.grid(row=2, column=0, sticky='w')
        buttons = ttk.Frame(frame)
        buttons.grid(row=0, column=1, rowspan=3, sticky='ne', padx=(12, 0))
        tip(ttk.Button(buttons, text='Open template', command=lambda: self.template and open_path(self.template)),
            'Opens the template in Excel, e.g. to try the search macro on the sample products or to '
            'change macros and formulas. Changes you save apply to every workbook created from it.'
            ).pack(fill='x')
        tip(ttk.Button(buttons, text='New copy…', command=self.copy_template),
            'Makes a copy of the selected template under a new name, so you can change the copy '
            'without affecting the original.').pack(fill='x', pady=(4, 0))
        tip(ttk.Button(buttons, text='Show in folder', command=lambda: self.template and reveal(self.template)),
            'Shows the template file in Finder / Explorer. Workbooks you put in that folder appear '
            'in the Template list.').pack(fill='x', pady=(4, 0))

    def build_workbook(self):
        frame = self.section(2, '3. Workbook with products')
        self.build_info = ttk.Label(frame, text='', justify='left')
        self.build_info.grid(row=0, column=0, sticky='w')
        buttons = ttk.Frame(frame)
        buttons.grid(row=0, column=1, sticky='ne')
        self.build_button = tip(ttk.Button(buttons, text='Create workbook', command=self.build),
                                'Makes a new copy of the template with the downloaded products in the '
                                'produkty tab. The template itself is not changed.')
        self.build_button.pack(fill='x')
        # Developer mode: pick which download (or CSV file) the workbook is built from.
        self.source_row = row = ttk.Frame(frame)
        row.grid(row=1, column=0, columnspan=2, sticky='ew', pady=(8, 0))
        row.columnconfigure(1, weight=1)
        ttk.Label(row, text='Build from').grid(row=0, column=0, padx=(0, 8))
        self.source_box = tip(ttk.Combobox(row, state='readonly'),
                              'Which download the workbook is built from. "Newest finished download" '
                              'skips downloads that were stopped. "Use CSV file…" under Developer tools '
                              'adds any CSV here.')
        self.source_box.grid(row=0, column=1, sticky='ew')
        self.source_box.bind('<<ComboboxSelected>>', lambda _: self.choose_source(self.source_box.current()))
        self.source_options = []
        self.recent = ttk.Treeview(frame, columns=('created',), height=4, selectmode='browse')
        self.recent.heading('#0', text='Recent workbooks (double-click to open)')
        self.recent.heading('created', text='Created')
        self.recent.column('created', width=150, stretch=False)
        self.recent.grid(row=2, column=0, columnspan=2, sticky='ew', pady=(8, 0))
        self.recent.bind('<Double-1>', lambda _: self.open_selected_workbook())
        row = ttk.Frame(frame)
        row.grid(row=3, column=0, columnspan=2, sticky='e', pady=(4, 0))
        tip(ttk.Button(row, text='Open', command=self.open_selected_workbook),
            'Opens the selected workbook in Excel.').pack(side='left')
        tip(ttk.Button(row, text='Show in folder', command=lambda: self.selected_workbook() and
                       reveal(self.selected_workbook())),
            'Shows the selected workbook in Finder / Explorer, e.g. to send it to someone.').pack(side='left', padx=(4, 0))

    def build_dev(self):
        self.dev_frame = frame = self.section(3, 'Developer tools')
        frame.columnconfigure(0, weight=1)
        self.run_table = ttk.Treeview(frame, columns=('rows', 'csvs', 'missing', 'file'), height=5,
                                      selectmode='browse')
        for column, title, width in (('#0', 'Download run', 160), ('rows', 'Rows', 80),
                                     ('csvs', 'CSVs', 50), ('missing', 'Problems', 110), ('file', 'CSV used', 170)):
            self.run_table.heading(column, text=title)
            self.run_table.column(column, width=width, stretch=column == 'file')
        self.run_table.grid(row=0, column=0, columnspan=2, sticky='ew')
        tip(self.run_table, 'Every download run, newest first. Select one to create the workbook from it; '
                            'double-click to open its folder. "Missing" = categories that failed.')
        self.run_table.bind('<<TreeviewSelect>>', lambda _: self.table_selected())
        self.run_table.bind('<Double-1>', lambda _: self.selected_run() and open_path(self.selected_run().folder))
        options = ttk.Frame(frame)
        options.grid(row=1, column=0, sticky='w', pady=(8, 0))
        timeout_tip = ('Seconds without any network activity before a download attempt gives up. '
                       'The Démos server often cuts off large exports after about 30 s on its own.')
        tip(ttk.Label(options, text='Timeout (s)'), timeout_tip).pack(side='left')
        tip(ttk.Spinbox(options, from_=30, to=3600, increment=30, width=6, textvariable=self.timeout),
            timeout_tip).pack(side='left', padx=(4, 12))
        tip(ttk.Checkbutton(options, text='Alternative units', variable=self.alternative_units),
            "Ask Démos for prices in alternative units instead of basic units (the site's option).").pack(side='left')
        tip(ttk.Checkbutton(options, text="Reuse selected run's category map", variable=self.reuse_map),
            'Skip reading the category tree from the website and use the one saved with the '
            'selected download run. Faster, but may be out of date.').pack(side='left', padx=(12, 0))
        tip(ttk.Checkbutton(options, text='Retry too-big categories', variable=self.retry_too_big),
            f'Normally categories the server refused in {download_categories.TOO_BIG_AFTER_FAILURES} '
            f'runs in a row are skipped for {download_categories.TOO_BIG_RETRY_DAYS} days and their '
            'subcategories downloaded instead (see known_too_big.json). Tick to try them again now.'
            ).pack(side='left', padx=(12, 0))
        tools = ttk.Frame(frame)
        tools.grid(row=2, column=0, columnspan=2, sticky='w', pady=(8, 0))
        for text, command, explanation in (
                ('Use CSV file…', self.choose_csv, 'Build from any combined CSV instead of a download run.'),
                ('Open report', self.open_report,
                 "Opens the selected run's report.json: successes, failures and coverage warnings."),
                ('Add template from workbook…', self.add_template,
                 'Turns a copy of any workbook (e.g. a filled one) into a new template: its products are '
                 'replaced by the sample products.'),
                ('Reset sample data', self.reset_sample_data,
                 "Replaces the selected template's products with the standard sample products, e.g. after "
                 'real data was saved into it by mistake.'),
                ('Export VBA', self.export_vba,
                 "Writes the selected template's macros to vba/<template name>/ as text. Do this after "
                 'changing macros in Excel, then commit both.'),
                ('Run tests', self.run_tests, 'Runs the offline tests; output appears in the log.')):
            button = tip(ttk.Button(tools, text=text, command=command), explanation)
            button.pack(side='left', padx=(0, 4))
            if FROZEN and text in ('Export VBA', 'Run tests'):
                button.state(['disabled'])  # These work on the source repo only.

    def build_progress(self):
        """Bottom bar, shown only while a task runs: progress, percent, elapsed time, status."""
        self.progress_frame = frame = ttk.Frame(self)
        frame.grid(row=9, column=0, sticky='ew', pady=(8, 0))
        frame.columnconfigure(0, weight=1)
        self.progress = ttk.Progressbar(frame, mode='determinate', maximum=100)
        self.progress.grid(row=0, column=0, sticky='ew')
        self.progress_text = ttk.Label(frame, text='', width=16, anchor='e')
        self.progress_text.grid(row=0, column=1, sticky='e', padx=(8, 0))
        self.status = ttk.Label(self, text='', foreground='gray')
        self.status.grid(row=10, column=0, sticky='ew', pady=(4, 0))
        self.percent = None
        frame.grid_remove()

    def set_progress(self, fraction, text=None):
        """Called on the GUI thread with a 0..1 estimate, or None when unknown."""
        self.percent = None if fraction is None else max(0, min(100, round(fraction * 100)))
        self.progress['value'] = self.percent or 0
        if text:
            self.status.config(text=text + '…')
        self.tick(reschedule=False)

    def tick(self, reschedule=True):
        """Update the elapsed-time counter once a second while busy."""
        if self.busy and self.started_at:
            seconds = int(datetime.now().timestamp() - self.started_at)
            elapsed = (f'{seconds // 3600}:{seconds // 60 % 60:02d}:{seconds % 60:02d}' if seconds >= 3600
                       else f'{seconds // 60}:{seconds % 60:02d}')
            percent = f'{self.percent}%  ·  ' if self.percent is not None else ''
            self.progress_text.config(text=f'{percent}{elapsed}')
        if reschedule:
            self.after(1000, self.tick)

    def build_log(self):
        self.log_frame = frame = ttk.Frame(self)
        frame.grid(row=4, column=0, sticky='nsew')
        self.rowconfigure(4, weight=1)
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)
        self.log = tk.Text(frame, height=10, wrap='word', state='disabled',
                           font=('Menlo' if sys.platform == 'darwin' else 'Consolas', 10))
        scroll = ttk.Scrollbar(frame, command=self.log.yview)
        self.log.configure(yscrollcommand=scroll.set)
        self.log.grid(row=0, column=0, sticky='nsew')
        scroll.grid(row=0, column=1, sticky='ns')

    def apply_mode(self):
        dev = self.dev.get()
        (self.dev_frame.grid if dev else self.dev_frame.grid_remove)()
        (self.source_row.grid if dev else self.source_row.grid_remove)()
        (self.log_frame.grid if self.show_log.get() or dev else self.log_frame.grid_remove)()
        if not dev:
            self.source_csv = None
        self.root.title(APP_NAME + (' (developer mode)' if dev else ''))
        self.refresh()
        self.root.geometry('')  # Resize the window to fit the sections now shown.

    # ---- state ----

    def selected_run(self):
        if self.dev.get():
            selection = self.run_table.selection()
            if selection:
                return self.runs[int(selection[0])]
        return self.latest_usable()

    def latest_usable(self):
        """The newest download that finished with products; a stopped one is only used if
        nothing else has products. A newer stopped or failed attempt never hides it."""
        usable = [run for run in self.runs if run.csv]
        return next((run for run in usable if not run.interrupted), usable[0] if usable else None)

    @property
    def template(self):
        return TEMPLATES / self.template_name if self.template_name else None

    def select_template(self, name):
        self.template_name = name
        save_settings(template=name)
        self.refresh()

    def selected_workbook(self):
        selection = self.recent.selection()
        return Path(selection[0]) if selection else self.last_workbook

    def source(self):
        """(csv path, description) that "Create workbook" will use."""
        if self.source_csv:
            return self.source_csv, f'{self.source_csv.name} (chosen file)'
        run = self.selected_run()
        if run and run.csv:
            return run.csv, f'the download from {friendly_time(run.when)}'
        return None, ''

    def refresh(self):
        self.runs = find_runs(DATA)
        latest = self.latest_usable()
        if latest:
            self.download_info.config(text=f'Latest download: {friendly_time(latest.when)}  ·  '
                                           f'{latest.rows:,} rows from {latest.downloaded} category files')
            problems = latest.problems
            notes = [('⚠ ' + '; '.join(problems).capitalize() + '. The workbook may be missing products.')
                     if problems else '']
            newer = [run for run in self.runs if run.when > latest.when]
            if newer:
                notes.append(f'A newer download ({friendly_time(newer[0].when)}) is not used: '
                             f'{newer[0].problems[0] if newer[0].problems else "it is incomplete"}.')
            self.download_warning.config(text='\n'.join(n for n in notes if n))
        else:
            self.download_info.config(text='Nothing downloaded yet.' if not self.runs
                                      else 'No download has products yet.')
            self.download_warning.config(text='')
        username, password = read_login()
        self.login_info.config(text=f'Démos login: {username}' if username and password
                               else 'Démos login: not set (you will be asked when downloading)')

        selected = self.run_table.selection()
        self.run_table.delete(*self.run_table.get_children())
        for index, run in enumerate(self.runs):
            self.run_table.insert('', 'end', iid=str(index), text=friendly_time(run.when),
                                  values=(f'{run.rows:,}', run.downloaded, run_problems(run),
                                          run.csv.name if run.csv else '(none)'))
        if selected and self.run_table.exists(selected[0]):
            self.run_table.selection_set(selected)

        names = [p.name for p in list_templates()]
        if self.template_name not in names:
            self.template_name = names[0] if names else None
        self.template_box['values'] = names
        self.template_box.set(self.template_name or '')
        if self.template and self.template.exists():
            modified = datetime.fromtimestamp(self.template.stat().st_mtime).strftime('%d %b %Y, %H:%M')
            where = self.template.parent
            try:
                where = where.relative_to(SOURCE)  # e.g. "excel" when running from the repo
            except ValueError:
                pass
            self.template_info.config(text=f'Folder: {where}  ·  changed {modified}')
        else:
            self.template_info.config(text=f'No templates in {TEMPLATES}')
        ok, text = template_status(self.template)
        self.template_state.config(text=('✓ ' if ok else '✗ ') + text, foreground='#2e7d32' if ok else '#c62828')

        self.recent.delete(*self.recent.get_children())
        for path in recent_workbooks(DATA):
            when = datetime.fromtimestamp(path.stat().st_mtime).strftime('%d %b %Y, %H:%M')
            self.recent.insert('', 'end', iid=str(path), text=path.name, values=(when,))
        self.update_build_info()
        self.update_buttons()

    def table_selected(self):
        self.source_csv = None
        self.update_build_info()

    def choose_source(self, index):
        """Developer mode: the "Build from" dropdown changed."""
        kind, value = self.source_options[index]
        if kind == 'latest':
            self.source_csv = None
            self.run_table.selection_remove(self.run_table.selection())
        elif kind == 'run':
            self.run_table.selection_set(str(value))  # Runs table_selected via the select event.
        self.update_build_info()

    def update_source_box(self):
        """List the choices for "Build from" and show the current one."""
        latest = self.latest_usable()
        options = [('latest', None, 'Newest finished download' +
                    (f' ({friendly_time(latest.when)})' if latest else ' (none yet)'))]
        options += [('run', index, f'{friendly_time(run.when)}  ·  {run.rows:,} rows' +
                     (f'  ·  {run_problems(run)}' if run_problems(run) else ''))
                    for index, run in enumerate(self.runs) if run.csv]
        if self.source_csv:
            options.append(('file', self.source_csv, f'File: {self.source_csv}'))
        self.source_options = [(kind, value) for kind, value, _ in options]
        self.source_box['values'] = [label for _, _, label in options]
        selection = self.run_table.selection()
        if self.source_csv:
            current = len(options) - 1
        elif selection:
            current = next((i for i, (kind, value) in enumerate(self.source_options)
                            if kind == 'run' and value == int(selection[0])), 0)
        else:
            current = 0
        self.source_box.current(current)

    def update_build_info(self):
        self.update_source_box()
        csv, description = self.source()
        self.build_info.config(text=f'Fills the template with {description}.' if csv
                               else 'Download a price list first.')
        self.update_buttons()

    def update_buttons(self):
        csv, _ = self.source()
        ready = not self.busy
        self.download_button.state(['!disabled'] if ready else ['disabled'])
        self.cancel_button.state(['!disabled'] if self.busy == 'download' else ['disabled'])
        self.download_folder_button.state(['!disabled'] if self.runs else ['disabled'])
        self.build_button.state(['!disabled'] if ready and csv and template_status(self.template)[0]
                                else ['disabled'])
        (self.progress_frame.grid if self.busy else self.progress_frame.grid_remove)()

    # ---- background tasks ----

    def start(self, kind, label, work, done=None):
        """Run work() on a worker thread; done(result) runs back on the GUI thread."""
        if self.busy:
            return
        self.busy = kind
        self.task = task = object()
        self.started_at = datetime.now().timestamp()
        self.status.config(text=label + '…')
        self.set_progress(0 if kind in ('download', 'build') else None)
        self.write_log(f'\n=== {label} ({datetime.now():%H:%M:%S}) ===\n')
        self.update_buttons()

        def worker():
            try:
                self.messages.put(('done', (task, done, work(), None)))
            except BaseException as error:  # KeyboardInterrupt included: report it, keep the app alive
                traceback.print_exc(file=sys.stdout)
                self.messages.put(('done', (task, done, None, error)))

        threading.Thread(target=worker, daemon=True).start()

    def pump(self):
        """Move worker output into the GUI (tkinter may only be touched from this thread)."""
        try:
            while True:
                kind, payload = self.messages.get_nowait()
                if kind == 'log':
                    self.write_log(payload)
                elif kind == 'progress':
                    if self.busy:
                        self.set_progress(*payload)
                elif kind == 'done':
                    task, done, result, error = payload
                    if task is not self.task:
                        # A stopped download finishing its last request: just show its saved files.
                        self.write_log('Stopped download has finished; its partial results are saved.\n')
                        self.refresh()
                        continue
                    self.task = None
                    self.busy = False
                    self.status.config(text='Failed: ' + str(error) if error else 'Done.')
                    if error:
                        messagebox.showerror(APP_NAME, str(error) or type(error).__name__, parent=self.root)
                    elif done:
                        done(result)
                    self.refresh()
        except queue.Empty:
            pass
        self.after(100, self.pump)

    def report_progress(self, fraction, text=None):
        """Thread-safe progress callback for the scripts."""
        self.messages.put(('progress', (fraction, text)))

    def write_log(self, text):
        self.log.configure(state='normal')
        self.log.insert('end', text)
        self.log.see('end')
        self.log.configure(state='disabled')

    # ---- actions ----

    def ask_login(self):
        dialog = LoginDialog(self.root, read_login()[0])
        self.root.wait_window(dialog)
        if dialog.result:
            save_login(*dialog.result)
            self.refresh()
        return dialog.result

    def download(self):
        username, password = read_login()
        if not (username and password):
            if not self.ask_login():
                return
            username, password = read_login()
        try:
            timeout = float(self.timeout.get())
        except ValueError:
            timeout = download_categories.TIMEOUT
        category_map = None
        if self.dev.get() and self.reuse_map.get() and self.selected_run():
            category_map = self.selected_run().folder / 'category_map.json'
        alternative = self.dev.get() and self.alternative_units.get()
        retry_too_big = self.dev.get() and self.retry_too_big.get()
        self.cancel = cancel = threading.Event()  # One per download, so a stopped one stays stopped.

        def work():
            DATA.mkdir(parents=True, exist_ok=True)
            return download_categories.run(username, password, timeout, alternative, category_map,
                                           output_root=DATA, cancel=cancel,
                                           progress=self.report_progress, retry_too_big=retry_too_big)

        def done(result):
            _, report = result
            run = read_run(result[0])
            self.run_table.selection_remove(self.run_table.selection())  # Use the new run.
            if run and run.problems:
                messagebox.showwarning(APP_NAME, f'Downloaded {run.rows:,} rows, but '
                                       + '; '.join(run.problems) + '.\n\nDetails are in report.json '
                                       '(Show files).', parent=self.root)
            elif run:
                self.status.config(text=f'Downloaded {run.rows:,} rows.')

        self.start('download', 'Downloading the price list (this can take several minutes)', work, done)

    def stop_download(self):
        """Stop at once as far as the user can see.

        A request already sent to Démos can't be interrupted, so the worker finishes it
        in the background, saves what it has, and its result is ignored (see pump).
        """
        self.cancel.set()
        self.task = None
        self.busy = False
        self.status.config(text='Download stopped. Categories already downloaded are kept.')
        self.write_log('Stopped by user.\n')
        self.update_buttons()

    def show_run_folder(self):
        run = self.selected_run()
        if run:
            open_path(run.folder)

    def build(self):
        csv, description = self.source()
        if not csv:
            return
        template = self.template
        output = update_workbook.default_output(template, DATA)
        run = None if self.source_csv else self.selected_run()
        if run and run.problems and not messagebox.askyesno(
                APP_NAME, f'The download from {friendly_time(run.when)} is incomplete: '
                + '; '.join(run.problems) + '.\n\nCreate the workbook anyway?', parent=self.root):
            return

        def work():
            return update_workbook.update_workbook(template, csv, output, self.report_progress)

        def done(result):
            count, repeats, categories, added = result
            self.last_workbook = output
            print(f'Wrote {count:,} products ({repeats:,} repeated rows skipped) to {output}')
            self.status.config(text=f'Created {output.name} with {count:,} products.')
            if messagebox.askyesno(APP_NAME, f'Created {output.name}\nwith {count:,} products in '
                                   f'{len(categories)} categories.\n\nOpen it in Excel now?', parent=self.root):
                open_path(output)

        self.start('build', f'Creating the workbook from {description}', work, done)

    def open_selected_workbook(self):
        path = self.selected_workbook()
        if path and path.exists():
            open_path(path)

    def choose_csv(self):
        path = filedialog.askopenfilename(parent=self.root, title='Choose a combined CSV',
                                          filetypes=[('CSV', '*.csv')], initialdir=DATA)
        self.source_csv = Path(path) if path else None
        self.update_build_info()

    def open_report(self):
        run = self.selected_run()
        if run:
            open_path(run.folder / 'report.json')

    def ask_template_name(self, title, suggestion):
        """Ask for a new template's name; returns its path, or None if cancelled or taken."""
        name = simpledialog.askstring(title, 'Name for the new template:', initialvalue=suggestion,
                                      parent=self.root)
        name = safe_name(name or '')
        if not name:
            return None
        suffix = self.template.suffix if self.template else '.xlsm'
        path = TEMPLATES / (name if name.lower().endswith(('.xlsm', '.xlsx')) else name + suffix)
        if path.exists():
            messagebox.showerror(APP_NAME, f'A template named {path.name} already exists.', parent=self.root)
            return None
        return path

    def template_added(self, path):
        self.select_template(path.name)
        if not FROZEN:
            print(f'New template {path.name}. Before committing it, run Export VBA (developer mode) '
                  f'to create vba/{path.stem}/.')

    def copy_template(self):
        if not self.template:
            return
        destination = self.ask_template_name('New copy of a template', f'{self.template.stem} copy')
        if destination:
            shutil.copy2(self.template, destination)
            self.template_added(destination)
            self.status.config(text=f'Created template {destination.name}.')

    def add_template(self):
        source = filedialog.askopenfilename(parent=self.root, title='Workbook to make a template from',
                                            filetypes=[('Excel workbook', '*.xlsm *.xlsx')], initialdir=DATA)
        if not source:
            return
        destination = self.ask_template_name('New template from a workbook', Path(source).stem)
        if not destination:
            return
        self.start('template', f'Making template {destination.name}',
                   lambda: make_template.make_template(Path(source), destination),
                   lambda _: self.template_added(destination))

    def reset_sample_data(self):
        template = self.template
        if not template or not messagebox.askyesno(
                APP_NAME, f'Replace all products in {template.name} with the {make_template.SAMPLE_CSV.name} '
                'sample products?\n\nMacros, formulas and other sheets stay as they are. Close the '
                'template in Excel first.', parent=self.root):
            return
        staged = template.with_name(f'.{template.stem}.resetting{template.suffix}')

        def work():
            staged.unlink(missing_ok=True)
            try:
                result = make_template.make_template(template, staged)
                os.replace(staged, template)  # Only replace the template once the new one is complete.
                return result
            finally:
                staged.unlink(missing_ok=True)

        self.start('template', f'Resetting the sample data in {template.name}', work,
                   lambda result: self.status.config(text=f'{template.name} now has {result[1]} sample products.'))

    def export_vba(self):
        if self.template:
            self.run_command('Exporting VBA', [sys.executable, '-u', str(SOURCE / 'export_vba.py'), str(self.template)])

    def run_tests(self):
        self.run_command('Running tests', [sys.executable, '-u', '-m', 'unittest', 'discover', '-s', str(SOURCE)])

    def run_command(self, label, command):
        """Dev mode: run a repo script, streaming its output into the log."""
        self.show_log.set(True)
        self.apply_mode()

        def work():
            process = subprocess.Popen(command, cwd=SOURCE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                       text=True, encoding='utf-8', errors='replace')
            for line in process.stdout:
                print(line, end='')
            if process.wait():
                raise RuntimeError(f'{label} failed (exit code {process.returncode}). See the log.')

        self.start('command', label, work)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--dev', action='store_true', help='Start in developer mode')
    args = parser.parse_args()
    if os.name == 'nt':
        try:  # Sharp text on high-DPI Windows screens.
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    root = tk.Tk()
    App(root, dev=args.dev)
    root.mainloop()


if __name__ == '__main__':
    main()
