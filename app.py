#!/usr/bin/env python3
"""Desktop app: download the Démos price list, create the kalkulace workbook,
install the Excel search add-in. Czech and English.

Run with `python app.py`.
"""
from __future__ import annotations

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
from tkinter import filedialog, font as tkfont, messagebox, ttk

from dotenv import dotenv_values, set_key

import download_categories
import excel_addin
import make_template
import update_workbook

APP_NAME = 'Démos katalog'
FROZEN = getattr(sys, 'frozen', False)  # True inside the packaged .app / .exe
SOURCE = Path(__file__).resolve().parent
BUNDLE = Path(getattr(sys, '_MEIPASS', SOURCE))
# The packaged app keeps downloads and workbooks in Documents; from source, in the repo.
DATA = Path.home() / 'Documents' / 'Urban Uhlir' if FROZEN else SOURCE
# The template: excel/ in the repo. The packaged app copies the one it ships with into
# Documents/Urban Uhlir/Templates, where the user can open and change it.
TEMPLATES = DATA / 'Templates' if FROZEN else SOURCE / 'excel'
BUNDLED_TEMPLATES = BUNDLE / 'excel'
TEMPLATE_NAME = 'Kalkulace.xlsx'      # The template selected at first.
STAGED_PREFIX = '.incoming-'              # Files being put into the templates folder; never listed.
PREVIOUS_TEMPLATES = 'Previous versions'   # Subfolder for templates the app replaced.
TEMPLATES_VERSION = 4                 # Raise when the shipped templates change: users then get the new ones.
ICON = BUNDLE / 'addin' / 'web' / 'assets' / 'icon-128.png'
SETTINGS_FILE = DATA / 'settings.json'
ENV_FILE = DATA / '.env'
RUN_PREFIX = 'Demos_recursive_'
NEW_DOWNLOAD = 'new'                    # The "download a new price list first" choice.
LANGUAGES = {'cs': 'Čeština', 'en': 'English'}

# ----------------------------------- texts -----------------------------------
# key: (Czech, English)
TEXT = {
    'heading': ('Ceník Démos pro kalkulace', 'Démos price list for kalkulace'),
    'language': ('Jazyk', 'Language'),
    'ready': ('Připraveno.', 'Ready.'),
    'done': ('Hotovo.', 'Done.'),
    'details_show': ('Zobrazit podrobnosti', 'Show details'),
    'details_hide': ('Skrýt podrobnosti', 'Hide details'),
    'yes_open': ('Otevřít', 'Open'),
    'cancel': ('Zrušit', 'Cancel'),
    'save': ('Uložit', 'Save'),

    # 1. download
    'download_title': ('1. Ceník z Démosu', '1. Price list from Démos'),
    'download_none': ('Zatím není stažený žádný ceník.', 'No price list has been downloaded yet.'),
    'download_latest': ('Poslední stažený ceník: {when} · {rows} položek',
                        'Latest price list: {when} · {rows} items'),
    'download_button': ('Stáhnout nový ceník', 'Download new price list'),
    'download_stop': ('Zastavit stahování', 'Stop download'),
    'download_hint': ('Stažení trvá několik minut.', 'Downloading takes several minutes.'),
    'login_set': ('Přihlášení do Démosu: {user}', 'Démos login: {user}'),
    'login_missing': ('Přihlášení do Démosu: zatím není zadané', 'Démos login: not set yet'),
    'login_change': ('Změnit…', 'Change…'),
    'missing_note': ('⚠ V ceníku chybí {n} kategorií, které se nepodařilo stáhnout.',
                     '⚠ {n} categories could not be downloaded and are missing.'),
    'newer_unused': ('Novější stahování ({when}) nebylo dokončeno, proto se nepoužije.',
                     'A newer download ({when}) did not finish, so it is not used.'),

    # 2. workbook
    'excel_title': ('2. Excel s ceníkem', '2. Excel workbook with the price list'),
    'excel_template': ('Šablona:', 'Template:'),
    'template_add': ('Přidat…', 'Add…'),
    'template_pick': ('Vyberte sešit Excelu, který chcete používat jako šablonu',
                      'Choose the Excel workbook to use as a template'),
    'excel_source': ('Použít ceník:', 'Use price list:'),
    'choice_run': ('{when} · {rows} položek', '{when} · {rows} items'),
    'choice_newest': (' (nejnovější)', ' (newest)'),
    'choice_missing': (' · chybí {n} kategorií', ' · {n} categories missing'),
    'choice_new': ('Stáhnout nový ceník a použít ho', 'Download a new price list and use it'),
    'excel_button': ('Vytvořit Excel', 'Create Excel workbook'),
    'excel_last': ('Poslední vytvořený soubor: {name}', 'Last workbook created: {name}'),
    'excel_none': ('Zatím nebyl vytvořen žádný soubor.', 'No workbook has been created yet.'),
    'excel_open': ('Otevřít v Excelu', 'Open in Excel'),
    'excel_reveal': ('Zobrazit ve složce', 'Show in folder'),

    # 3. add-in
    'addin_title': ('3. Vyhledávání produktů v Excelu', '3. Product search in Excel'),
    'addin_about': ('Doplněk přidá do Excelu panel, ve kterém vyhledáte produkt a vložíte ho do kalkulace. '
                    'Instaluje se jen jednou na každém počítači.',
                    'The add-in adds a panel to Excel where you search for a product and insert it into '
                    'kalkulace. Install it once on each computer.'),
    'addin_yes': ('✓ Doplněk je nainstalován.', '✓ The add-in is installed.'),
    'addin_no': ('Doplněk zatím není nainstalován.', 'The add-in is not installed yet.'),
    'addin_button': ('Nainstalovat doplněk', 'Install add-in'),
    'addin_again': ('Nainstalovat znovu', 'Install again'),

    # status and progress
    's_downloading': ('Stahuji ceník (trvá to několik minut)', 'Downloading the price list (takes several minutes)'),
    's_building': ('Vytvářím Excel', 'Creating the workbook'),
    's_installing': ('Instaluji doplněk do Excelu', 'Installing the add-in into Excel'),
    's_template': ('Připravuji šablonu', 'Preparing the template'),
    's_templates_locked': ('Šablony se nepodařilo aktualizovat ({names}). Pokud je máte otevřené v Excelu, zavřete je '
                           'a spusťte aplikaci znovu. Zatím se používá původní verze.',
                           'The templates could not be updated ({names}). If they are open in Excel, close them '
                           'and start the app again. The earlier version is used for now.'),
    's_template_added': ('Šablona {name} je přidána a vybrána. Při vytvoření Excelu se do ní doplní ceník.',
                         'Template {name} was added and selected. The price list is filled in when a workbook '
                         'is created.'),
    'mac_allow': ('Pokud se Mac zeptá, zda smí aplikace přistupovat k datům jiných aplikací, klikněte na Povolit.',
                  'If the Mac asks whether the app may access data from other apps, click Allow.'),
    's_stopped': ('Stahování zastaveno. Co se už stáhlo, zůstává uložené.',
                  'Download stopped. What was already downloaded is kept.'),
    's_downloaded': ('Ceník je stažený: {rows} položek.', 'Price list downloaded: {rows} items.'),
    's_created': ('Vytvořen soubor {name} ({count} produktů).', 'Created {name} ({count} products).'),
    's_failed': ('Nepodařilo se: {error}', 'Failed: {error}'),
    'p_signing_in': ('Přihlašuji se do Démosu', 'Signing in to Démos'),
    'p_downloading': ('Stahuji: {name}', 'Downloading: {name}'),
    'p_combining': ('Spojuji stažené soubory', 'Combining the downloaded files'),
    'p_reading': ('Čtu ceník', 'Reading the price list'),
    'p_filling': ('Vyplňuji list produkty', 'Filling the produkty tab'),
    'p_tidying': ('Odstraňuji starý ceník ze šablony', 'Removing the old price list from the template'),
    'p_saving': ('Ukládám soubor', 'Saving the workbook'),

    # dialogs
    'login_dialog': ('Přihlášení do Démosu', 'Démos login'),
    'login_about': ('Vaše přihlašovací údaje na demos24plus.com. Uloží se jen v tomto počítači.',
                    'Your demos24plus.com login. It is saved on this computer only.'),
    'login_user': ('Uživatelské jméno', 'Username'),
    'login_password': ('Heslo', 'Password'),
    'q_incomplete': ('V ceníku z {when} chybí {n} kategorií, které se nepodařilo stáhnout.\n\n'
                     'Vytvořit Excel i tak?',
                     'The price list from {when} is missing {n} categories that could not be downloaded.\n\n'
                     'Create the workbook anyway?'),
    'm_download_empty': ('Nepodařilo se stáhnout žádné produkty. Podrobnosti zobrazíte tlačítkem dole.',
                         'No products could be downloaded. Use the button below to see the details.'),
    'm_download_missing': ('Ceník je stažený ({rows} položek), ale chybí {n} kategorií, '
                           'které se nepodařilo stáhnout.',
                           'The price list was downloaded ({rows} items), but {n} categories could not be '
                           'downloaded and are missing.'),
    'q_open': ('Soubor {name} je vytvořen: {count} produktů v {categories} kategoriích.\n\n'
               'Otevřít ho teď v Excelu?',
               '{name} was created: {count} products in {categories} categories.\n\nOpen it in Excel now?'),
    'q_install_first': ('Doplněk pro vyhledávání ještě není v Excelu nainstalován. Bez něj se v souboru '
                        'panel pro hledání nezobrazí.\n\nNainstalovat ho teď?',
                        'The search add-in is not installed in Excel yet. Without it the workbook will not '
                        'show the search panel.\n\nInstall it now?'),
    'addin_done': ('Doplněk je nainstalován.\n\nSoubory vytvořené touto aplikací otevřou panel pro hledání '
                   'samy. Panel najdete také na kartě Domů pod tlačítkem „Hledání produktů“.',
                   'The add-in is installed.\n\nWorkbooks created by this app open the search panel by '
                   'themselves. You can also open it from the “Product Search” button on the Home tab.'),
    'addin_restart': ('\n\nExcel je teď spuštěný: úplně ho ukončete a otevřete znovu, aby se doplněk načetl.',
                      '\n\nExcel is open now: quit it completely and open it again so it loads the add-in.'),
    'addin_no_excel': ('V tomto počítači zatím nebyl spuštěn Excel. Otevřete jednou Excel, zavřete ho '
                       'a zkuste to znovu.',
                       'Excel has not been opened on this computer yet. Open Excel once, close it and try again.'),
    'addin_manual': ('Počítač nedovolil doplněk nainstalovat automaticky.\n\nZkopírujte soubor\n{file}\n'
                     '(právě se zobrazil ve Finderu) do složky\n{folder}\n\nPokud složka „{name}“ neexistuje, '
                     'vytvořte ji. Potom ukončete a znovu otevřete Excel.',
                     'This computer did not allow the automatic install.\n\nCopy the file\n{file}\n'
                     '(now shown in Finder) into the folder\n{folder}\n\nIf the “{name}” folder does not exist, '
                     'create it. Then quit Excel and open it again.'),
    'q_restore': ('Nahradit šablony dodané s aplikací ({name}) jejich původní verzí?\n\n'
                  'Upravené verze se přesunou do složky „Previous versions“ ve složce se šablonami. '
                  'Šablony, které jste přidali, zůstanou.',
                  'Replace the templates that came with the app ({name}) with their original versions?\n\n'
                  'Changed versions are moved to the “Previous versions” folder inside the templates folder. '
                  'Templates you added are kept.'),
    'restored': ('Původní šablony jsou obnoveny.', 'The original templates were restored.'),

    # menu
    'menu': ('Pokročilé', 'Advanced'),
    'menu_login': ('Změnit přihlášení do Démosu…', 'Change Démos login…'),
    'menu_template': ('Otevřít vybranou šablonu v Excelu', 'Open the selected template in Excel'),
    'menu_templates': ('Otevřít složku se šablonami', 'Open the templates folder'),
    'menu_restore': ('Obnovit původní šablony…', 'Restore the original templates…'),
    'menu_data': ('Otevřít složku s daty', 'Open the data folder'),
    'menu_run': ('Otevřít složku posledního stahování', 'Open the latest download folder'),

    # errors
    'e_login': ('Přihlášení do Démosu se nezdařilo. Zkontrolujte uživatelské jméno a heslo.',
                'Signing in to Démos failed. Check the username and password.'),
    'e_network': ('Nepodařilo se připojit k Démosu. Zkontrolujte připojení k internetu a zkuste to znovu.',
                  'Could not connect to Démos. Check the internet connection and try again.'),
    'e_template_missing': ('Vybraná šablona nebyla nalezena. Vyberte jinou, nebo použijte '
                           'Pokročilé → Obnovit původní šablonu.',
                           'The selected template was not found. Choose another one, or use '
                           'Advanced → Restore the original template.'),
    'e_template_invalid': ('Tento soubor nelze použít jako šablonu. Šablona musí být sešit Excelu (.xlsx) '
                           's listy „produkty“ a „nastavení“, jako původní šablona.\n\n{detail}',
                           'This file cannot be used as a template. A template must be an Excel workbook (.xlsx) '
                           'with the tabs “produkty” and “nastavení”, like the original template.\n\n{detail}'),
    'e_login_save': ('Přihlašovací údaje se nepodařilo uložit do souboru\n{path}',
                     'The login could not be saved to the file\n{path}'),
    'e_open': ('Soubor se nepodařilo otevřít. Je v tomto počítači nainstalovaný Excel?\n\n{path}',
               'The file could not be opened. Is Excel installed on this computer?\n\n{path}'),
    'e_generic': ('Něco se nepovedlo.\n\n{detail}', 'Something went wrong.\n\n{detail}'),
}

# What the scripts report as progress -> the key of its translation.
PROGRESS = {
    'Combining the downloaded files': 'p_combining',
    'Reading the CSV': 'p_reading',
    'Filling the produkty tab': 'p_filling',
    'Tidying up': 'p_tidying',
    'Saving the workbook': 'p_saving',
}


def tr(lang, key, **values):
    """The text for key in lang ('cs' or 'en'), with {placeholders} filled in."""
    return TEXT[key][0 if lang == 'cs' else 1].format(**values)


def friendly_time(when, lang='en'):
    if lang == 'cs':
        return f'{when.day}. {when.month}. {when.year} {when:%H:%M}'
    return when.strftime('%d %b %Y, %H:%M')


def friendly_number(number, lang='en'):
    text = f'{number:,}'
    return text.replace(',', ' ') if lang == 'cs' else text   # Czech groups thousands with a space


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
    def complete(self):
        """Finished with products. Some categories may still be missing (see `missing`)."""
        return self.csv is not None and not self.interrupted and self.rows > 0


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
    if not isinstance(report, dict):
        return None   # A damaged report: treat the run as if it had none.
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


def find_runs(root=None):
    """All download runs under root, newest first."""
    runs = [read_run(f) for f in (root or DATA).glob(RUN_PREFIX + '*') if f.is_dir()]
    return sorted((r for r in runs if r), key=lambda r: r.when, reverse=True)


def newest_workbook(root=None):
    """The most recently created workbook, or None."""
    folder = (root or DATA) / Path(update_workbook.OUTPUT_FILENAME).parent
    files = [p for p in folder.glob('*.xlsx') if not p.name.startswith('~$')]
    return max(files, key=lambda p: p.stat().st_mtime, default=None)


def list_templates():
    """The templates the user can choose from: the workbooks in the templates folder."""
    return sorted((p for p in TEMPLATES.glob('*.xlsx') if not p.name.startswith('~$')),
                  key=lambda p: p.name.casefold())


def check_template(path):
    """Raise unless path is a workbook the app can fill; returns how many products it holds."""
    with update_workbook.ZipFile(path) as book:
        update_workbook.sheet_part(book, update_workbook.CATEGORY_LIST_SHEET)
    return update_workbook.catalog_product_count(path)


def new_template_path(name):
    """A free path in the templates folder for a template called name (any extension)."""
    stem = ''.join(c for c in Path(name).stem if c not in '\\/:*?"<>|').strip(' .') or 'Template'
    path, number = TEMPLATES / f'{stem}.xlsx', 2
    while path.exists():
        path = TEMPLATES / f'{stem} ({number}).xlsx'
        number += 1
    return path


def install_templates(replace=False):
    """Packaged app: copy the shipped templates into the user's templates folder.

    A template the user already has is kept, except once after an update that
    ships new templates (TEMPLATES_VERSION), or when replace is True. A template
    that gets replaced is never lost: it is first moved to "Previous versions".

    Returns the names of templates that could not be put in place (e.g. open in
    Excel on Windows). Those keep their old file, and the update is tried again
    the next time the app starts.
    """
    if TEMPLATES.resolve() == BUNDLED_TEMPLATES.resolve():
        return []
    updated = load_settings().get('templates_version') != TEMPLATES_VERSION
    failed = []
    try:
        TEMPLATES.mkdir(parents=True, exist_ok=True)
        for leftover in TEMPLATES.glob(f'{STAGED_PREFIX}*'):
            # Only what an interrupted run left behind long ago: another window of the app,
            # open right now, may be using its own.
            if datetime.now().timestamp() - leftover.stat().st_mtime > 3600:
                leftover.unlink(missing_ok=True)
    except OSError:
        return [template.name for template in BUNDLED_TEMPLATES.glob('*.xlsx')]
    for template in BUNDLED_TEMPLATES.glob('*.xlsx'):
        target = TEMPLATES / template.name
        staged = TEMPLATES / f'{STAGED_PREFIX}{os.getpid()}-{template.name}'
        kept = None
        try:
            if target.exists() and not ((replace or updated) and target.read_bytes() != template.read_bytes()):
                continue
            shutil.copy2(template, staged)            # The new file is complete before the old one moves.
            if target.exists():
                previous = TEMPLATES / PREVIOUS_TEMPLATES
                previous.mkdir(exist_ok=True)
                kept, number = previous / f'{target.stem} {datetime.now():%Y-%m-%d %H.%M.%S}{target.suffix}', 2
                while kept.exists():   # Two replacements in the same second.
                    kept = kept.with_name(f'{kept.stem.split(" (")[0]} ({number}){kept.suffix}')
                    number += 1
                os.rename(target, kept)               # Fails, changing nothing, while Excel has it open.
            try:
                os.rename(staged, target)
            except OSError:
                if kept is not None and not target.exists():
                    os.rename(kept, target)           # Put the old template back: never leave none.
                raise
        except OSError as error:
            print(f'Template {template.name} could not be updated: {error}')
            failed.append(template.name)
            try:
                staged.unlink(missing_ok=True)
            except OSError:
                pass
    if updated and not failed:
        save_settings(templates_version=TEMPLATES_VERSION)
    return failed


def load_settings():
    try:
        settings = json.loads(SETTINGS_FILE.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return {}
    return settings if isinstance(settings, dict) else {}   # A damaged file counts as no settings.


def save_settings(**changes):
    settings = {**load_settings(), **changes}
    try:
        SETTINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
        SETTINGS_FILE.write_text(json.dumps(settings, ensure_ascii=False, indent=2), encoding='utf-8')
    except OSError:
        pass  # Remembering the choice is a convenience only.


def read_login():
    """Username and password from .env, falling back to environment variables."""
    try:   # interpolate=False: a password may contain ${...} and must be read back as typed.
        values = dotenv_values(ENV_FILE, interpolate=False) if ENV_FILE.exists() else {}
    except (OSError, ValueError):   # Unreadable or damaged: the app asks for the login again.
        values = {}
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


def addin_installed():
    """Is the add-in installed for this user? On a Mac the app remembers its own install,
    because looking into Excel's folder makes macOS ask for permission."""
    if os.name == 'nt':
        return excel_addin.installed_on_windows()
    return bool(load_settings().get('addin_installed'))


def open_path(path):
    """Open a file or folder with its default app (Excel, Finder, Explorer)."""
    if sys.platform == 'darwin':
        subprocess.run(['open', str(path)], check=True, capture_output=True)   # Fails when nothing can open it.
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


def error_key(error):
    """The TEXT key that explains a known error, or None for an unexpected one."""
    text = str(error)
    kind = type(error)
    if 'Login was not confirmed' in text or 'Login expired' in text:
        return 'e_login'
    if kind.__module__.split('.')[0] in ('requests', 'urllib3', 'socket') or isinstance(error, (ConnectionError, TimeoutError)):
        return 'e_network'
    if isinstance(error, FileNotFoundError) and str(TEMPLATES) in text:
        return 'e_template_missing'
    return None


class QueueWriter:
    """Stands in for sys.stdout so the scripts' print() output reaches the details panel."""

    def __init__(self, messages, original):
        self.messages, self.original = messages, original

    def write(self, text):
        if text:
            self.messages.put(('log', text))
            if self.original:
                try:
                    self.original.write(text)
                except (UnicodeError, OSError):
                    # A console that cannot show the text (Czech letters in a Windows console) or
                    # that has gone away must not break the task that is reporting.
                    pass

    def flush(self):
        if self.original:
            self.original.flush()


# ----------------------------------- GUI ------------------------------------

class LoginDialog(tk.Toplevel):
    def __init__(self, parent, lang, username=''):
        super().__init__(parent)
        text = lambda key: tr(lang, key)
        self.title(text('login_dialog'))
        self.resizable(False, False)
        self.transient(parent)
        self.result = None
        frame = ttk.Frame(self, padding=16)
        frame.grid(sticky='nsew')
        ttk.Label(frame, text=text('login_about'), wraplength=340).grid(row=0, column=0, columnspan=2,
                                                                         sticky='w', pady=(0, 12))
        self.username = tk.StringVar(value=username)
        self.password = tk.StringVar()
        ttk.Label(frame, text=text('login_user')).grid(row=1, column=0, sticky='w', pady=4, padx=(0, 8))
        user_entry = ttk.Entry(frame, textvariable=self.username, width=30)
        user_entry.grid(row=1, column=1, pady=4)
        ttk.Label(frame, text=text('login_password')).grid(row=2, column=0, sticky='w', pady=4, padx=(0, 8))
        password_entry = ttk.Entry(frame, textvariable=self.password, show='•', width=30)
        password_entry.grid(row=2, column=1, pady=4)
        buttons = ttk.Frame(frame)
        buttons.grid(row=3, column=0, columnspan=2, sticky='e', pady=(12, 0))
        ttk.Button(buttons, text=text('cancel'), command=self.destroy).pack(side='right')
        ttk.Button(buttons, text=text('save'), command=self.save, default='active').pack(side='right', padx=(0, 8))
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
    WRAP = 520   # Width of wrapped text, in pixels.
    BUSY_TEXT = {'download': 's_downloading', 'build': 's_building', 'install': 's_installing',
                 'template': 's_template'}

    def __init__(self, root):
        super().__init__(root, padding=16)
        self.root = root
        self.messages = queue.Queue()
        self.busy = False               # False, 'download', 'build' or 'install'
        self.started_at = None
        self.percent = None
        self.task = None                # Identifies the running task; results of an abandoned one are ignored.
        self.cancel = threading.Event()
        self.lang = load_settings().get('language', 'cs')
        if self.lang not in LANGUAGES:
            self.lang = 'cs'
        self.status_text = None         # (key, values) shown in the status line; None = "Ready."
        self.progress_note = ''         # What the running task is doing, already translated.
        self.log_text = ''              # The details panel's content, kept across language changes.
        self.details = False
        self.choice = None              # Folder name of the chosen download, or NEW_DOWNLOAD.
        self.runs = []
        self.templates_not_updated = []
        try:
            self.templates_not_updated = install_templates()
        except Exception:   # The window must open whatever the templates folder is like.
            traceback.print_exc()
        self.template_name = load_settings().get('template', TEMPLATE_NAME)

        root.title(APP_NAME)
        root.resizable(False, False)
        if os.name == 'nt':   # Text is larger on scaled Windows screens: wrap it later, too.
            self.WRAP = round(self.WRAP * max(1, root.winfo_fpixels('1i') / 96))
        try:
            self.icon = tk.PhotoImage(file=str(ICON))
            root.iconphoto(True, self.icon)
        except tk.TclError:
            pass  # The window keeps the default icon.
        # The packaged Windows app has no console: sys.__stdout__ and __stderr__ are None there.
        sys.stdout = QueueWriter(self.messages, sys.__stdout__)
        sys.stderr = QueueWriter(self.messages, sys.__stderr__)
        self.grid(sticky='nsew')
        root.columnconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)
        self.heading_font = tkfont.nametofont('TkDefaultFont').copy()
        self.heading_font.configure(size=self.heading_font.cget('size') + 4, weight='bold')
        root.bind('<F5>', lambda _: self.refresh())
        self.worker = None              # The thread of the task that is running or ran last.
        self.build_window()
        self.pump_timer = self.after(100, self.pump)
        self.tick_timer = self.after(1000, self.tick)
        self.bind('<Destroy>', self.stop_timers)
        if self.templates_not_updated:
            self.write_log('Templates not updated (in use?): ' + ', '.join(self.templates_not_updated) + '\n')
            self.set_status('s_templates_locked', names=', '.join(self.templates_not_updated))

    def t(self, key, **values):
        return tr(self.lang, key, **values)

    def when(self, moment):
        return friendly_time(moment, self.lang)

    def number(self, value):
        return friendly_number(value, self.lang)

    # ---- layout ----

    def build_window(self):
        """Create every widget in the current language. Called again when the language changes."""
        for child in self.winfo_children():
            child.destroy()
        self.build_menu()

        top = ttk.Frame(self)
        top.grid(row=0, column=0, sticky='ew', pady=(0, 12))
        top.columnconfigure(0, weight=1)
        ttk.Label(top, text=self.t('heading'), font=self.heading_font).grid(row=0, column=0, sticky='w')
        ttk.Label(top, text=self.t('language')).grid(row=0, column=1, padx=(0, 6))
        self.language_box = ttk.Combobox(top, state='readonly', width=9, values=list(LANGUAGES.values()))
        self.language_box.set(LANGUAGES[self.lang])
        self.language_box.grid(row=0, column=2)
        self.language_box.bind('<<ComboboxSelected>>', lambda _: self.set_language(
            next(code for code, name in LANGUAGES.items() if name == self.language_box.get())))

        # 1. Price list
        frame = self.section(1, 'download_title')
        self.download_info = self.text_label(frame, row=0)
        self.download_warning = self.text_label(frame, row=1, foreground='#b35c00')
        row = ttk.Frame(frame)
        row.grid(row=2, column=0, sticky='ew', pady=(8, 0))
        self.download_button = ttk.Button(row, command=self.download_clicked)
        self.download_button.pack(side='left')
        ttk.Label(row, text=self.t('download_hint'), foreground='gray').pack(side='left', padx=(10, 0))
        row = ttk.Frame(frame)
        row.grid(row=3, column=0, sticky='ew', pady=(8, 0))
        self.login_info = ttk.Label(row, foreground='gray')
        self.login_info.pack(side='left')
        self.login_button = ttk.Button(row, text=self.t('login_change'), command=self.ask_login)
        self.login_button.pack(side='left', padx=(8, 0))

        # 2. Workbook
        frame = self.section(2, 'excel_title')
        row = ttk.Frame(frame)
        row.grid(row=0, column=0, sticky='ew')
        row.columnconfigure(1, weight=1)
        ttk.Label(row, text=self.t('excel_template')).grid(row=0, column=0, sticky='w', padx=(0, 8))
        self.template_box = ttk.Combobox(row, state='readonly')
        self.template_box.grid(row=0, column=1, sticky='ew')
        self.template_box.bind('<<ComboboxSelected>>', lambda _: self.template_chosen())
        self.template_button = ttk.Button(row, text=self.t('template_add'), command=self.add_template)
        self.template_button.grid(row=0, column=2, padx=(6, 0))
        ttk.Label(row, text=self.t('excel_source')).grid(row=1, column=0, sticky='w', padx=(0, 8), pady=(8, 0))
        self.source_box = ttk.Combobox(row, state='readonly')
        self.source_box.grid(row=1, column=1, columnspan=2, sticky='ew', pady=(8, 0))
        self.source_box.bind('<<ComboboxSelected>>', lambda _: self.source_chosen())
        self.source_options = []
        row = ttk.Frame(frame)
        row.grid(row=1, column=0, sticky='ew', pady=(8, 0))
        self.build_button = ttk.Button(row, text=self.t('excel_button'), command=self.create_excel)
        self.build_button.pack(side='left')
        self.workbook_info = self.text_label(frame, row=2, foreground='gray', pady=(10, 0))
        row = ttk.Frame(frame)
        row.grid(row=3, column=0, sticky='ew', pady=(4, 0))
        self.open_button = ttk.Button(row, text=self.t('excel_open'),
                                      command=lambda: self.workbook and self.open(self.workbook))
        self.open_button.pack(side='left')
        self.reveal_button = ttk.Button(row, text=self.t('excel_reveal'),
                                        command=lambda: self.workbook and self.open(self.workbook, show_in_folder=True))
        self.reveal_button.pack(side='left', padx=(6, 0))

        # 3. Add-in
        frame = self.section(3, 'addin_title')
        self.text_label(frame, row=0, text=self.t('addin_about'))
        self.addin_info = self.text_label(frame, row=1, pady=(6, 0))
        row = ttk.Frame(frame)
        row.grid(row=2, column=0, sticky='ew', pady=(8, 0))
        self.addin_button = ttk.Button(row, command=self.install_addin)
        self.addin_button.pack(side='left')

        # Status, progress and details
        self.status = self.text_label(self, row=4, pady=(2, 0))
        self.progress_frame = bar = ttk.Frame(self)
        bar.grid(row=5, column=0, sticky='ew', pady=(6, 0))
        bar.columnconfigure(0, weight=1)
        self.progress = ttk.Progressbar(bar, mode='determinate', maximum=100)
        self.progress.grid(row=0, column=0, sticky='ew')
        self.progress_text = ttk.Label(bar, text='', width=14, anchor='e')
        self.progress_text.grid(row=0, column=1, sticky='e', padx=(8, 0))
        self.details_button = ttk.Button(self, command=self.toggle_details)
        self.details_button.grid(row=6, column=0, sticky='w', pady=(8, 0))
        self.log_frame = log_frame = ttk.Frame(self)
        log_frame.grid(row=7, column=0, sticky='nsew', pady=(8, 0))
        log_frame.columnconfigure(0, weight=1)
        self.log = tk.Text(log_frame, height=10, width=60, wrap='word', state='disabled',
                           font=('Menlo' if sys.platform == 'darwin' else 'Consolas', 10))
        scroll = ttk.Scrollbar(log_frame, command=self.log.yview)
        self.log.configure(yscrollcommand=scroll.set)
        self.log.grid(row=0, column=0, sticky='nsew')
        scroll.grid(row=0, column=1, sticky='ns')
        self.write_log(self.log_text, remember=False)
        self.refresh()

    def build_menu(self):
        menu = tk.Menu(self.root)
        advanced = tk.Menu(menu, tearoff=False)
        advanced.add_command(label=self.t('menu_login'), command=self.ask_login)
        advanced.add_separator()
        advanced.add_command(label=self.t('menu_template'),
                             command=lambda: self.template.exists() and self.open(self.template))
        advanced.add_command(label=self.t('menu_templates'), command=lambda: self.open(TEMPLATES))
        advanced.add_command(label=self.t('menu_restore'), command=self.restore_template)
        advanced.add_separator()
        advanced.add_command(label=self.t('menu_data'), command=lambda: self.open(DATA))
        advanced.add_command(label=self.t('menu_run'),
                             command=lambda: self.runs and self.open(self.runs[0].folder))
        menu.add_cascade(label=self.t('menu'), menu=advanced)
        self.root.config(menu=menu)

    def section(self, row, title):
        frame = ttk.LabelFrame(self, text=self.t(title), padding=12)
        frame.grid(row=row, column=0, sticky='ew', pady=(0, 12))
        frame.columnconfigure(0, weight=1)
        return frame

    def text_label(self, parent, row, text='', pady=0, **options):
        label = ttk.Label(parent, text=text, justify='left', wraplength=self.WRAP, **options)
        label.grid(row=row, column=0, sticky='w', pady=pady)
        return label

    def set_language(self, lang):
        if lang != self.lang:
            self.lang = lang
            save_settings(language=lang)
            self.build_window()

    def open(self, path, show_in_folder=False):
        """Open a file or folder (or show it in its folder), telling the user if that fails."""
        try:
            (reveal if show_in_folder else open_path)(path)
        except (OSError, subprocess.SubprocessError) as error:   # E.g. no Excel: nothing opens .xlsx files.
            print(f'Could not open {path}: {error}')
            messagebox.showerror(APP_NAME, self.t('e_open', path=path), parent=self.root)

    def toggle_details(self):
        self.details = not self.details
        self.refresh()

    # ---- state ----

    @property
    def workbook(self):
        return newest_workbook(DATA)

    @property
    def template(self):
        return TEMPLATES / self.template_name

    def template_chosen(self):
        self.select_template(self.template_box.get())

    def select_template(self, name):
        self.template_name = name
        save_settings(template=name)
        self.refresh()

    def complete_runs(self):
        return [run for run in self.runs if run.complete]

    def chosen_run(self):
        """The download "Create Excel" uses, or None when a new one will be downloaded first."""
        return next((run for run in self.complete_runs() if run.folder.name == self.choice), None)

    def source_chosen(self):
        index = self.source_box.current()
        if 0 <= index < len(self.source_options):
            self.choice = self.source_options[index]

    def refresh(self):
        """Show the current state of the downloads, workbooks and add-in."""
        self.runs = find_runs(DATA)
        complete = self.complete_runs()

        # 1. Price list
        if complete:
            latest = complete[0]
            self.download_info.config(text=self.t('download_latest', when=self.when(latest.when),
                                                  rows=self.number(latest.rows)))
            notes = [self.t('missing_note', n=latest.missing)] if latest.missing else []
            if self.runs[0] is not latest:
                notes.append(self.t('newer_unused', when=self.when(self.runs[0].when)))
            self.download_warning.config(text='\n'.join(notes))
        else:
            self.download_info.config(text=self.t('download_none'))
            self.download_warning.config(text='')
        (self.download_warning.grid if self.download_warning.cget('text') else self.download_warning.grid_remove)()
        self.download_button.config(text=self.t('download_stop' if self.busy == 'download' else 'download_button'))
        username, password = read_login()
        self.login_info.config(text=self.t('login_set', user=username) if username and password
                               else self.t('login_missing'))

        # 2. Workbook: the templates in the templates folder...
        names = [path.name for path in list_templates()]
        if self.template_name not in names:
            self.template_name = TEMPLATE_NAME if TEMPLATE_NAME in names or not names else names[0]
        self.template_box['values'] = names
        self.template_box.set(self.template_name)
        # ...and every complete download, then "download a new one".
        labels = []
        for index, run in enumerate(complete):
            label = self.t('choice_run', when=self.when(run.when), rows=self.number(run.rows))
            label += self.t('choice_newest') if index == 0 else ''
            label += self.t('choice_missing', n=run.missing) if run.missing else ''
            labels.append(label)
        self.source_options = [run.folder.name for run in complete] + [NEW_DOWNLOAD]
        self.source_box['values'] = labels + [self.t('choice_new')]
        if self.choice not in self.source_options:
            self.choice = self.source_options[0]
        self.source_box.current(self.source_options.index(self.choice))
        workbook = self.workbook
        self.workbook_info.config(text=self.t('excel_last', name=workbook.name) if workbook
                                  else self.t('excel_none'))

        # 3. Add-in
        installed = addin_installed()
        self.addin_info.config(text=self.t('addin_yes' if installed else 'addin_no'),
                               foreground='#2e7d32' if installed else '')
        self.addin_button.config(text=self.t('addin_again' if installed else 'addin_button'))

        # Status and details
        self.details_button.config(text=self.t('details_hide' if self.details else 'details_show'))
        (self.log_frame.grid if self.details else self.log_frame.grid_remove)()
        self.show_status()
        self.update_buttons()

    def update_buttons(self):
        idle = not self.busy
        self.download_button.state(['!disabled'] if idle or self.busy == 'download' else ['disabled'])
        for widget in (self.source_box, self.template_box, self.template_button,
                       self.login_button, self.addin_button):
            widget.state(['!disabled'] if idle else ['disabled'])
        self.build_button.state(['!disabled'] if idle and self.template.is_file() else ['disabled'])
        for widget in (self.open_button, self.reveal_button):
            widget.state(['!disabled'] if self.workbook else ['disabled'])
        (self.progress_frame.grid if self.busy else self.progress_frame.grid_remove)()

    def set_status(self, key=None, **values):
        self.status_text = (key, values) if key else None
        self.show_status()

    def show_status(self):
        if self.busy:
            text = self.t(self.BUSY_TEXT[self.busy]) + '…'
            if self.progress_note:
                text += '\n' + self.progress_note
        elif self.status_text:
            text = self.t(self.status_text[0], **self.status_text[1])
        else:
            text = self.t('ready')
        self.status.config(text=text)

    def set_progress(self, fraction, text=None):
        """Called on the GUI thread with a 0..1 estimate, or None when unknown."""
        self.percent = None if fraction is None else max(0, min(100, round(fraction * 100)))
        self.progress['value'] = self.percent or 0
        if text:
            if text.startswith('Downloading '):
                self.progress_note = self.t('p_downloading', name=text[len('Downloading '):])
            else:
                self.progress_note = self.t(PROGRESS[text]) if text in PROGRESS else text
            self.show_status()
        self.tick(reschedule=False)

    def tick(self, reschedule=True):
        """Update the elapsed-time counter once a second while busy."""
        if self.busy and self.started_at:
            seconds = int(datetime.now().timestamp() - self.started_at)
            elapsed = (f'{seconds // 3600}:{seconds // 60 % 60:02d}:{seconds % 60:02d}' if seconds >= 3600
                       else f'{seconds // 60}:{seconds % 60:02d}')
            percent = f'{self.percent} %  ·  ' if self.percent is not None else ''
            self.progress_text.config(text=f'{percent}{elapsed}')
        if reschedule:
            self.tick_timer = self.after(1000, self.tick)

    def stop_timers(self, event):
        """The window is closing: cancel the two repeating timers."""
        if event.widget is self:
            for timer in (self.pump_timer, self.tick_timer):
                try:
                    self.after_cancel(timer)
                except tk.TclError:
                    pass

    # ---- background tasks ----

    def start(self, kind, work, done=None, failed=None):
        """Run work() on a worker thread; done(result), or failed(error), runs back on the GUI thread."""
        if self.busy:
            return
        self.busy = kind
        self.task = task = object()
        self.started_at = datetime.now().timestamp()
        self.progress_note = {'download': self.t('p_signing_in'),
                              'install': self.t('mac_allow') if sys.platform == 'darwin' else ''}.get(kind, '')
        self.set_progress(0 if kind in ('download', 'build') else None)
        self.write_log(f'\n=== {tr("en", self.BUSY_TEXT[kind])} ({datetime.now():%H:%M:%S}) ===\n')
        self.refresh()

        def worker():
            try:
                self.messages.put(('done', (task, done, failed, work(), None)))
            except BaseException as error:  # KeyboardInterrupt included: report it, keep the app alive
                traceback.print_exc(file=sys.stdout)
                self.messages.put(('done', (task, done, failed, None, error)))

        self.worker = threading.Thread(target=worker, daemon=True)
        self.worker.start()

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
                    task, done, failed, result, error = payload
                    if task is not self.task:
                        # A stopped download finishing its last request: just show its saved files.
                        self.write_log('Stopped download has finished; its partial results are saved.\n')
                        self.refresh()
                        continue
                    self.task = None
                    self.busy = False
                    self.set_status(None if error else 'done')
                    self.refresh()
                    try:
                        if error:
                            (failed or self.failed)(error)
                        elif done:
                            done(result)
                    except Exception as problem:   # A broken follow-up must not stop the window working.
                        traceback.print_exc(file=sys.stdout)
                        self.failed(problem)
                    self.refresh()
        except queue.Empty:
            pass
        except Exception:   # Whatever happens, keep reading the workers' messages.
            traceback.print_exc(file=sys.__stderr__ or sys.stdout)
        finally:
            self.pump_timer = self.after(100, self.pump)

    def failed(self, error):
        """Tell the user about a failed task, in their language where the cause is known."""
        key = error_key(error)
        message = self.t(key) if key else self.t('e_generic', detail=str(error) or type(error).__name__)
        if key:
            self.set_status('s_failed', error=message)
        self.refresh()
        messagebox.showerror(APP_NAME, message, parent=self.root)
        if key == 'e_login':
            self.ask_login()

    def report_progress(self, fraction, text=None):
        """Thread-safe progress callback for the scripts."""
        self.messages.put(('progress', (fraction, text)))

    def write_log(self, text, remember=True):
        if remember:
            self.log_text += text
        self.log.configure(state='normal')
        self.log.insert('end', text)
        self.log.see('end')
        self.log.configure(state='disabled')

    # ---- actions ----

    def ask_login(self):
        dialog = LoginDialog(self.root, self.lang, read_login()[0])
        self.root.wait_window(dialog)
        if dialog.result:
            try:
                save_login(*dialog.result)
            except OSError as error:
                print(f'Could not save the login: {error}')
                messagebox.showerror(APP_NAME, self.t('e_login_save', path=ENV_FILE), parent=self.root)
                return None
            self.refresh()
        return dialog.result

    def download_clicked(self):
        if self.busy == 'download':
            self.stop_download()
        else:
            self.download()

    def download(self, then=None):
        """Download a new price list; then(run), if given, runs after a complete download."""
        username, password = read_login()
        if not (username and password):
            if not self.ask_login():
                return
            username, password = read_login()
        self.cancel = cancel = threading.Event()  # One per download, so a stopped one stays stopped.

        def work():
            DATA.mkdir(parents=True, exist_ok=True)
            return download_categories.run(username, password, output_root=DATA, cancel=cancel,
                                           progress=self.report_progress)

        def done(result):
            run = read_run(result[0])
            if not run or not run.complete:
                self.set_status()
                messagebox.showwarning(APP_NAME, self.t('m_download_empty'), parent=self.root)
                return
            self.choice = run.folder.name     # The new price list is the one to use now.
            self.set_status('s_downloaded', rows=self.number(run.rows))
            self.refresh()
            if then:
                then(run)
            elif run.missing:
                messagebox.showwarning(APP_NAME, self.t('m_download_missing', rows=self.number(run.rows),
                                                        n=run.missing), parent=self.root)

        self.start('download', work, done)

    def stop_download(self):
        """Stop at once as far as the user can see.

        A request already sent to Démos can't be interrupted, so the worker finishes it
        in the background, saves what it has, and its result is ignored (see pump).
        """
        self.cancel.set()
        self.task = None
        self.busy = False
        self.write_log('Stopped by user.\n')
        self.set_status('s_stopped')
        self.refresh()

    def create_excel(self):
        if self.choice == NEW_DOWNLOAD or not self.chosen_run():
            self.download(then=self.build_from)
        else:
            self.build_from(self.chosen_run())

    def build_from(self, run):
        """Create a workbook from the template and a complete download."""
        if run.missing and not messagebox.askyesno(
                APP_NAME, self.t('q_incomplete', when=self.when(run.when), n=run.missing), parent=self.root):
            return
        template = self.template
        output = update_workbook.default_output(template, DATA)

        def work():
            return update_workbook.update_workbook(template, run.csv, output, self.report_progress)

        def done(result):
            count, repeats, categories, _ = result
            print(f'Wrote {count:,} products ({repeats:,} repeated rows skipped) to {output}')
            self.set_status('s_created', name=output.name, count=self.number(count))
            self.refresh()

            def offer_to_open():
                if messagebox.askyesno(APP_NAME, self.t('q_open', name=output.name, count=self.number(count),
                                                        categories=len(categories)), parent=self.root):
                    self.open(output)

            if not addin_installed() and messagebox.askyesno(APP_NAME, self.t('q_install_first'),
                                                             parent=self.root):
                self.install_addin(then=offer_to_open)
            else:
                offer_to_open()

        self.start('build', work, done)

    def install_addin(self, then=None):
        """Install the add-in for Excel; then(), if given, runs afterwards whatever the outcome.

        It runs in the background because macOS may first ask the user whether this
        app may reach into Excel's folder, and waits for the answer.
        """
        then = then or (lambda: None)

        def done(where):
            print(f'Add-in installed: {where}')
            save_settings(addin_installed=excel_addin.manifest_info(excel_addin.hosted_manifest())[1])
            self.set_status()
            self.refresh()
            messagebox.showinfo(APP_NAME, self.t('addin_done')
                                + (self.t('addin_restart') if excel_addin.excel_is_running() else ''),
                                parent=self.root)
            then()

        def failed(error):
            if isinstance(error, excel_addin.ExcelNotFound):
                messagebox.showwarning(APP_NAME, self.t('addin_no_excel'), parent=self.root)
            elif isinstance(error, excel_addin.ManualInstall):
                # Show the saved file, and Excel's folder (or the nearest one above it that exists).
                self.open(error.manifest, show_in_folder=True)
                for folder in (error.folder, *error.folder.parents[:2]):
                    try:
                        if folder.is_dir():
                            self.open(folder)
                            break
                    except OSError:
                        continue
                messagebox.showinfo(APP_NAME, self.t('addin_manual', file=error.manifest.name,
                                                     folder=error.folder, name=error.folder.name),
                                    parent=self.root)
            else:
                self.failed(error)
            then()

        self.start('install', lambda: excel_addin.install(DATA), done, failed)

    def add_template(self):
        """Let the user pick any kalkulace workbook and keep a copy of it as a template.

        The copy goes through make_template: its price list is replaced by the sample
        products and macros are left out, so a filled or old workbook can be used.
        """
        chosen = filedialog.askopenfilename(parent=self.root, title=self.t('template_pick'),
                                            filetypes=[('Excel', '*.xlsx *.xlsm')])
        if not chosen:
            return
        source = Path(chosen)
        try:
            check_template(source)
        except Exception as error:
            messagebox.showerror(APP_NAME, self.t('e_template_invalid', detail=str(error) or type(error).__name__),
                                 parent=self.root)
            return
        # The copy is built under a hidden name in the templates folder itself (same disk), and
        # only a finished file is renamed into the list: no half-written template, and a
        # failure can never touch a template that is already there.
        TEMPLATES.mkdir(parents=True, exist_ok=True)
        staged = TEMPLATES / f'{STAGED_PREFIX}{os.getpid()}-{source.stem[:40]}.tmp'
        samples = BUNDLED_TEMPLATES / make_template.SAMPLE_CSV.name

        def work():
            try:
                staged.unlink(missing_ok=True)
                make_template.make_template(source, staged, samples)
                for _ in range(100):                  # Another window may take the name first: try the next one.
                    target = new_template_path(source.name)
                    try:
                        update_workbook.publish(staged, target)   # Never replaces a file.
                        return target
                    except FileExistsError:
                        make_template.make_template(source, staged, samples)   # publish() removed the staged copy
                raise FileExistsError(str(target))
            finally:
                staged.unlink(missing_ok=True)

        def done(target):
            self.set_status('s_template_added', name=target.name)
            self.select_template(target.name)

        def failed(error):
            messagebox.showerror(APP_NAME, self.t('e_template_invalid', detail=str(error) or type(error).__name__),
                                 parent=self.root)

        self.start('template', work, done, failed)

    def restore_template(self):
        names = ', '.join(sorted(path.name for path in BUNDLED_TEMPLATES.glob('*.xlsx')))
        if messagebox.askyesno(APP_NAME, self.t('q_restore', name=names), parent=self.root):
            failed = install_templates(replace=True)
            if failed:
                self.set_status('s_templates_locked', names=', '.join(failed))
            else:
                self.set_status('restored')
            self.select_template(TEMPLATE_NAME)


def main():
    if os.name == 'nt':
        try:  # Sharp text on high-DPI Windows screens.
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == '__main__':
    main()
