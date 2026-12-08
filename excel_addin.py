#!/usr/bin/env python3
"""The Excel add-in ("Urban Uhlíř Product Search") as seen from Python.

- hosted_manifest(): the add-in file Excel needs, pointing to the hosted panel.
- install(): puts that file where Excel on this computer looks for it.
- convert_part() / panel_parts(): turn a workbook into a macro-free .xlsx whose
  search panel opens with the file.

Only the standard library is used, so the add-in's publish workflow can import it.
"""
import os
import re
import subprocess
import sys
from pathlib import Path

# Where the panel (addin/web) is published. See .github/workflows/pages.yml.
ADDIN_URL = 'https://liorschifrin.github.io/urban-uhlir'
LOCAL_URL = 'https://localhost:3000'   # What addin/manifest.xml points to, for local testing.
BUNDLE = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent))
MANIFEST = BUNDLE / 'addin' / 'manifest.xml'
MANIFEST_NAME = 'urban-uhlir-product-search.xml'
# Excel for Mac reads sideloaded add-ins from this folder inside its own container.
MAC_FOLDER = Path.home() / 'Library/Containers/com.microsoft.Excel/Data/Documents/wef'
# Excel for Windows reads them from this registry key: value = path to a manifest.
WINDOWS_KEY = r'Software\Microsoft\Office\16.0\WEF\Developer'


class ExcelNotFound(RuntimeError):
    """Excel has never been opened on this Mac, so it has no folder for add-ins yet."""


class ManualInstall(RuntimeError):
    """The computer refused the install; the user can copy `manifest` into `folder` by hand."""

    def __init__(self, manifest, folder):
        super().__init__(f'Could not copy {manifest} into {folder}')
        self.manifest, self.folder = manifest, folder


# --------------------------------- manifest ---------------------------------

def hosted_manifest(url=ADDIN_URL, source=MANIFEST):
    """addin/manifest.xml with the panel served from url instead of localhost."""
    root = url.rstrip('/')
    origin = re.match(r'https://[^/]+', root)[0]
    text = Path(source).read_text(encoding='utf-8')
    text = re.sub(r'<!--.*?-->', f'<!-- The panel is served from {root}/ -->', text, count=1, flags=re.S)
    text = text.replace(f'<AppDomain>{LOCAL_URL}</AppDomain>', f'<AppDomain>{origin}</AppDomain>')
    return text.replace(LOCAL_URL, root)


def manifest_info(manifest):
    """(add-in id, version) from a manifest's text."""
    return (re.search(r'<Id>([^<]+)</Id>', manifest)[1].strip(),
            re.search(r'<Version>([^<]+)</Version>', manifest)[1].strip())


# ---------------------------------- install ---------------------------------

def windows_manifest_folder():
    return Path(os.environ.get('LOCALAPPDATA') or Path.home() / 'AppData' / 'Local') / 'Urban Uhlir'


def install(fallback_folder, manifest=None):
    """Install the add-in for this user and return where the manifest was put.

    Excel must be restarted afterwards. fallback_folder is where the manifest is
    saved when it can't be put in place, for ManualInstall.
    """
    manifest = manifest or hosted_manifest()
    addin_id, _ = manifest_info(manifest)
    if sys.platform == 'darwin':
        try:
            excel_seen = MAC_FOLDER.parents[2].is_dir()   # .../Containers/com.microsoft.Excel
        except OSError:
            excel_seen = True   # Not allowed to look: writing below settles it.
        if not excel_seen:
            raise ExcelNotFound('Excel has not been opened on this Mac yet.')
        target = MAC_FOLDER / MANIFEST_NAME
        try:
            MAC_FOLDER.mkdir(parents=True, exist_ok=True)
            for other in MAC_FOLDER.glob('*.xml'):   # An earlier copy of this add-in under another name.
                if other != target and f'<Id>{addin_id}</Id>' in other.read_text(encoding='utf-8', errors='replace'):
                    other.unlink()
            target.write_text(manifest, encoding='utf-8')
        except OSError as error:   # macOS privacy: "access data from other apps" was not allowed
            saved = Path(fallback_folder) / MANIFEST_NAME
            saved.parent.mkdir(parents=True, exist_ok=True)
            saved.write_text(manifest, encoding='utf-8')
            raise ManualInstall(saved, MAC_FOLDER) from error
        return target
    if os.name == 'nt':
        import winreg
        target = windows_manifest_folder() / MANIFEST_NAME
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(manifest, encoding='utf-8')
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, WINDOWS_KEY) as key:
            winreg.SetValueEx(key, addin_id, 0, winreg.REG_SZ, str(target))
        return target
    raise RuntimeError('The add-in can only be installed on Windows and Mac.')


def installed_on_windows(manifest=None):
    """Windows only: is the add-in registered, with its manifest still on disk?"""
    import winreg
    addin_id, _ = manifest_info(manifest or hosted_manifest())
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, WINDOWS_KEY) as key:
            return Path(winreg.QueryValueEx(key, addin_id)[0]).is_file()
    except OSError:
        return False


def excel_is_running():
    """True when Excel is open, so the user must restart it to see the add-in."""
    try:
        if sys.platform == 'darwin':
            return subprocess.run(['pgrep', '-x', 'Microsoft Excel'], capture_output=True).returncode == 0
        if os.name == 'nt':
            out = subprocess.run(['tasklist', '/FI', 'IMAGENAME eq EXCEL.EXE', '/NH'], capture_output=True,
                                 text=True, creationflags=0x08000000).stdout   # no console window
            return 'EXCEL.EXE' in out.upper()
    except OSError:
        pass
    return False


# ----------------------- workbook: no macros, panel opens -----------------------

XLSX_MAIN = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
MACRO_MAIN = re.compile(r'application/vnd\.ms-excel\.(?:sheet|template)\.macroEnabled\.main\+xml')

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


def convert_part(name, data, panel=True):
    """One file of a workbook on its way into a macro-free .xlsx.

    Returns the bytes to store, or None to leave the file out. Macros and any
    add-in reference saved by Excel are dropped; with panel=True the result
    declares the parts from panel_parts(), which the caller must add.
    """
    if name.startswith(('xl/vbaProject', 'xl/webextensions/')):
        return None
    if name == '[Content_Types].xml':
        text = MACRO_MAIN.sub(XLSX_MAIN, data.decode('utf-8'))
        text = re.sub(r'<Default [^>]*ContentType="application/vnd\.ms-office\.vbaProject"[^>]*/>', '', text)
        text = re.sub(r'<Override [^>]*PartName="/xl/(?:webextensions/|vbaProject)[^"]*"[^>]*/>', '', text)
        if panel:
            text = text.replace('</Types>', CONTENT_TYPES_ADD + '</Types>')
        return text.encode('utf-8')
    if name == 'xl/_rels/workbook.xml.rels':
        return re.sub(r'<Relationship [^>]*relationships/vbaProject"[^>]*/>', '',
                      data.decode('utf-8')).encode('utf-8')
    if name == '_rels/.rels':
        text = re.sub(r'<Relationship [^>]*relationships/webextensiontaskpanes"[^>]*/>', '', data.decode('utf-8'))
        if panel:
            text = text.replace('</Relationships>', ROOT_REL_ADD + '</Relationships>')
        return text.encode('utf-8')
    if name == 'docProps/core.xml':   # No personal names in a file that gets passed around.
        text = re.sub(r'<dc:creator>[^<]*</dc:creator>', '<dc:creator></dc:creator>', data.decode('utf-8'))
        text = re.sub(r'<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', '<cp:lastModifiedBy></cp:lastModifiedBy>', text)
        return text.encode('utf-8')
    return data


def panel_parts(manifest=None):
    """{file name: bytes} that make the add-in's panel open with the workbook."""
    addin_id, version = manifest_info(manifest or hosted_manifest())
    return {
        'xl/webextensions/taskpanes.xml': TASKPANES_XML.encode('utf-8'),
        'xl/webextensions/_rels/taskpanes.xml.rels': TASKPANES_RELS.encode('utf-8'),
        'xl/webextensions/webextension1.xml':
            WEBEXTENSION_XML.format(guid=addin_id.upper(), id=addin_id, version=version).encode('utf-8'),
    }


if __name__ == '__main__':
    if sys.argv[1:] == ['manifest']:
        sys.stdout.write(hosted_manifest())
    elif sys.argv[1:] == ['install']:
        print(f'Installed: {install(Path.cwd())}\nRestart Excel to see the add-in.')
    else:
        print('Usage: python excel_addin.py manifest | install', file=sys.stderr)
        sys.exit(1)
