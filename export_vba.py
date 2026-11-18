#!/usr/bin/env python3
"""Export the workbook's VBA modules to vba/ as text, so they can be read and diffed in git.

Run this after changing macros in Excel. To change a macro, edit the file in vba/
and bring it back into Excel (see README.md); this script only reads the workbook.
Requires oletools: python -m pip install -r requirements-dev.txt
"""
import argparse
import sys
from pathlib import Path

try:
    from oletools.olevba import VBA_Parser
except ImportError:
    VBA_Parser = None

HERE = Path(__file__).resolve().parent
WORKBOOK = HERE / 'excel' / 'Example Search Enabled.xlsm'
VBA_FOLDER = HERE / 'vba'


def export_modules(workbook, folder):
    """Replace folder's .bas/.cls/.frm files with the workbook's current modules."""
    parser = VBA_Parser(str(workbook))
    try:
        if not parser.detect_vba_macros():
            raise RuntimeError(f'{workbook.name} contains no VBA macros.')
        modules = {name: code for _, _, name, code in parser.extract_macros()}
    finally:
        parser.close()

    folder.mkdir(exist_ok=True)
    for old in folder.glob('*'):
        if old.suffix.lower() in ('.bas', '.cls', '.frm'):
            old.unlink()  # Modules deleted in Excel disappear from git too.
    for name, code in sorted(modules.items()):
        # The VBA editor expects Windows line endings when importing.
        text = '\r\n'.join(code.splitlines()) + '\r\n'
        (folder / name).write_bytes(text.encode('cp1252', errors='strict'))
    return modules


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path, nargs='?', default=WORKBOOK)
    parser.add_argument('--folder', type=Path, default=VBA_FOLDER)
    args = parser.parse_args()
    if VBA_Parser is None:
        raise RuntimeError('Install oletools first: python -m pip install -r requirements-dev.txt')
    print(f'Exporting VBA from {args.workbook.name} to {args.folder}:')
    for name in sorted(export_modules(args.workbook, args.folder)):
        print(f'  {name}')


if __name__ == '__main__':
    try:
        main()
    except Exception as error:
        print(f'Error: {error}', file=sys.stderr)
        sys.exit(1)
