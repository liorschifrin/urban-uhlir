#!/usr/bin/env python3
"""Build the desktop app with PyInstaller: dist/Demos Katalog.app (Mac) or dist/Demos Katalog/ (Windows).

Run on each platform you want an app for; PyInstaller cannot cross-build.
Requires: python -m pip install -r requirements.txt -r requirements-dev.txt
"""
import os
from pathlib import Path

import PyInstaller.__main__

HERE = Path(__file__).resolve().parent
NAME = 'Demos Katalog'

if __name__ == '__main__':
    os.chdir(HERE)
    PyInstaller.__main__.run([
        'app.py',
        '--name', NAME,
        '--windowed',            # No terminal window; a .app bundle on Mac.
        '--noconfirm',
        '--clean',
        # Templates and the sample products ship inside the app; on first launch the
        # templates are copied to Documents/Urban Uhlir/Templates.
        '--add-data', f'excel{os.pathsep}excel',
        '--osx-bundle-identifier', 'com.urbanuhlir.demoskatalog',
    ])
