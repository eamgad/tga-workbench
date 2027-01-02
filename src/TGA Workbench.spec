# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for TGA Workbench.

The exe carries the version the program itself declares: APP_VERSION in
kinetics_about.py is read here, so the file is built as "TGA Workbench
<version>.exe" and a new version needs no edit to this file or the workflow.
"""

import re
from pathlib import Path

_about = Path(SPECPATH) / "kinetics_about.py"
APP_VERSION = re.search(r'^APP_VERSION\s*=\s*"([^"]+)"',
                        _about.read_text(encoding="utf-8"), re.M).group(1)
EXE_NAME = f"TGA Workbench {APP_VERSION}"

a = Analysis(
    ['kinetics_app.py'],
    pathex=[],
    binaries=[],
    datas=[('KM.pdf', '.'),
           ('assets/tga-workbench-presentation.pptx', 'assets')],
    hiddenimports=['openpyxl', 'et_xmlfile'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name=EXE_NAME,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
