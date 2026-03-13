# SPTreeSize.spec – PyInstaller Build-Konfiguration
# Erstellt eine einzelne Windows EXE (onefile) mit eingebettetem Icon
#
# Build-Befehl:
#   pyinstaller SPTreeSize.spec --noconfirm
#
# Voraussetzungen:
#   pip install pyinstaller
#   (PySide6, msal, openpyxl müssen installiert sein)

import sys
from pathlib import Path

block_cipher = None
ROOT = Path(SPECPATH)

a = Analysis(
    ['app.py'],
    pathex=[str(ROOT)],
    binaries=[],
    datas=[
        # PowerShell-Scripts werden neben der EXE abgelegt
        (str(ROOT / 'scripts' / '*.ps1'), 'scripts'),
        # .env.example als Vorlage mitliefern
        (str(ROOT / '.env.example'), '.'),
    ],
    hiddenimports=[
        'msal',
        'msal.application',
        'msal.token_cache',
        'openpyxl',
        'PySide6.QtCore',
        'PySide6.QtGui',
        'PySide6.QtWidgets',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'pandas', 'numpy', 'matplotlib', 'scipy',
        'tkinter', 'unittest', 'email', 'html',
        'http', 'urllib', 'xmlrpc',
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='SPTreeSize',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,           # Kein Konsolenfenster
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    # icon='resources/icon.ico',   # Icon einkommentieren sobald vorhanden
    version_file=None,
)
