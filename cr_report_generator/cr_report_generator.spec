# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

# ============================================================================
# Files to bundle inside the EXE (extracted at runtime via sys._MEIPASS)
# ============================================================================
added_files = [
    ('pm_bulk.py',          '.'),   # Core processing script
    ('config_manager.py',   '.'),   # Config helper used by pm_bulk.py
    ('performance_history.py', '.'), # Performance tracking module (NEW)
    ('nokia_logo.png',      '.'),   # Nokia brand logo (displayed in header)
]

a = Analysis(
    ['pm_bulk_gui.py'],
    pathex=[],
    binaries=[],
    datas=added_files,
    hiddenimports=[
        # --- GUI ---
        'tkinter',
        'tkinter.ttk',
        'tkinter.scrolledtext',
        'tkinter.filedialog',
        'tkinter.messagebox',
        'subprocess',
        'threading',
        'runpy',
        'json',
        'datetime',
        'io',
        'contextlib',
        'base64',
        # Pillow - for loading/resizing nokia_logo.png
        'PIL',
        'PIL.Image',
        'PIL.ImageTk',
        # tkcalendar - for date picker widget
        'tkcalendar',
        # --- pm_bulk.py dependencies ---
        'pandas',
        'numpy',
        'openpyxl',
        'requests',
        'msal',
        'win32com',
        'win32com.client',
        'pywintypes',
        'pythoncom',
        'xlrd',
        'warnings',
        'argparse',
        're',
        'shutil',
        # --- Additional ---
        'pkg_resources.py2_warn',
        'numpy.core._dtype_ctypes',
        'openpyxl.cell._writer',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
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
    name='CR_Report_Generator',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,               # No console window - pure GUI app
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,                   # Set to 'nokia_icon.ico' if you have one
)
