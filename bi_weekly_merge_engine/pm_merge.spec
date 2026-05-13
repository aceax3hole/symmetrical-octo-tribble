# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

# ============================================================================
# Files to bundle inside the EXE
# ============================================================================
added_files = [
    ('pm_merge_engine.py', '.'),   # Backend processing engine
    ('nokia_logo.png',     '.'),   # Nokia brand logo
]

a = Analysis(
    ['pm_merge_gui.py'],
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
        'threading',
        'runpy',
        'json',
        'datetime',
        'io',
        'contextlib',
        # Pillow - Nokia logo rendering
        'PIL',
        'PIL.Image',
        'PIL.ImageTk',
        # --- pm_merge_engine.py dependencies ---
        'pandas',
        'numpy',
        'openpyxl',
        'openpyxl.styles',
        'openpyxl.utils',
        'openpyxl.cell._writer',
        'warnings',
        'argparse',
        're',
        'shutil',
        # --- Additional ---
        'numpy.core._dtype_ctypes',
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
    name='PM_Merge_Tool',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,              # Pure GUI — no console window
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,                  # Set to 'nokia_icon.ico' if available
)
