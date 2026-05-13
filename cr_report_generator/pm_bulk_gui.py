"""
Nokia CR Status Report Generator - GUI Version
Nokia-branded interface for generating and managing CR status reports
"""

import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox, filedialog
import subprocess
import sys
import os
import threading
import runpy
import json
import base64
import io
import re
import time
from datetime import datetime

# Try to import tkcalendar, but don't fail if not available
try:
    from tkcalendar import DateEntry
    TKCALENDAR_AVAILABLE = True
except ImportError:
    TKCALENDAR_AVAILABLE = False

# ============================================================================
# NOKIA BRAND COLORS (Nokia ASE Palette)
# ============================================================================
NOKIA_BLUE       = '#005AFF'
NOKIA_DARK       = '#001135'
NOKIA_GREY_BG    = '#F9F9F9'
NOKIA_GREY_LIGHT = '#EBEBEB'
NOKIA_GREY_MED   = '#CCCCCC'
NOKIA_GREY_DARK  = '#757575'
NOKIA_WHITE      = '#FFFFFF'
NOKIA_BLACK      = '#1D1D1B'

# ============================================================================
# NOKIA LOGO (embedded as base64 PNG so it works inside the frozen EXE)
# This is a placeholder - replaced at build time by embed_logo.py or
# loaded from the bundled nokia_logo.png file at runtime.
# ============================================================================
NOKIA_LOGO_B64 = None  # Will be loaded at runtime from bundled file

def load_nokia_logo(target_height=48):
    """
    Load Nokia logo PNG scaled to target_height.
    Tries Pillow first (handles any PNG), then falls back to tk.PhotoImage.
    Returns a tk-compatible image object, or None if logo can't be loaded.
    """
    search_dirs = []
    if getattr(sys, 'frozen', False):
        search_dirs.append(sys._MEIPASS)
        search_dirs.append(os.path.dirname(sys.executable))
    else:
        search_dirs.append(os.path.dirname(os.path.abspath(__file__)))

    logo_path = None
    for d in search_dirs:
        candidate = os.path.join(d, 'nokia_logo.png')
        if os.path.isfile(candidate):
            logo_path = candidate
            break

    if logo_path is None:
        return None

    # ── Try Pillow (best quality, handles all PNGs) ──────────────────────────
    try:
        from PIL import Image, ImageTk
        img = Image.open(logo_path)
        # Scale to target_height, preserve aspect ratio
        w, h = img.size
        new_w = int(w * target_height / h)
        img = img.resize((new_w, target_height), Image.LANCZOS)
        return ImageTk.PhotoImage(img)
    except ImportError:
        pass  # Pillow not installed, try native tk below
    except Exception:
        pass

    # ── Fallback: tk.PhotoImage with subsample ───────────────────────────────
    try:
        raw = tk.PhotoImage(file=logo_path)
        h = raw.height()
        if h > target_height:
            factor = max(1, round(h / target_height))
            raw = raw.subsample(factor, factor)
        return raw
    except Exception:
        pass

    return None


# ============================================================================
# HELPER: locate the config file next to the EXE / script
# ============================================================================
def get_config_path():
    if getattr(sys, 'frozen', False):
        base = os.path.dirname(sys.executable)
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, 'cr_report_config.json')


def get_app_base_dir():
    """Return the directory that contains the EXE (or script during dev)."""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


# ============================================================================
# SETUP WIZARD
# ============================================================================
class SetupWizard(tk.Toplevel):
    """First-run wizard to configure all required paths."""

    def __init__(self, parent, config, save_callback):
        super().__init__(parent)
        self.parent       = parent
        self.config       = config
        self.save_callback = save_callback
        self.result       = False

        self.title("Nokia CR Report Generator - First Time Setup")
        self.geometry("780x820")
        self.resizable(False, False)
        self.grab_set()
        self.configure(bg=NOKIA_GREY_BG)

        # Center over parent
        self.update_idletasks()
        px = parent.winfo_rootx() + (parent.winfo_width()  - 780) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - 820) // 2
        self.geometry(f"780x820+{px}+{py}")

        self._build()

    # ------------------------------------------------------------------
    def _build(self):
        # ---- Blue Header ----
        hdr = tk.Frame(self, bg=NOKIA_BLUE, height=70)
        hdr.pack(fill=tk.X)
        hdr.pack_propagate(False)

        tk.Label(
            hdr,
            text="First Time Setup",
            font=('Segoe UI', 16, 'bold'),
            fg=NOKIA_WHITE, bg=NOKIA_BLUE
        ).pack(side=tk.LEFT, padx=20, pady=15)

        tk.Label(
            hdr,
            text="Configure your SharePoint folder paths",
            font=('Segoe UI', 10),
            fg='#AACCFF', bg=NOKIA_BLUE
        ).pack(side=tk.LEFT, padx=5, pady=15)

        # ---- Intro ----
        intro_frame = tk.Frame(self, bg=NOKIA_GREY_LIGHT, bd=0)
        intro_frame.pack(fill=tk.X, padx=0, pady=0)
        tk.Label(
            intro_frame,
            text=(
                "  Welcome!  Please configure the paths to your Nokia SharePoint folders below.\n"
                "  These settings will be saved and used for all future report runs."
            ),
            font=('Segoe UI', 9),
            fg=NOKIA_BLACK, bg=NOKIA_GREY_LIGHT,
            justify=tk.LEFT
        ).pack(anchor=tk.W, padx=15, pady=10)

        # ---- SharePoint Sync Instructions ----
        sync_outer = tk.Frame(self, bg=NOKIA_GREY_BG)
        sync_outer.pack(fill=tk.X, padx=15, pady=(6, 2))

        sync_title = tk.Label(
            sync_outer,
            text="Step 1 \u2014 Sync SharePoint Folders to your PC",
            font=('Segoe UI', 9, 'bold'),
            fg=NOKIA_BLUE, bg=NOKIA_GREY_BG
        )
        sync_title.pack(anchor=tk.W)

        sync_desc = tk.Label(
            sync_outer,
            text=(
                "Open each SharePoint folder below in your browser, click  "
                "\"Sync\"  (or  \"Add shortcut to OneDrive\")  to sync it locally,\n"
                "then use  Browse...  in Step 2 to point to the synced local folder."
            ),
            font=('Segoe UI', 8),
            fg=NOKIA_GREY_DARK, bg=NOKIA_GREY_BG,
            justify=tk.LEFT
        )
        sync_desc.pack(anchor=tk.W, pady=(1, 5))

        # SharePoint folder links
        SP_FOLDERS = [
            (
                "\U0001f4c1  PM Update Reports",
                "https://nokianam.sharepoint.com/sites/NationalTMOProgram/Shared%20Documents/Forms/AllItems.aspx"
                "?id=%2Fsites%2FNationalTMOProgram%2FShared%20Documents%2F11%2E%20Change%20Management%2FPM%20Update%20Reports"
                "&viewid=fe134c3e%2D4a49%2D4722%2D89b9%2D1dc78d9c9904"
                "&csf=1&ovuser=5d471751%2D9675%2D428d%2D917b%2D70f44f9630b0%2Cchristopher%2E1%2Ejustin%40nokia%2Ecom"
                "&OR=Teams%2DHL&CT=1747066506294"
                "&clickparams=eyJBcHBOYW1lIjoiVGVhbXMtRGVza3RvcCIsIkFwcFZlcnNpb24iOiI0OS8yNTA0MTcxOTMwOSIsIkhhc0ZlZGVyYXRlZFVzZXIiOmZhbHNlfQ%3D%3D"
                "&CID=43779da1%2D5030%2D8000%2Dbfa3%2Da48343a7c7f1&cidOR=SPO"
                "&FolderCTID=0x0120003E7F5846BAB99B43A02F042E5667C494"
            ),
            (
                "\U0001f4c1  PM Contacts",
                "https://nokianam.sharepoint.com/sites/NationalTMOProgram/Shared%20Documents/Forms/AllItems.aspx"
                "?id=%2Fsites%2FNationalTMOProgram%2FShared%20Documents%2F11%2E%20Change%20Management%2FPM%20Contacts%20List"
                "&viewid=fe134c3e%2D4a49%2D4722%2D89b9%2D1dc78d9c9904"
                "&csf=1&ovuser=5d471751%2D9675%2D428d%2D917b%2D70f44f9630b0%2Cchristopher%2E1%2Ejustin%40nokia%2Ecom"
                "&OR=Teams%2DHL&CT=1747066506294"
                "&clickparams=eyJBcHBOYW1lIjoiVGVhbXMtRGVza3RvcCIsIkFwcFZlcnNpb24iOiI0OS8yNTA0MTcxOTMwOSIsIkhhc0ZlZGVyYXRlZFVzZXIiOmZhbHNlfQ%3D%3D"
                "&CID=43779da1%2D5030%2D8000%2Dbfa3%2Da48343a7c7f1&cidOR=SPO"
                "&FolderCTID=0x0120003E7F5846BAB99B43A02F042E5667C494"
            ),
            (
                "\U0001f4c1  Custom Data for Reporting",
                "https://nokianam.sharepoint.com/sites/NationalTMOProgram/Shared%20Documents/Forms/AllItems.aspx"
                "?FolderCTID=0x0120003E7F5846BAB99B43A02F042E5667C494"
                "&id=%2Fsites%2FNationalTMOProgram%2FShared%20Documents%2F05%2E1%2E%20%20Reporting%2FCustom%20data%20for%20reporting%20purposes"
            ),
            (
                "\U0001f4c1  All Years Archive",
                "https://nokianam.sharepoint.com/sites/namcrt-mobile/Dashboards/Forms/AllItems.aspx"
            ),
        ]

        links_frame = tk.Frame(sync_outer, bg=NOKIA_GREY_LIGHT, relief=tk.SOLID, bd=1)
        links_frame.pack(fill=tk.X, pady=(0, 4))

        for label_text, url in SP_FOLDERS:
            row = tk.Frame(links_frame, bg=NOKIA_GREY_LIGHT)
            row.pack(fill=tk.X, padx=8, pady=3)

            lbl = tk.Label(
                row,
                text=label_text,
                font=('Segoe UI', 9, 'underline'),
                fg=NOKIA_BLUE, bg=NOKIA_GREY_LIGHT,
                cursor='hand2'
            )
            lbl.pack(side=tk.LEFT)

            open_btn = tk.Button(
                row,
                text="Open in Browser \u2197",
                font=('Segoe UI', 8),
                fg=NOKIA_WHITE, bg=NOKIA_BLUE,
                activebackground=NOKIA_DARK, activeforeground=NOKIA_WHITE,
                relief=tk.FLAT, padx=8, pady=1,
                cursor='hand2',
                command=lambda u=url: __import__('webbrowser').open(u)
            )
            open_btn.pack(side=tk.RIGHT, padx=(4, 0))

            # Also make the label itself clickable
            lbl.bind("<Button-1>", lambda e, u=url: __import__('webbrowser').open(u))

        step2_lbl = tk.Label(
            sync_outer,
            text="Step 2 \u2014 Set the synced local folder paths below",
            font=('Segoe UI', 9, 'bold'),
            fg=NOKIA_BLUE, bg=NOKIA_GREY_BG
        )
        step2_lbl.pack(anchor=tk.W, pady=(4, 0))

        ttk.Separator(sync_outer, orient='horizontal').pack(fill=tk.X, pady=(4, 0))

        # ---- Scrollable path entries ----
        canvas_frame = tk.Frame(self, bg=NOKIA_GREY_BG)
        canvas_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        canvas   = tk.Canvas(canvas_frame, bg=NOKIA_GREY_BG, highlightthickness=0)
        scrollbar = ttk.Scrollbar(canvas_frame, orient="vertical", command=canvas.yview)
        self.scroll_frame = tk.Frame(canvas, bg=NOKIA_GREY_BG)

        self.scroll_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=self.scroll_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # Path fields definition
        paths = self.config.get('paths', {})
        self.path_vars = {}

        self._section("SharePoint Synced Folders")
        self._path_row("custom_data_dir",    "Custom Data Directory",      paths, is_dir=True)
        self._path_row("pm_contacts_dir",    "PM Contacts Directory",       paths, is_dir=True)
        self._path_row("all_years_dir",      "All Years Archive Directory", paths, is_dir=True)
        self._path_row("pm_reports_base_dir","PM Reports Base Directory",   paths, is_dir=True)

        self._section("Template Files (auto-detected from PM Reports Base)")
        self._path_row("pm_workbook_template","PM Workbook Template (.xlsm)",      paths, is_dir=False)
        self._path_row("biweekly_template",   "Bi-Weekly Meeting Template (.xlsm)", paths, is_dir=False)

        self._section("Output Directories (auto-detected from PM Reports Base)")
        self._path_row("default_output_dir",    "Master Output Directory",    paths, is_dir=True)
        self._path_row("unfiltered_output_dir", "Unfiltered Output Directory", paths, is_dir=True)

        # ---- Buttons ----
        btn_frame = tk.Frame(self, bg=NOKIA_GREY_BG)
        btn_frame.pack(fill=tk.X, padx=15, pady=10)

        tk.Button(
            btn_frame,
            text="Cancel",
            command=self.destroy,
            font=('Segoe UI', 10),
            bg=NOKIA_GREY_MED, fg=NOKIA_BLACK,
            relief=tk.FLAT, padx=20, pady=8,
            cursor='hand2'
        ).pack(side=tk.RIGHT, padx=(5, 0))

        tk.Button(
            btn_frame,
            text="Save & Continue",
            command=self._save,
            font=('Segoe UI', 10, 'bold'),
            bg=NOKIA_BLUE, fg=NOKIA_WHITE,
            activebackground=NOKIA_DARK, activeforeground=NOKIA_WHITE,
            relief=tk.FLAT, padx=20, pady=8,
            cursor='hand2'
        ).pack(side=tk.RIGHT)

        tk.Button(
            btn_frame,
            text="Auto-Detect Paths",
            command=self._auto_detect,
            font=('Segoe UI', 10),
            bg=NOKIA_GREY_LIGHT, fg=NOKIA_BLUE,
            relief=tk.FLAT, padx=20, pady=8,
            cursor='hand2'
        ).pack(side=tk.LEFT)

    # ------------------------------------------------------------------
    def _section(self, title):
        f = tk.Frame(self.scroll_frame, bg=NOKIA_BLUE, height=26)
        f.pack(fill=tk.X, padx=5, pady=(10, 2))
        f.pack_propagate(False)
        tk.Label(
            f, text=f"  {title}",
            font=('Segoe UI', 9, 'bold'),
            fg=NOKIA_WHITE, bg=NOKIA_BLUE
        ).pack(anchor=tk.W, padx=5, pady=4)

    def _path_row(self, key, label, paths, is_dir=True):
        row = tk.Frame(self.scroll_frame, bg=NOKIA_GREY_BG)
        row.pack(fill=tk.X, padx=10, pady=2)

        tk.Label(
            row, text=label,
            font=('Segoe UI', 9),
            fg=NOKIA_BLACK, bg=NOKIA_GREY_BG,
            width=35, anchor=tk.W
        ).pack(side=tk.LEFT)

        var = tk.StringVar(value=paths.get(key, ''))
        self.path_vars[key] = var

        entry = tk.Entry(
            row, textvariable=var,
            font=('Segoe UI', 9),
            bg=NOKIA_WHITE, fg=NOKIA_BLACK,
            relief=tk.SOLID, bd=1
        )
        entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))

        cmd = (lambda k=key, d=is_dir: self._browse(k, d))
        tk.Button(
            row, text="Browse...",
            command=cmd,
            font=('Segoe UI', 9),
            bg=NOKIA_GREY_LIGHT, fg=NOKIA_BLUE,
            relief=tk.FLAT, padx=8, pady=2,
            cursor='hand2'
        ).pack(side=tk.LEFT)

    def _browse(self, key, is_dir):
        if is_dir:
            path = filedialog.askdirectory(title=f"Select {key}")
        else:
            path = filedialog.askopenfilename(
                title=f"Select {key}",
                filetypes=[("Excel files", "*.xlsm *.xlsx"), ("All files", "*.*")]
            )
        if path:
            self.path_vars[key].set(path)
            self._maybe_auto_fill_templates(key, path)

    def _maybe_auto_fill_templates(self, key, path):
        """When PM Reports Base is set, auto-fill derived paths."""
        if key == 'pm_reports_base_dir':
            tmpl_dir = os.path.join(path, 'Data', 'Templates')
            master_dir = os.path.join(path, 'Data', 'Master')
            unfiltered_dir = os.path.join(path, 'Data', 'Master Unfiltered')

            pm_tmpl = os.path.join(tmpl_dir, 'PM_Workbook_Template.xlsm')
            bw_tmpl = os.path.join(tmpl_dir, 'Bi_Weekly_Meeting_Template.xlsm')

            if os.path.isfile(pm_tmpl):
                self.path_vars['pm_workbook_template'].set(pm_tmpl)
            if os.path.isfile(bw_tmpl):
                self.path_vars['biweekly_template'].set(bw_tmpl)
            if os.path.isdir(master_dir):
                self.path_vars['default_output_dir'].set(master_dir)
            if os.path.isdir(unfiltered_dir):
                self.path_vars['unfiltered_output_dir'].set(unfiltered_dir)

    def _auto_detect(self):
        """Try to find Nokia SharePoint folders automatically."""
        import glob
        user_home = os.path.expanduser('~')
        nokia_patterns = [
            os.path.join(user_home, 'Nokia', 'National TMO Program*'),
            os.path.join(user_home, 'OneDrive - Nokia', '*'),
        ]
        found = {}
        for pattern in nokia_patterns:
            for d in glob.glob(pattern):
                name = os.path.basename(d).lower()
                if 'custom data' in name and 'custom_data_dir' not in found:
                    found['custom_data_dir'] = d
                if 'pm contacts' in name and 'pm_contacts_dir' not in found:
                    found['pm_contacts_dir'] = d
                if 'pm update reports' in name and 'pm_reports_base_dir' not in found:
                    found['pm_reports_base_dir'] = d
                if 'all years' in name and 'all_years_dir' not in found:
                    found['all_years_dir'] = d

        # Apply found paths
        for key, val in found.items():
            self.path_vars[key].set(val)
            self._maybe_auto_fill_templates(key, val)

        if found:
            messagebox.showinfo(
                "Auto-Detect",
                f"Found {len(found)} paths automatically.\nPlease review and adjust as needed.",
                parent=self
            )
        else:
            messagebox.showwarning(
                "Auto-Detect",
                "Could not auto-detect Nokia folders.\nPlease browse and set paths manually.",
                parent=self
            )

    def _save(self):
        if 'paths' not in self.config:
            self.config['paths'] = {}
        for key, var in self.path_vars.items():
            self.config['paths'][key] = var.get().strip()

        if 'settings' not in self.config:
            self.config['settings'] = {}
        self.config['settings']['setup_completed'] = True

        self.save_callback(self.config)
        self.result = True
        self.destroy()


# ============================================================================
# SETTINGS DIALOG
# ============================================================================
class SettingsDialog(tk.Toplevel):
    """Full settings editor (paths + preferences)."""

    def __init__(self, parent, config, save_callback):
        super().__init__(parent)
        self.parent        = parent
        self.config        = json.loads(json.dumps(config))   # deep copy
        self.save_callback = save_callback
        self.result        = False

        self.title("Settings - Nokia CR Report Generator")
        self.geometry("760x600")
        self.resizable(False, False)
        self.grab_set()
        self.configure(bg=NOKIA_GREY_BG)

        px = parent.winfo_rootx() + (parent.winfo_width()  - 760) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - 600) // 2
        self.geometry(f"760x600+{px}+{py}")

        self._build()

    # ------------------------------------------------------------------
    def _build(self):
        # Blue header
        hdr = tk.Frame(self, bg=NOKIA_BLUE, height=60)
        hdr.pack(fill=tk.X)
        hdr.pack_propagate(False)
        tk.Label(
            hdr, text="Settings",
            font=('Segoe UI', 15, 'bold'),
            fg=NOKIA_WHITE, bg=NOKIA_BLUE
        ).pack(side=tk.LEFT, padx=20, pady=12)
        tk.Label(
            hdr, text="Configure paths and preferences",
            font=('Segoe UI', 10),
            fg='#AACCFF', bg=NOKIA_BLUE
        ).pack(side=tk.LEFT, pady=12)

        # Notebook tabs
        nb = ttk.Notebook(self)
        nb.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        paths_tab    = tk.Frame(nb, bg=NOKIA_GREY_BG)
        settings_tab = tk.Frame(nb, bg=NOKIA_GREY_BG)
        nb.add(paths_tab,    text='  Folder Paths  ')
        nb.add(settings_tab, text='  Preferences   ')

        self._build_paths_tab(paths_tab)
        self._build_settings_tab(settings_tab)

        # Buttons
        btn_frame = tk.Frame(self, bg=NOKIA_GREY_BG)
        btn_frame.pack(fill=tk.X, padx=15, pady=8)

        tk.Button(
            btn_frame, text="Cancel",
            command=self.destroy,
            font=('Segoe UI', 10),
            bg=NOKIA_GREY_MED, fg=NOKIA_BLACK,
            relief=tk.FLAT, padx=18, pady=7, cursor='hand2'
        ).pack(side=tk.RIGHT, padx=(5, 0))

        tk.Button(
            btn_frame, text="Save Settings",
            command=self._save,
            font=('Segoe UI', 10, 'bold'),
            bg=NOKIA_BLUE, fg=NOKIA_WHITE,
            activebackground=NOKIA_DARK, activeforeground=NOKIA_WHITE,
            relief=tk.FLAT, padx=18, pady=7, cursor='hand2'
        ).pack(side=tk.RIGHT)

    # ------------------------------------------------------------------
    def _build_paths_tab(self, parent):
        # Scrollable area
        canvas = tk.Canvas(parent, bg=NOKIA_GREY_BG, highlightthickness=0)
        sb     = ttk.Scrollbar(parent, orient='vertical', command=canvas.yview)
        sf     = tk.Frame(canvas, bg=NOKIA_GREY_BG)
        sf.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=sf, anchor='nw')
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        paths = self.config.get('paths', {})
        self.path_vars = {}

        def section(title):
            f = tk.Frame(sf, bg=NOKIA_BLUE, height=24)
            f.pack(fill=tk.X, padx=5, pady=(8, 2))
            f.pack_propagate(False)
            tk.Label(f, text=f"  {title}",
                     font=('Segoe UI', 9, 'bold'),
                     fg=NOKIA_WHITE, bg=NOKIA_BLUE
                     ).pack(anchor=tk.W, padx=5, pady=3)

        def path_row(key, label, is_dir=True):
            row = tk.Frame(sf, bg=NOKIA_GREY_BG)
            row.pack(fill=tk.X, padx=10, pady=2)
            tk.Label(row, text=label,
                     font=('Segoe UI', 9), fg=NOKIA_BLACK, bg=NOKIA_GREY_BG,
                     width=35, anchor=tk.W
                     ).pack(side=tk.LEFT)
            var = tk.StringVar(value=paths.get(key, ''))
            self.path_vars[key] = var
            tk.Entry(row, textvariable=var,
                     font=('Segoe UI', 9),
                     bg=NOKIA_WHITE, fg=NOKIA_BLACK,
                     relief=tk.SOLID, bd=1
                     ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
            tk.Button(row, text="Browse...",
                      command=lambda k=key, d=is_dir: self._browse(k, d),
                      font=('Segoe UI', 9),
                      bg=NOKIA_GREY_LIGHT, fg=NOKIA_BLUE,
                      relief=tk.FLAT, padx=8, pady=2, cursor='hand2'
                      ).pack(side=tk.LEFT)

        section("SharePoint Synced Folders")
        path_row("custom_data_dir",     "Custom Data Directory",       is_dir=True)
        path_row("pm_contacts_dir",     "PM Contacts Directory",        is_dir=True)
        path_row("all_years_dir",       "All Years Archive Directory",  is_dir=True)
        path_row("pm_reports_base_dir", "PM Reports Base Directory",    is_dir=True)

        section("Template Files")
        path_row("pm_workbook_template", "PM Workbook Template (.xlsm)",       is_dir=False)
        path_row("biweekly_template",    "Bi-Weekly Meeting Template (.xlsm)",  is_dir=False)

        section("Output Directories")
        path_row("default_output_dir",    "Master Output Directory",    is_dir=True)
        path_row("unfiltered_output_dir", "Unfiltered Output Directory", is_dir=True)

    def _browse(self, key, is_dir):
        if is_dir:
            path = filedialog.askdirectory(title=f"Select {key}", parent=self)
        else:
            path = filedialog.askopenfilename(
                title=f"Select {key}",
                filetypes=[("Excel files", "*.xlsm *.xlsx"), ("All files", "*.*")],
                parent=self
            )
        if path:
            self.path_vars[key].set(path)
            # Auto-fill templates when base dir is set
            if key == 'pm_reports_base_dir':
                tmpl = os.path.join(path, 'Data', 'Templates')
                pm_t = os.path.join(tmpl, 'PM_Workbook_Template.xlsm')
                bw_t = os.path.join(tmpl, 'Bi_Weekly_Meeting_Template.xlsm')
                mst  = os.path.join(path, 'Data', 'Master')
                if os.path.isfile(pm_t): self.path_vars['pm_workbook_template'].set(pm_t)
                if os.path.isfile(bw_t): self.path_vars['biweekly_template'].set(bw_t)
                if os.path.isdir(mst):   self.path_vars['default_output_dir'].set(mst)

    # ------------------------------------------------------------------
    def _build_settings_tab(self, parent):
        settings = self.config.get('settings', {})
        self.setting_vars = {}

        pad = {'padx': 20, 'pady': 8}

        def checkbox(key, label, default=False):
            var = tk.BooleanVar(value=settings.get(key, default))
            self.setting_vars[key] = var
            cb = tk.Checkbutton(
                parent, text=label,
                variable=var,
                font=('Segoe UI', 10),
                fg=NOKIA_BLACK, bg=NOKIA_GREY_BG,
                selectcolor=NOKIA_WHITE,
                activebackground=NOKIA_GREY_BG,
                cursor='hand2'
            )
            cb.pack(anchor=tk.W, **pad)

        tk.Label(parent, text="Workflow Preferences",
                 font=('Segoe UI', 11, 'bold'),
                 fg=NOKIA_DARK, bg=NOKIA_GREY_BG
                 ).pack(anchor=tk.W, padx=20, pady=(15, 5))

        checkbox("auto_open_reports",  "Auto-open generated reports in Excel", default=False)
        checkbox("create_backup",      "Create backup before overwriting files", default=True)
        checkbox("show_console_output","Show detailed console output",           default=True)

    # ------------------------------------------------------------------
    def _save(self):
        if 'paths' not in self.config:
            self.config['paths'] = {}
        for key, var in self.path_vars.items():
            self.config['paths'][key] = var.get().strip()

        if 'settings' not in self.config:
            self.config['settings'] = {}
        for key, var in self.setting_vars.items():
            self.config['settings'][key] = var.get()

        self.save_callback(self.config)
        self.result = True
        self.destroy()
        messagebox.showinfo("Settings Saved", "Your settings have been saved.", parent=self.parent)


# ============================================================================
# MAIN APPLICATION
# ============================================================================
class CRReportGeneratorGUI:

    def __init__(self, root):
        self.root = root
        self.root.title("Nokia CR Status Report Generator")
        self.root.geometry("950x730")
        self.root.configure(bg=NOKIA_GREY_BG)
        self.root.minsize(800, 600)

        # Running state
        self.process    = None
        self.thread     = None
        self.is_running = False
        
        # Progress tracking
        self.progress_total = 0
        self.progress_current = 0
        self.progress_start_time = None
        
        # Workflow estimate tracking
        self.workflow_estimate_seconds = None
        self.workflow_start_time = None

        # Load config
        self.config_path = get_config_path()
        self.config      = self._load_config()
        
        # All Years file selection - restore from config
        saved_use_latest = self.config.get('use_latest_all_years', True)
        self.use_latest_var = tk.BooleanVar(value=saved_use_latest)
        self.all_years_date = None  # Will hold the selected date object

        # Bi-Weekly options
        self.disconnect_queries_var = tk.BooleanVar(value=False)

        # Apply Nokia theme BEFORE building widgets
        self._configure_nokia_theme()

        # Build UI
        self.create_widgets()

        # First-run wizard
        if not self.config.get('settings', {}).get('setup_completed', False):
            self.root.after(200, self.show_setup_wizard)

    # ------------------------------------------------------------------ theme
    def _configure_nokia_theme(self):
        """Apply Nokia brand colours to all ttk widgets."""
        style = ttk.Style()
        style.theme_use('clam')

        # Base widget backgrounds
        style.configure('.',
                         background=NOKIA_GREY_BG,
                         foreground=NOKIA_BLACK,
                         font=('Segoe UI', 9))

        # Frames
        style.configure('TFrame',       background=NOKIA_GREY_BG)
        style.configure('TLabelframe',  background=NOKIA_GREY_BG,
                         foreground=NOKIA_DARK, font=('Segoe UI', 9, 'bold'))
        style.configure('TLabelframe.Label', background=NOKIA_GREY_BG,
                         foreground=NOKIA_DARK, font=('Segoe UI', 9, 'bold'))

        # Labels
        style.configure('TLabel', background=NOKIA_GREY_BG, foreground=NOKIA_BLACK)

        # Blue header frame / label
        style.configure('Nokia.TFrame',  background=NOKIA_BLUE)
        style.configure('Nokia.TLabel',  background=NOKIA_BLUE,
                         foreground=NOKIA_WHITE, font=('Segoe UI', 16, 'bold'))
        style.configure('NokiaSubtitle.TLabel', background=NOKIA_BLUE,
                         foreground='#AACCFF',  font=('Segoe UI', 9))

        # Status bar
        style.configure('Status.TLabel', background=NOKIA_GREY_LIGHT,
                         foreground=NOKIA_GREY_DARK, font=('Segoe UI', 8))

        # Regular buttons
        style.configure('TButton',
                         background=NOKIA_GREY_LIGHT,
                         foreground=NOKIA_BLACK,
                         font=('Segoe UI', 9),
                         relief='flat', borderwidth=0,
                         padding=(10, 5))
        style.map('TButton',
                  background=[('active', NOKIA_GREY_MED),
                               ('disabled', NOKIA_GREY_LIGHT)],
                  foreground=[('disabled', NOKIA_GREY_MED)])

        # Primary (Run) button
        style.configure('Primary.TButton',
                         background=NOKIA_BLUE,
                         foreground=NOKIA_WHITE,
                         font=('Segoe UI', 10, 'bold'),
                         relief='flat', borderwidth=0,
                         padding=(14, 7))
        style.map('Primary.TButton',
                  background=[('active', NOKIA_DARK),
                               ('disabled', NOKIA_GREY_MED)],
                  foreground=[('disabled', NOKIA_WHITE)])

        # Danger (Stop) button
        style.configure('Danger.TButton',
                         background='#CC0033',
                         foreground=NOKIA_WHITE,
                         font=('Segoe UI', 10),
                         relief='flat', borderwidth=0,
                         padding=(12, 7))
        style.map('Danger.TButton',
                  background=[('active', '#990022'),
                               ('disabled', NOKIA_GREY_MED)],
                  foreground=[('disabled', NOKIA_WHITE)])

        # Radiobuttons
        style.configure('TRadiobutton',
                         background=NOKIA_GREY_BG,
                         foreground=NOKIA_BLACK,
                         font=('Segoe UI', 9))
        style.map('TRadiobutton',
                  background=[('active', NOKIA_GREY_BG)],
                  indicatorcolor=[('selected', NOKIA_BLUE), ('!selected', NOKIA_GREY_MED)])

        # Checkbuttons
        style.configure('TCheckbutton',
                         background=NOKIA_GREY_BG,
                         foreground=NOKIA_BLACK,
                         font=('Segoe UI', 9))
        style.map('TCheckbutton',
                  background=[('active', NOKIA_GREY_BG)],
                  indicatorcolor=[('selected', NOKIA_BLUE), ('!selected', NOKIA_GREY_MED)])

        # Progress bar
        style.configure('Nokia.Horizontal.TProgressbar',
                         troughcolor=NOKIA_GREY_LIGHT,
                         background=NOKIA_BLUE,
                         thickness=4)

        # Notebook tabs
        style.configure('TNotebook',        background=NOKIA_GREY_BG, borderwidth=0)
        style.configure('TNotebook.Tab',
                         background=NOKIA_GREY_LIGHT,
                         foreground=NOKIA_GREY_DARK,
                         font=('Segoe UI', 9),
                         padding=(10, 4))
        style.map('TNotebook.Tab',
                  background=[('selected', NOKIA_BLUE)],
                  foreground=[('selected', NOKIA_WHITE)])

        # Entry
        style.configure('TEntry',
                         fieldbackground=NOKIA_WHITE,
                         foreground=NOKIA_BLACK,
                         insertcolor=NOKIA_BLUE)

        # Scrollbar
        style.configure('Vertical.TScrollbar',
                         background=NOKIA_GREY_LIGHT,
                         troughcolor=NOKIA_GREY_BG,
                         arrowcolor=NOKIA_GREY_DARK)

    # ------------------------------------------------------------------ config
    def _load_config(self):
        default = {
            'paths': {
                'custom_data_dir': '', 'pm_contacts_dir': '', 'all_years_dir': '',
                'pm_reports_base_dir': '', 'pm_workbook_template': '',
                'biweekly_template': '', 'default_output_dir': '',
                'unfiltered_output_dir': ''
            },
            'settings': {'setup_completed': False, 'auto_open_reports': False,
                         'create_backup': True, 'show_console_output': True},
            'last_workflow': 'generate_master'
        }
        if os.path.exists(self.config_path):
            try:
                with open(self.config_path, 'r') as f:
                    saved = json.load(f)
                # Deep-merge
                for section in ('paths', 'settings'):
                    if section in saved:
                        default[section].update(saved[section])
                if 'last_workflow' in saved:
                    default['last_workflow'] = saved['last_workflow']
                return default
            except Exception:
                pass
        return default

    def _save_config(self, cfg=None):
        if cfg:
            self.config = cfg
        self.config['last_updated'] = datetime.now().isoformat()
        try:
            with open(self.config_path, 'w') as f:
                json.dump(self.config, f, indent=4)
        except Exception as e:
            messagebox.showerror("Config Error", f"Could not save config:\n{e}")

    # ------------------------------------------------------------------ UI
    def create_widgets(self):
        """Build the main window. Pure pack throughout \u2014 no mixing pack/grid."""

        # ==============================================================
        # STATUS BAR \u2014 pack to BOTTOM first so it's always visible
        # ==============================================================
        status_bar = tk.Frame(self.root, bg=NOKIA_GREY_LIGHT, height=24)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)
        status_bar.pack_propagate(False)

        self.status_var = tk.StringVar(value="Ready")
        tk.Label(status_bar, textvariable=self.status_var,
                 font=('Segoe UI', 8), fg=NOKIA_GREY_DARK, bg=NOKIA_GREY_LIGHT,
                 anchor=tk.W).pack(side=tk.LEFT, padx=10)

        # ==============================================================
        # HEADER \u2014 Nokia blue bar (pack to TOP, no expand)
        # Key: use a Canvas of fixed height so it CANNOT grow
        # ==============================================================
        hdr_canvas = tk.Canvas(self.root, bg=NOKIA_BLUE, height=64,
                               highlightthickness=0, bd=0)
        hdr_canvas.pack(side=tk.TOP, fill=tk.X)

        # Place a frame inside the canvas using place() so canvas stays fixed height
        hdr_inner = tk.Frame(hdr_canvas, bg=NOKIA_BLUE)
        hdr_canvas.create_window(0, 0, anchor='nw', window=hdr_inner,
                                 width=950, height=64)

        # Resize canvas window when root resizes
        def _resize_hdr(event):
            hdr_canvas.itemconfigure(1, width=event.width)
        hdr_canvas.bind('<Configure>', _resize_hdr)

        # Logo (left side)
        self._logo_img = load_nokia_logo()
        if self._logo_img:
            tk.Label(hdr_inner, image=self._logo_img, bg=NOKIA_BLUE,
                     ).place(x=16, y=8)
            title_x = 150
        else:
            title_x = 16

        # Title text
        tk.Label(hdr_inner, text="CR Status Report Generator",
                 font=('Segoe UI', 14, 'bold'), fg=NOKIA_WHITE, bg=NOKIA_BLUE
                 ).place(x=title_x, y=10)
        tk.Label(hdr_inner, text="Generate and manage CR status reports with PM bulk updates",
                 font=('Segoe UI', 9), fg='#AACCFF', bg=NOKIA_BLUE
                 ).place(x=title_x, y=38)

        # Settings button (right side)
        settings_btn = tk.Button(hdr_inner, text=" Settings ",
                                 command=self.show_settings_dialog,
                                 font=('Segoe UI', 9), fg=NOKIA_WHITE, bg=NOKIA_DARK,
                                 activebackground='#002266', activeforeground=NOKIA_WHITE,
                                 relief=tk.FLAT, padx=8, pady=4,
                                 cursor='hand2', bd=0)
        settings_btn.place(relx=1.0, x=-16, y=18, anchor='ne')

        # Dark accent stripe below header
        tk.Frame(self.root, bg=NOKIA_DARK, height=3).pack(side=tk.TOP, fill=tk.X)

        # ==============================================================
        # WORKFLOW PANEL
        # ==============================================================
        wf_frame = tk.Frame(self.root, bg=NOKIA_GREY_BG)
        wf_frame.pack(side=tk.TOP, fill=tk.X, padx=10, pady=(8, 4))

        # Blue section title bar
        wf_title = tk.Frame(wf_frame, bg=NOKIA_BLUE)
        wf_title.pack(fill=tk.X)
        tk.Label(wf_title, text="  Select Workflow",
                 font=('Segoe UI', 9, 'bold'), fg=NOKIA_WHITE, bg=NOKIA_BLUE
                 ).pack(side=tk.LEFT, padx=6, pady=4)

        # Two-column body
        wf_body = tk.Frame(wf_frame, bg=NOKIA_GREY_BG,
                           relief=tk.SOLID, bd=1, highlightbackground=NOKIA_GREY_MED)
        wf_body.pack(fill=tk.X)

        left_col  = tk.Frame(wf_body, bg=NOKIA_GREY_BG)
        left_col.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=12, pady=8)

        divider = tk.Frame(wf_body, bg=NOKIA_GREY_MED, width=1)
        divider.pack(side=tk.LEFT, fill=tk.Y, pady=6)

        right_col = tk.Frame(wf_body, bg=NOKIA_GREY_BG)
        right_col.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=12, pady=8)

        # Column headings
        tk.Label(left_col,  text="Main Workflows",
                 font=('Segoe UI', 9, 'bold'), fg=NOKIA_DARK, bg=NOKIA_GREY_BG
                 ).pack(anchor=tk.W, pady=(0, 6))
        tk.Label(right_col, text="PM & Bi-Weekly Operations",
                 font=('Segoe UI', 9, 'bold'), fg=NOKIA_DARK, bg=NOKIA_GREY_BG
                 ).pack(anchor=tk.W, pady=(0, 6))

        self.workflow_var = tk.StringVar(value=self.config.get('last_workflow', 'generate_master'))

        workflows_left = [
            ('generate_master',
             '[1] Generate Master Report',
             'Standard CR Status Report filtered by Cx Start date & construction status'),
            ('generate_unfiltered',
             '[2] Full Unfiltered Report',
             'ALL outstanding items with no date or status filters'),
            ('generate_biweekly',
             '[3] Generate Bi-Weekly Report',
             'Creates bi-weekly meeting status report'),
        ]
        workflows_right = [
            ('create_missing_pm',
             '[4] Create Missing PM Reports',
             'Creates reports only for PMs with CRs but no existing report file'),
            ('refresh_pm',
             '[5] Refresh All PM Reports',
             'WARNING: Run Merge PM Bulk first, then refresh dataflow before using this'),
            ('merge_pm_bulk',
             '[6] Merge PM Bulk Updates',
             'Consolidates PM updates back into master report'),
            ('merge_biweekly',
             '[7] Merge Bi-Weekly Updates',
             'Updates master with bi-weekly notes and updates Previous Date column'),
        ]

        def add_workflows(col, items):
            for value, label, desc in items:
                ttk.Radiobutton(col, text=label,
                                variable=self.workflow_var, value=value
                                ).pack(anchor=tk.W, pady=1)
                tk.Label(col, text=f"  {desc}",
                         font=('Segoe UI', 8), fg=NOKIA_GREY_DARK, bg=NOKIA_GREY_BG
                         ).pack(anchor=tk.W, padx=(20, 0))

        add_workflows(left_col,  workflows_left)
        add_workflows(right_col, workflows_right)

        # ==============================================================
        # ALL YEARS FILE SELECTION (visible for generate_master and
        # generate_unfiltered — both read the All Years source file)
        # ==============================================================
        self.all_years_frame = tk.Frame(self.root, bg=NOKIA_GREY_BG)
        self.all_years_frame.pack(side=tk.TOP, fill=tk.X, padx=10, pady=(10, 0))
        
        all_years_label = tk.Label(
            self.all_years_frame,
            text="All Years File Version:",
            font=('Segoe UI', 9, 'bold'),
            fg=NOKIA_DARK,
            bg=NOKIA_GREY_BG
        )
        all_years_label.pack(side=tk.LEFT, padx=(0, 10))
        
        # Radio: Use Latest
        ttk.Radiobutton(
            self.all_years_frame,
            text="Latest",
            variable=self.use_latest_var,
            value=True,
            command=self.on_all_years_mode_change
        ).pack(side=tk.LEFT, padx=(0, 15))
        
        # Radio: Use Specific Date
        ttk.Radiobutton(
            self.all_years_frame,
            text="Specific Date:",
            variable=self.use_latest_var,
            value=False,
            command=self.on_all_years_mode_change
        ).pack(side=tk.LEFT, padx=(0, 5))
        
        # Date picker (using tkcalendar if available, fallback to simple entry)
        if TKCALENDAR_AVAILABLE:
            self.date_picker = DateEntry(
                self.all_years_frame,
                width=12,
                background='darkblue',
                foreground='white',
                borderwidth=2,
                date_pattern='m-d-yyyy',
                state='disabled'  # Initially disabled
            )
            self.date_picker.pack(side=tk.LEFT, padx=(0, 5))
        else:
            # Fallback: simple entry field with format hint
            date_frame = tk.Frame(self.all_years_frame, bg=NOKIA_GREY_BG)
            date_frame.pack(side=tk.LEFT, padx=(0, 5))
            
            # Default to today's date in M-D-YYYY format (no leading zeros)
            today = datetime.now()
            default_date = f"{today.month}-{today.day}-{today.year}"
            self.date_entry_var = tk.StringVar(value=default_date)
            self.date_picker = tk.Entry(
                date_frame,
                textvariable=self.date_entry_var,
                font=('Segoe UI', 9),
                width=12,
                state='disabled'
            )
            self.date_picker.pack(side=tk.LEFT)
            
            tk.Label(
                date_frame,
                text="(M-D-YYYY)",
                font=('Segoe UI', 7),
                fg=NOKIA_GREY_DARK,
                bg=NOKIA_GREY_BG
            ).pack(side=tk.LEFT, padx=(3, 0))
            
            # Show warning that calendar is not available
            tk.Label(
                self.all_years_frame,
                text="\u26a0 Calendar widget not available. Install: pip install tkcalendar",
                font=('Segoe UI', 7),
                fg='#FF6600',
                bg=NOKIA_GREY_BG
            ).pack(side=tk.LEFT, padx=(10, 0))
        
        # ==============================================================
        # BI-WEEKLY OPTIONS (visible only for generate_biweekly)
        # ==============================================================
        self.biweekly_options_frame = tk.Frame(self.root, bg=NOKIA_GREY_BG)
        self.biweekly_options_frame.pack(side=tk.TOP, fill=tk.X, padx=10, pady=(10, 0))

        tk.Label(self.biweekly_options_frame, text="Bi-Weekly Options:",
                 font=('Segoe UI', 9, 'bold'), fg=NOKIA_DARK, bg=NOKIA_GREY_BG
                 ).pack(side=tk.LEFT, padx=(0, 10))

        ttk.Checkbutton(self.biweekly_options_frame,
                        text="Disconnect queries after refresh (static snapshot)",
                        variable=self.disconnect_queries_var
                        ).pack(side=tk.LEFT)

        tk.Label(self.biweekly_options_frame,
                 text="  Removes live Power Query connections so report data stays fixed",
                 font=('Segoe UI', 8), fg=NOKIA_GREY_DARK, bg=NOKIA_GREY_BG
                 ).pack(side=tk.LEFT)

        # Bind workflow change to show/hide All Years selection and Bi-Weekly options
        self.workflow_var.trace_add('write', lambda *args: self.on_workflow_change())
        self.on_workflow_change()  # Set initial visibility

        # ==============================================================
        # BUTTON BAR
        # ==============================================================
        self.btn_bar = tk.Frame(self.root, bg=NOKIA_GREY_BG)
        self.btn_bar.pack(side=tk.TOP, fill=tk.X, padx=10, pady=6)

        self.run_btn = ttk.Button(self.btn_bar, text="[>] Run Workflow",
                                  command=self.run_workflow, style='Primary.TButton')
        self.run_btn.pack(side=tk.LEFT, padx=(0, 5))

        self.stop_btn = ttk.Button(self.btn_bar, text="[X] Stop",
                                   command=self.stop_workflow, style='Danger.TButton',
                                   state=tk.DISABLED)
        self.stop_btn.pack(side=tk.LEFT, padx=5)

        ttk.Button(self.btn_bar, text="Clear Output",
                   command=self.clear_output).pack(side=tk.LEFT, padx=5)

        # Progress info label (shows percentage and ETA)
        self.progress_info_var = tk.StringVar(value="")
        tk.Label(self.btn_bar, textvariable=self.progress_info_var,
                 font=('Segoe UI', 8), fg=NOKIA_GREY_DARK, bg=NOKIA_GREY_BG,
                 anchor=tk.E).pack(side=tk.RIGHT, padx=(5, 10))

        self.progress = ttk.Progressbar(self.btn_bar, style='Nokia.Horizontal.TProgressbar',
                                        mode='determinate', length=220)
        self.progress.pack(side=tk.RIGHT, padx=5)

        # Now that btn_bar exists, set initial visibility of All Years frame
        self.on_workflow_change()

        # ==============================================================
        # OUTPUT CONSOLE \u2014 fills all remaining space
        # ==============================================================
        out_frame = tk.Frame(self.root, bg=NOKIA_GREY_BG)
        out_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=(0, 6))

        tk.Label(out_frame, text="Output",
                 font=('Segoe UI', 8, 'bold'), fg=NOKIA_GREY_DARK, bg=NOKIA_GREY_BG,
                 anchor=tk.W).pack(anchor=tk.W, pady=(0, 2))

        self.output_text = scrolledtext.ScrolledText(
            out_frame,
            wrap=tk.WORD,
            font=('Consolas', 9),
            bg=NOKIA_DARK,
            fg='#D4E8FF',
            insertbackground=NOKIA_BLUE,
            selectbackground=NOKIA_BLUE,
            selectforeground=NOKIA_WHITE,
            relief=tk.FLAT,
            padx=8, pady=6
        )
        self.output_text.pack(fill=tk.BOTH, expand=True)

        self.output_text.tag_configure('ok',      foreground='#00DD88')
        self.output_text.tag_configure('error',   foreground='#FF4455')
        self.output_text.tag_configure('warning', foreground='#FFCC00')
        self.output_text.tag_configure('header',  foreground='#5599FF',
                                       font=('Consolas', 9, 'bold'))
        self.output_text.tag_configure('dim',     foreground='#445577')

        # Keyboard shortcuts
        self.root.bind('<Alt-r>', lambda e: self.run_workflow())
        self.root.bind('<Alt-s>', lambda e: self.stop_workflow())
        self.root.bind('<Control-a>', self._select_all_output)

    # ------------------------------------------------------------------ helpers
    def _select_all_output(self, event=None):
        self.output_text.tag_add(tk.SEL, '1.0', tk.END)
        return 'break'
    
    def on_workflow_change(self):
        """Show/hide All Years file selection and Bi-Weekly options based on workflow."""
        if not hasattr(self, 'btn_bar'):
            return  # Called during initial widget creation before btn_bar exists
        workflow = self.workflow_var.get()
        # Show date picker for workflows that read the All Years source file
        if workflow in ('generate_master', 'generate_unfiltered'):
            if not self.all_years_frame.winfo_ismapped():
                self.all_years_frame.pack(side=tk.TOP, fill=tk.X, padx=10, pady=(10, 0),
                                          before=self.btn_bar)
        else:
            self.all_years_frame.pack_forget()
        # Show bi-weekly options only for generate_biweekly
        if workflow == 'generate_biweekly':
            if not self.biweekly_options_frame.winfo_ismapped():
                self.biweekly_options_frame.pack(side=tk.TOP, fill=tk.X, padx=10, pady=(10, 0),
                                                 before=self.btn_bar)
        else:
            self.biweekly_options_frame.pack_forget()
    
    def on_all_years_mode_change(self):
        """Enable/disable date picker based on Latest vs Specific Date selection."""
        if self.use_latest_var.get():
            # Latest selected - disable date picker
            self.date_picker.config(state='disabled')
        else:
            # Specific Date selected - enable date picker
            self.date_picker.config(state='normal')

    def clear_output(self):
        self.output_text.delete(1.0, tk.END)

    def update_status(self, msg):
        self.status_var.set(msg)
        self.root.update_idletasks()

    def update_progress(self, current, total=None):
        """Update progress bar with current/total values and calculate ETA."""
        if total is not None:
            self.progress_total = total
            self.progress_current = 0
            self.progress_start_time = time.time()
            self.progress['maximum'] = total
            self.progress['value'] = 0
        else:
            self.progress_current = current
            self.progress['value'] = current
        
        if self.progress_total > 0:
            percentage = (self.progress_current / self.progress_total) * 100
            
            # Calculate ETA
            if self.progress_current > 0 and self.progress_start_time:
                elapsed = time.time() - self.progress_start_time
                rate = self.progress_current / elapsed
                remaining_items = self.progress_total - self.progress_current
                eta_seconds = remaining_items / rate if rate > 0 else 0
                
                # Format ETA
                if eta_seconds < 60:
                    eta_str = f"{int(eta_seconds)}s"
                elif eta_seconds < 3600:
                    minutes = int(eta_seconds / 60)
                    seconds = int(eta_seconds % 60)
                    eta_str = f"{minutes}m {seconds}s"
                else:
                    hours = int(eta_seconds / 3600)
                    minutes = int((eta_seconds % 3600) / 60)
                    eta_str = f"{hours}h {minutes}m"
                
                info_text = f"{self.progress_current}/{self.progress_total} ({percentage:.1f}%) \u2022 ETA: {eta_str}"
            else:
                info_text = f"{self.progress_current}/{self.progress_total} ({percentage:.1f}%)"
            
            self.progress_info_var.set(info_text)
        else:
            self.progress_info_var.set("")

    def _parse_progress(self, line):
        """
        Parse progress information from script output.
        Handles both structured PROGRESS: lines and inline progress patterns.
        Also captures ESTIMATE lines for total workflow ETA.
        """
        # Handle ESTIMATE lines for total workflow time
        if '[ESTIMATE]' in line:
            match = re.search(r'~(\d+)([hms])\s*(\d*)([ms])?', line)
            if match:
                value1 = int(match.group(1))
                unit1 = match.group(2)
                value2 = int(match.group(3)) if match.group(3) else 0
                unit2 = match.group(4) if match.group(4) else ''
                
                total_seconds = 0
                if unit1 == 'h':
                    total_seconds += value1 * 3600
                    if unit2 == 'm':
                        total_seconds += value2 * 60
                elif unit1 == 'm':
                    total_seconds += value1 * 60
                    if unit2 == 's':
                        total_seconds += value2
                elif unit1 == 's':
                    total_seconds += value1
                
                if total_seconds > 0:
                    self.root.after(0, self._show_initial_estimate, total_seconds)
            return False
        
        # Handle structured PROGRESS: lines (most reliable)
        if line.startswith("PROGRESS:"):
            match = re.search(r'(\d[\d,]*)/(\d[\d,]*)\s+rows\s+\((\d+\.?\d*)%\)', line)
            if match:
                current = int(match.group(1).replace(',', ''))
                total = int(match.group(2).replace(',', ''))
                
                if self.progress_total == 0 or total != self.progress_total:
                    self.root.after(0, self.update_progress, 0, total)
                
                self.root.after(0, self.update_progress, current)
                return True
        
        # Handle inline carriage return style updates
        if ': ' in line and '/' in line and 'rows' in line:
            match = re.search(r'(\d[\d,]*)/(\d[\d,]*)\s+rows\s+\((\d+\.?\d*)%\)', line)
            if match:
                current = int(match.group(1).replace(',', ''))
                total = int(match.group(2).replace(',', ''))
                
                if self.progress_total == 0 or total != self.progress_total:
                    self.root.after(0, self.update_progress, 0, total)
                
                self.root.after(0, self.update_progress, current)
                return True
        
        # Legacy patterns for backward compatibility
        patterns = [
            r'Processing.*?(\d+)/(\d+)',
            r'Progress.*?(\d+)/(\d+)',
            r'File (\d+) of (\d+)',
            r'\[(\d+)/(\d+)\]',
        ]
        
        for pattern in patterns:
            match = re.search(pattern, line)
            if match:
                current = int(match.group(1))
                total = int(match.group(2))
                
                if self.progress_total == 0 or total != self.progress_total:
                    self.root.after(0, self.update_progress, 0, total)
                
                self.root.after(0, self.update_progress, current)
                return True
        
        return False
    
    def _show_initial_estimate(self, estimated_seconds):
        """Display initial workflow estimate in the status area."""
        if estimated_seconds < 60:
            estimate_str = f"{int(estimated_seconds)}s"
        elif estimated_seconds < 3600:
            minutes = int(estimated_seconds / 60)
            seconds = int(estimated_seconds % 60)
            estimate_str = f"{minutes}m {seconds}s"
        else:
            hours = int(estimated_seconds / 3600)
            minutes = int((estimated_seconds % 3600) / 60)
            estimate_str = f"{hours}h {minutes}m"
        
        self.workflow_estimate_seconds = estimated_seconds
        self.workflow_start_time = time.time()
        
        current_status = self.status_var.get()
        self.update_status(f"{current_status} (Est. {estimate_str})")

    def log_output(self, message, tag=None):
        """
        Append a line to the output console with optional colour tag.
        Handles carriage return (\\r) for inline updates.
        """
        # Handle carriage return updates (overwrite last line)
        if message.startswith('\r'):
            message = message[1:]
            
            last_line_start = self.output_text.index("end-2c linestart")
            self.output_text.delete(last_line_start, "end-1c")
            
            if tag is None:
                low = message.lower()
                if '[ok]' in low or 'success' in low or 'completed' in low:
                    tag = 'ok'
                elif '[error]' in low or 'failed' in low:
                    tag = 'error'
                elif '[warning]' in low or 'warn' in low:
                    tag = 'warning'
            
            self.output_text.insert(tk.END, message + '\n', tag or '')
            self.output_text.see(tk.END)
            self.output_text.update_idletasks()
            return
        
        # Auto-tag common patterns
        if tag is None:
            low = message.lower()
            if '[ok]' in low or 'success' in low or 'completed' in low:
                tag = 'ok'
            elif '[error]' in low or 'failed' in low or 'exception' in low or 'traceback' in low:
                tag = 'error'
            elif '[warning]' in low or 'warn' in low:
                tag = 'warning'
            elif message.startswith('=') or message.startswith('-'):
                tag = 'header'

        self.output_text.insert(tk.END, message + '\n', tag or '')
        self.output_text.see(tk.END)
        self.output_text.update_idletasks()

    # ------------------------------------------------------------------ dialogs
    def show_setup_wizard(self):
        wiz = SetupWizard(self.root, self.config, self._save_config)
        self.root.wait_window(wiz)

    def show_settings_dialog(self):
        dlg = SettingsDialog(self.root, self.config, self._save_config)
        self.root.wait_window(dlg)

    # ------------------------------------------------------------------ workflow
    def get_workflow_args(self):
        """Map GUI workflow selection -> pm_bulk.py CLI flags (exact match to parser.add_argument calls)."""
        args_map = {
            'generate_master':     ['--generate-master'],
            'generate_unfiltered': ['--generate-unfiltered'],
            'generate_biweekly':   ['--generate-biweekly'],
            'create_missing_pm':   ['--create-missing-pm-reports'],
            'refresh_pm':          ['--refresh-pm-reports', '--yes'],
            'merge_pm_bulk':       ['--merge-pm-bulk'],
            'merge_biweekly':      ['--merge-biweekly'],
        }
        base_args = args_map.get(self.workflow_var.get(), [])

        workflow = self.workflow_var.get()

        # Add disconnect-queries flag if applicable (workflow [3])
        if workflow == 'generate_biweekly' and self.disconnect_queries_var.get():
            base_args.append('--disconnect-queries')

        # Add All Years file selection if applicable (workflows [1] and [2])
        if workflow in ('generate_master', 'generate_unfiltered'):
            if not self.use_latest_var.get():
                # Specific date selected - get date from picker
                if TKCALENDAR_AVAILABLE:
                    # DateEntry widget returns date object
                    selected_date = self.date_picker.get_date()
                    date_str = f"{selected_date.month}-{selected_date.day}-{selected_date.year}"
                else:
                    # Fallback: get from entry field
                    date_str = self.date_entry_var.get()
                
                base_args.extend(['--all-years-date', date_str])
        
        return base_args

    def _find_bundled_script(self):
        """
        Locate pm_bulk.py.  Priority:
          1. Frozen EXE: look in same dir as the EXE (auto-extracted by PyInstaller)
          2. Dev: same folder as this file
        Returns path string or None.
        """
        search_dirs = [get_app_base_dir()]
        if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
            search_dirs.insert(0, sys._MEIPASS)

        for d in search_dirs:
            candidate = os.path.join(d, 'pm_bulk.py')
            if os.path.isfile(candidate):
                return candidate
        return None

    def run_workflow(self):
        """Validate config and launch the selected workflow."""
        # Make sure setup is done
        paths = self.config.get('paths', {})
        required = ['custom_data_dir', 'pm_contacts_dir', 'all_years_dir', 'pm_reports_base_dir']
        missing  = [k for k in required if not paths.get(k)]
        if missing:
            if messagebox.askyesno(
                "Setup Required",
                "Some paths are not configured.\nWould you like to open Settings now?",
                parent=self.root
            ):
                self.show_settings_dialog()
            return

        # Find pm_bulk.py
        script_path = self._find_bundled_script()
        if not script_path:
            messagebox.showerror(
                "Script Not Found",
                "Cannot locate pm_bulk.py.\n\n"
                "Place pm_bulk.py in the same folder as this application.",
                parent=self.root
            )
            return

        # Save last workflow choice and All Years selection
        self.config['last_workflow'] = self.workflow_var.get()
        self.config['use_latest_all_years'] = self.use_latest_var.get()
        self._save_config()

        # Check for refresh_pm workflow and show confirmation
        workflow_choice = self.workflow_var.get()
        if workflow_choice == 'refresh_pm':
            msg = (
                "IMPORTANT: Before refreshing PM reports, ensure:\n\n"
                "1. PM Bulk Updates have been merged into Master\n"
                "2. Power BI Dataflow has been refreshed:\n"
                "   \u2022 Wait until 12:00 PM CST (automatic), OR\n"
                "   \u2022 Manually refresh in Power BI web app\n\n"
                "Have you completed these steps?"
            )
            if not messagebox.askyesno(
                "Confirm Prerequisites",
                msg,
                parent=self.root
            ):
                return

        args = self.get_workflow_args()
        workflow_name = workflow_choice.replace('_', ' ').title()

        # Update UI
        self.run_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.NORMAL)
        self.is_running = True
        
        # Reset progress
        self.update_progress(0, 100)  # Initialize with 100 as placeholder
        
        self.clear_output()

        self.log_output('=' * 78, 'header')
        self.log_output(f'  Nokia CR Status Report Generator', 'header')
        self.log_output(f'  Workflow : {workflow_name}', 'header')
        self.log_output(f'  Started  : {datetime.now().strftime("%Y-%m-%d  %H:%M:%S")}', 'header')
        self.log_output('=' * 78, 'header')
        self.log_output('')
        self.update_status(f"Running: {workflow_name} ...")

        self.thread = threading.Thread(
            target=self._execute_script,
            args=(script_path, args),
            daemon=True
        )
        self.thread.start()

    def _execute_script(self, script_path, args):
        """Execute pm_bulk.py \u2014 uses runpy when frozen, subprocess when not."""
        try:
            if getattr(sys, 'frozen', False):
                # ---- Frozen EXE path: inject sys.argv and run via runpy ----
                self.root.after(0, self.log_output,
                                f"[EXE] Running via runpy: {script_path}", 'dim')
                self.root.after(0, self.log_output,
                                f"[EXE] Args: {args}", 'dim')
                self.root.after(0, self.log_output, '')

                import io as _io, contextlib

                # Redirect stdout/stderr to our log window
                buf = _io.StringIO()

                # Temporarily override sys.argv
                orig_argv = sys.argv[:]
                sys.argv   = [script_path] + args

                def _stream_buf():
                    """Called periodically to drain buf into log widget and parse progress."""
                    content = buf.getvalue()
                    if content:
                        buf.truncate(0)
                        buf.seek(0)
                        
                        lines = content.replace('\r\n', '\n').split('\n')
                        for line in lines:
                            if line:
                                self.root.after(0, self.log_output, line)
                                self._parse_progress(line)

                # Poll timer (every 200 ms)
                def _poll():
                    _stream_buf()
                    if self.is_running:
                        self.root.after(200, _poll)

                self.root.after(200, _poll)

                try:
                    with contextlib.redirect_stdout(buf), contextlib.redirect_stderr(buf):
                        runpy.run_path(script_path, run_name='__main__')
                    exit_code = 0
                except SystemExit as se:
                    exit_code = se.code if se.code is not None else 0
                except Exception as exc:
                    self.root.after(0, self.log_output, f"[ERROR] {exc}", 'error')
                    import traceback
                    self.root.after(0, self.log_output,
                                    traceback.format_exc(), 'error')
                    exit_code = 1
                finally:
                    _stream_buf()   # flush remaining
                    sys.argv = orig_argv

            else:
                # ---- Dev path: subprocess with real-time streaming ----
                cmd = [sys.executable, script_path] + args
                self.root.after(0, self.log_output,
                                f"[CMD] {' '.join(cmd)}", 'dim')
                self.root.after(0, self.log_output, '')

                self.process = subprocess.Popen(
                    cmd,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    universal_newlines=False,
                    bufsize=0,
                    env={**os.environ, 'PYTHONIOENCODING': 'utf-8', 'PYTHONUNBUFFERED': '1'}
                )

                # Buffer to accumulate partial lines
                line_buffer = ""
                
                # Read character by character to catch \\r updates
                while True:
                    if not self.is_running:
                        break
                    
                    char = self.process.stdout.read(1)
                    if not char:
                        break  # EOF
                    
                    try:
                        char = char.decode('utf-8', errors='replace')
                    except:
                        continue
                    
                    if char == '\r':
                        if line_buffer:
                            self.root.after(0, self.log_output, '\r' + line_buffer)
                            self._parse_progress(line_buffer)
                            line_buffer = ""
                    elif char == '\n':
                        if line_buffer:
                            self.root.after(0, self.log_output, line_buffer)
                            self._parse_progress(line_buffer)
                            line_buffer = ""
                    else:
                        line_buffer += char

                # Flush any remaining buffer
                if line_buffer:
                    self.root.after(0, self.log_output, line_buffer)

                self.process.wait()
                exit_code = self.process.returncode

            # ---- Handle result ----
            if exit_code == 0:
                self.root.after(0, self.log_output, '')
                self.root.after(0, self.log_output, '=' * 78, 'header')
                self.root.after(0, self.log_output, '  [OK] Workflow completed successfully!', 'ok')
                self.root.after(0, self.log_output, '=' * 78, 'header')
                self.root.after(0, self.update_status, "Workflow completed successfully")
                self.root.after(0, messagebox.showinfo, "Success",
                                "Workflow completed successfully!")
            else:
                self.root.after(0, self.log_output, '')
                self.root.after(0, self.log_output, '=' * 78, 'header')
                self.root.after(0, self.log_output,
                                f"  [ERROR] Workflow failed (exit code: {exit_code})", 'error')
                self.root.after(0, self.log_output, '=' * 78, 'header')
                self.root.after(0, self.update_status,
                                f"Workflow failed (exit code: {exit_code})")
                self.root.after(0, messagebox.showerror, "Error",
                                "Workflow failed. Check the output window for details.")

        except Exception as e:
            import traceback
            self.root.after(0, self.log_output, f"\n[ERROR] {e}", 'error')
            self.root.after(0, self.log_output, traceback.format_exc(), 'error')
            self.root.after(0, self.update_status, "Error occurred")
            self.root.after(0, messagebox.showerror, "Error", f"An error occurred:\n{e}")

        finally:
            self.root.after(0, self._finish_workflow)

    def stop_workflow(self):
        if not self.is_running:
            return
        if messagebox.askyesno(
            "Confirm Stop",
            "Stop the running workflow?\n\nThis may leave files in an incomplete state.",
            parent=self.root
        ):
            self.is_running = False
            if self.process:
                try:
                    self.process.terminate()
                except Exception:
                    pass
            self.log_output('')
            self.log_output('[WARNING] Workflow stopped by user.', 'warning')
            self.update_status("Workflow stopped by user")
            self._finish_workflow()

    def _finish_workflow(self):
        self.run_btn.config(state=tk.NORMAL)
        self.stop_btn.config(state=tk.DISABLED)
        self.is_running = False
        self.progress['value'] = 0
        self.progress_info_var.set("")


# ============================================================================
# ENTRY POINT
# ============================================================================
def main():
    root = tk.Tk()

    # High-DPI awareness on Windows
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    app = CRReportGeneratorGUI(root)

    # Centre on screen after widgets are built
    root.update_idletasks()
    w = root.winfo_width()
    h = root.winfo_height()
    x = (root.winfo_screenwidth()  // 2) - (w // 2)
    y = (root.winfo_screenheight() // 2) - (h // 2)
    root.geometry(f'{w}x{h}+{x}+{y}')

    root.mainloop()


if __name__ == '__main__':
    main()