"""
Nokia PM Bi-Weekly Merge Tool — GUI
Nokia-branded interface for aggregating PM-returned bi-weekly update files.
"""

import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox, filedialog
import subprocess
import sys
import os
import threading
import runpy
import json
import io
import contextlib
import re
import time
from datetime import datetime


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
NOKIA_AMBER      = '#FF6600'


# ============================================================================
# HELPERS: config path + app base dir
# ============================================================================

def get_config_path():
    if getattr(sys, 'frozen', False):
        base = os.path.dirname(sys.executable)
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, 'pm_merge_config.json')


def get_app_base_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


# ============================================================================
# NOKIA LOGO LOADER  (identical to pm_bulk_gui.py pattern)
# ============================================================================

def load_nokia_logo(target_height=48):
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

    try:
        from PIL import Image, ImageTk
        img = Image.open(logo_path)
        w, h = img.size
        new_w = int(w * target_height / h)
        img = img.resize((new_w, target_height), Image.LANCZOS)
        return ImageTk.PhotoImage(img)
    except ImportError:
        pass
    except Exception:
        pass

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
# MAIN APPLICATION CLASS
# ============================================================================

class PMМergeGUI:
    """Nokia-branded GUI for the PM Bi-Weekly Merge Engine."""

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Nokia PM Bi-Weekly Merge Tool")
        self.root.geometry("860x660")
        self.root.configure(bg=NOKIA_GREY_BG)
        self.root.minsize(760, 560)

        # Runtime state
        self.process    = None
        self.thread     = None
        self.is_running = False

        # Progress tracking
        self.progress_total   = 0
        self.progress_current = 0

        # Config
        self.config_path = get_config_path()
        self.config      = self._load_config()

        self._configure_theme()
        self._build_widgets()

    # ------------------------------------------------------------------ theme

    def _configure_theme(self):
        style = ttk.Style()
        try:
            style.theme_use('clam')
        except Exception:
            pass

        style.configure('TFrame',        background=NOKIA_GREY_BG)
        style.configure('TLabel',        background=NOKIA_GREY_BG, foreground=NOKIA_BLACK,
                         font=('Segoe UI', 9))
        style.configure('TButton',       font=('Segoe UI', 9, 'bold'),
                         background=NOKIA_BLUE, foreground=NOKIA_WHITE,
                         borderwidth=0, focusthickness=0, padding=(12, 6))
        style.map('TButton',
                  background=[('active', '#0048CC'), ('disabled', NOKIA_GREY_MED)],
                  foreground=[('disabled', NOKIA_GREY_DARK)])
        style.configure('Stop.TButton',  font=('Segoe UI', 9, 'bold'),
                         background='#CC2200', foreground=NOKIA_WHITE,
                         borderwidth=0, padding=(12, 6))
        style.map('Stop.TButton',
                  background=[('active', '#AA1100'), ('disabled', NOKIA_GREY_MED)])
        style.configure('TProgressbar', troughcolor=NOKIA_GREY_LIGHT,
                         background=NOKIA_BLUE, thickness=8)
        style.configure('TEntry',       fieldbackground=NOKIA_WHITE,
                         font=('Segoe UI', 9))
        style.configure('TLabelframe',       background=NOKIA_GREY_BG)
        style.configure('TLabelframe.Label', background=NOKIA_GREY_BG,
                         foreground=NOKIA_BLUE, font=('Segoe UI', 9, 'bold'))

    # ------------------------------------------------------------------ widgets

    def _build_widgets(self):
        # ── Header ──────────────────────────────────────────────────────────
        hdr = tk.Frame(self.root, bg=NOKIA_BLUE, height=72)
        hdr.pack(fill=tk.X, side=tk.TOP)
        hdr.pack_propagate(False)

        logo_img = load_nokia_logo(target_height=44)
        if logo_img:
            lbl = tk.Label(hdr, image=logo_img, bg=NOKIA_BLUE)
            lbl.image = logo_img
            lbl.pack(side=tk.LEFT, padx=(16, 12), pady=14)

        tk.Label(
            hdr,
            text="PM Bi-Weekly Merge Tool",
            font=('Segoe UI', 17, 'bold'),
            fg=NOKIA_WHITE, bg=NOKIA_BLUE
        ).pack(side=tk.LEFT, pady=14)

        tk.Label(
            hdr,
            text="Aggregate PM-returned update files into a single lookup table",
            font=('Segoe UI', 9),
            fg='#AACCFF', bg=NOKIA_BLUE
        ).pack(side=tk.LEFT, padx=(16, 0), pady=14)

        # ── Folder selection ─────────────────────────────────────────────────
        folder_frame = ttk.LabelFrame(self.root, text="PM Update Files Folder", padding=(10, 6))
        folder_frame.pack(fill=tk.X, padx=14, pady=(12, 0))

        self.folder_var = tk.StringVar(value=self.config.get('pm_updates_folder', ''))

        folder_entry = ttk.Entry(folder_frame, textvariable=self.folder_var,
                                 font=('Segoe UI', 9))
        folder_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))

        browse_btn = ttk.Button(folder_frame, text="Browse…",
                                command=self._browse_folder)
        browse_btn.pack(side=tk.LEFT)

        # Hint label
        tk.Label(
            self.root,
            text=(
                "  Drop all PM-returned .xlsx/.xlsm files into this folder. "
                "Each run only processes new files; already-processed files are skipped."
            ),
            font=('Segoe UI', 8),
            fg=NOKIA_GREY_DARK, bg=NOKIA_GREY_BG,
            justify=tk.LEFT
        ).pack(fill=tk.X, padx=14, pady=(3, 0))

        # ── Options row ───────────────────────────────────────────────────────
        opts_frame = tk.Frame(self.root, bg=NOKIA_GREY_BG)
        opts_frame.pack(fill=tk.X, padx=14, pady=(10, 0))

        self.reset_state_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            opts_frame,
            text="Reset processed-file tracker (reprocess all files in folder)",
            variable=self.reset_state_var
        ).pack(side=tk.LEFT)

        # ── Run / Stop buttons ────────────────────────────────────────────────
        btn_frame = tk.Frame(self.root, bg=NOKIA_GREY_BG)
        btn_frame.pack(fill=tk.X, padx=14, pady=(10, 0))

        self.run_btn = ttk.Button(btn_frame, text="▶  Run Merge",
                                  command=self.run_merge)
        self.run_btn.pack(side=tk.LEFT, padx=(0, 8))

        self.stop_btn = ttk.Button(btn_frame, text="■  Stop", style='Stop.TButton',
                                   command=self.stop_merge, state=tk.DISABLED)
        self.stop_btn.pack(side=tk.LEFT)

        # Open output folder button
        self.open_folder_btn = ttk.Button(btn_frame, text="📂  Open Output Folder",
                                          command=self._open_output_folder)
        self.open_folder_btn.pack(side=tk.RIGHT)

        # ── Progress bar ──────────────────────────────────────────────────────
        prog_outer = tk.Frame(self.root, bg=NOKIA_GREY_BG)
        prog_outer.pack(fill=tk.X, padx=14, pady=(10, 0))

        self.progress = ttk.Progressbar(prog_outer, orient=tk.HORIZONTAL,
                                        mode='determinate', maximum=100)
        self.progress.pack(fill=tk.X, side=tk.TOP)

        self.progress_info_var = tk.StringVar(value="")
        tk.Label(prog_outer, textvariable=self.progress_info_var,
                 font=('Segoe UI', 8), fg=NOKIA_GREY_DARK, bg=NOKIA_GREY_BG,
                 anchor=tk.W).pack(fill=tk.X, pady=(2, 0))

        # ── Output log ────────────────────────────────────────────────────────
        log_frame = ttk.LabelFrame(self.root, text="Output", padding=(6, 4))
        log_frame.pack(fill=tk.BOTH, expand=True, padx=14, pady=(8, 4))

        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            font=('Consolas', 9),
            bg=NOKIA_DARK, fg='#E0E0E0',
            insertbackground=NOKIA_WHITE,
            wrap=tk.WORD,
            state=tk.DISABLED,
            relief=tk.FLAT,
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

        # Tag styles for log
        self.log_text.tag_config('header',  foreground='#7EC8FF', font=('Consolas', 9, 'bold'))
        self.log_text.tag_config('ok',      foreground='#66DD66', font=('Consolas', 9, 'bold'))
        self.log_text.tag_config('warning', foreground=NOKIA_AMBER)
        self.log_text.tag_config('error',   foreground='#FF5555', font=('Consolas', 9, 'bold'))
        self.log_text.tag_config('dim',     foreground='#888888')

        # ── Status bar ────────────────────────────────────────────────────────
        status_bar = tk.Frame(self.root, bg=NOKIA_GREY_LIGHT, height=24)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)
        status_bar.pack_propagate(False)

        self.status_var = tk.StringVar(value="Ready")
        tk.Label(status_bar, textvariable=self.status_var,
                 font=('Segoe UI', 8), fg=NOKIA_GREY_DARK, bg=NOKIA_GREY_LIGHT,
                 anchor=tk.W).pack(fill=tk.X, padx=8, pady=3)

    # ------------------------------------------------------------------ config

    def _load_config(self) -> dict:
        default = {'pm_updates_folder': ''}
        if os.path.isfile(self.config_path):
            try:
                with open(self.config_path, 'r', encoding='utf-8') as f:
                    saved = json.load(f)
                default.update(saved)
            except Exception:
                pass
        return default

    def _save_config(self):
        self.config['pm_updates_folder'] = self.folder_var.get().strip()
        self.config['last_updated'] = datetime.now().isoformat()
        try:
            with open(self.config_path, 'w', encoding='utf-8') as f:
                json.dump(self.config, f, indent=4)
        except Exception as e:
            messagebox.showerror("Config Error", f"Could not save config:\n{e}")

    # ------------------------------------------------------------------ helpers

    def _browse_folder(self):
        d = filedialog.askdirectory(
            title="Select PM Update Files Folder",
            initialdir=self.folder_var.get() or os.path.expanduser("~")
        )
        if d:
            self.folder_var.set(d)

    def _open_output_folder(self):
        folder = self.folder_var.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("No Folder", "Please set a valid folder first.")
            return
        try:
            os.startfile(folder)
        except Exception as e:
            messagebox.showerror("Error", f"Could not open folder:\n{e}")

    def _find_engine(self) -> str | None:
        search_dirs = [get_app_base_dir()]
        if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
            search_dirs.insert(0, sys._MEIPASS)
        for d in search_dirs:
            candidate = os.path.join(d, 'pm_merge_engine.py')
            if os.path.isfile(candidate):
                return candidate
        return None

    # ------------------------------------------------------------------ logging

    def log(self, msg: str, tag: str | None = None):
        """Append a line to the log widget.  Handles \\r (carriage-return) updates."""
        self.log_text.config(state=tk.NORMAL)

        if msg.startswith('\r'):
            # Overwrite the last line
            self.log_text.delete("end-2l", "end-1l")
            msg = msg[1:]

        if not msg.endswith('\n'):
            msg += '\n'

        if tag:
            self.log_text.insert(tk.END, msg, tag)
        else:
            self.log_text.insert(tk.END, msg)

        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)

    def clear_log(self):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.delete('1.0', tk.END)
        self.log_text.config(state=tk.DISABLED)

    def update_status(self, msg: str):
        self.status_var.set(msg)

    def update_progress(self, current: int, total: int | None = None):
        if total is not None and total > 0:
            self.progress_total = total
            self.progress.config(maximum=total)
        if self.progress_total > 0:
            pct = (current / self.progress_total) * 100
            self.progress['value'] = pct
            self.progress_info_var.set(
                f"{current:,} / {self.progress_total:,}  ({pct:.0f}%)"
            )

    def _parse_progress(self, line: str):
        """Extract PROGRESS: N/M rows (P%) lines emitted by the engine."""
        if 'PROGRESS:' in line or ('/' in line and 'rows' in line):
            m = re.search(r'(\d[\d,]*)/(\d[\d,]*)\s+rows\s+\((\d+\.?\d*)%\)', line)
            if m:
                current = int(m.group(1).replace(',', ''))
                total   = int(m.group(2).replace(',', ''))
                self.root.after(0, self.update_progress, current, total)
                return True
        return False

    # ------------------------------------------------------------------ run

    def run_merge(self):
        folder = self.folder_var.get().strip()
        if not folder:
            messagebox.showwarning("No Folder",
                                   "Please select the PM updates folder first.",
                                   parent=self.root)
            return
        if not os.path.isdir(folder):
            messagebox.showerror("Folder Not Found",
                                 f"Folder does not exist:\n{folder}",
                                 parent=self.root)
            return

        engine = self._find_engine()
        if not engine:
            messagebox.showerror(
                "Engine Not Found",
                "Cannot locate pm_merge_engine.py.\n\n"
                "Place pm_merge_engine.py in the same folder as this application.",
                parent=self.root
            )
            return

        # Optionally reset the processed-file state
        if self.reset_state_var.get():
            state_path = os.path.join(folder, 'pm_merge_state.json')
            if os.path.isfile(state_path):
                try:
                    os.remove(state_path)
                    self.log("[INFO] Processed-file tracker reset — all files will be reprocessed.", 'warning')
                except Exception as e:
                    self.log(f"[WARN] Could not delete state file: {e}", 'warning')
            self.reset_state_var.set(False)

        self._save_config()

        args = ['--folder', folder]

        # UI state
        self.run_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.NORMAL)
        self.is_running = True
        self.progress['value'] = 0
        self.progress_info_var.set("")
        self.clear_log()
        self.update_status("Running…")

        self.log('=' * 70, 'header')
        self.log('  Nokia PM Bi-Weekly Merge Tool', 'header')
        self.log(f'  Folder  : {folder}', 'header')
        self.log(f'  Started : {datetime.now().strftime("%Y-%m-%d  %H:%M:%S")}', 'header')
        self.log('=' * 70, 'header')
        self.log('')

        self.thread = threading.Thread(
            target=self._execute_engine,
            args=(engine, args),
            daemon=True
        )
        self.thread.start()

    def _execute_engine(self, engine_path: str, args: list[str]):
        """Mirror the execution pattern from pm_bulk_gui.py exactly."""
        try:
            if getattr(sys, 'frozen', False):
                # ---- Frozen EXE: runpy path ----
                buf = io.StringIO()
                orig_argv = sys.argv[:]
                sys.argv   = [engine_path] + args

                def _stream():
                    content = buf.getvalue()
                    if content:
                        buf.truncate(0)
                        buf.seek(0)
                        for line in content.replace('\r\n', '\n').split('\n'):
                            if line:
                                self.root.after(0, self.log, line)
                                self._parse_progress(line)

                def _poll():
                    _stream()
                    if self.is_running:
                        self.root.after(200, _poll)

                self.root.after(200, _poll)

                try:
                    with contextlib.redirect_stdout(buf), contextlib.redirect_stderr(buf):
                        runpy.run_path(engine_path, run_name='__main__')
                    exit_code = 0
                except SystemExit as se:
                    exit_code = se.code if se.code is not None else 0
                except Exception as exc:
                    self.root.after(0, self.log, f"[ERROR] {exc}", 'error')
                    import traceback
                    self.root.after(0, self.log, traceback.format_exc(), 'error')
                    exit_code = 1
                finally:
                    _stream()
                    sys.argv = orig_argv

            else:
                # ---- Dev: subprocess path ----
                cmd = [sys.executable, engine_path] + args
                self.root.after(0, self.log, f"[CMD] {' '.join(cmd)}", 'dim')
                self.root.after(0, self.log, '')

                self.process = subprocess.Popen(
                    cmd,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    universal_newlines=False,
                    bufsize=0,
                    env={**os.environ,
                         'PYTHONIOENCODING': 'utf-8',
                         'PYTHONUNBUFFERED': '1'}
                )

                line_buffer = ""
                while True:
                    if not self.is_running:
                        break
                    ch = self.process.stdout.read(1)
                    if not ch:
                        break
                    try:
                        ch = ch.decode('utf-8', errors='replace')
                    except Exception:
                        continue

                    if ch == '\r':
                        if line_buffer:
                            self.root.after(0, self.log, '\r' + line_buffer)
                            self._parse_progress(line_buffer)
                            line_buffer = ""
                    elif ch == '\n':
                        if line_buffer:
                            self.root.after(0, self.log, line_buffer)
                            self._parse_progress(line_buffer)
                            line_buffer = ""
                    else:
                        line_buffer += ch

                if line_buffer:
                    self.root.after(0, self.log, line_buffer)

                self.process.wait()
                exit_code = self.process.returncode

            # ---- Result ----
            if exit_code == 0:
                self.root.after(0, self.log, '')
                self.root.after(0, self.log, '=' * 70, 'header')
                self.root.after(0, self.log, '  [OK] Merge completed successfully!', 'ok')
                self.root.after(0, self.log, '=' * 70, 'header')
                self.root.after(0, self.update_status, "Merge completed successfully")
                self.root.after(0, messagebox.showinfo, "Success",
                                "Merge completed.\n\nOutput: PM_Merge_Output.xlsx")
            else:
                self.root.after(0, self.log, '')
                self.root.after(0, self.log, '=' * 70, 'header')
                self.root.after(0, self.log,
                                f"  [ERROR] Merge failed (exit code: {exit_code})", 'error')
                self.root.after(0, self.log, '=' * 70, 'header')
                self.root.after(0, self.update_status, f"Merge failed (exit code: {exit_code})")
                self.root.after(0, messagebox.showerror, "Error",
                                "Merge failed. Check the output log for details.")

        except Exception as e:
            import traceback as tb
            self.root.after(0, self.log, f"\n[ERROR] {e}", 'error')
            self.root.after(0, self.log, tb.format_exc(), 'error')
            self.root.after(0, self.update_status, "Error occurred")
            self.root.after(0, messagebox.showerror, "Error", f"An error occurred:\n{e}")

        finally:
            self.root.after(0, self._finish)

    def stop_merge(self):
        if not self.is_running:
            return
        if messagebox.askyesno("Confirm Stop",
                               "Stop the running merge?\n\n"
                               "The output file may be incomplete.",
                               parent=self.root):
            self.is_running = False
            if self.process:
                try:
                    self.process.terminate()
                except Exception:
                    pass
            self.log('')
            self.log('[WARNING] Merge stopped by user.', 'warning')
            self.update_status("Stopped by user")
            self._finish()

    def _finish(self):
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

    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    app = PMМergeGUI(root)

    root.update_idletasks()
    w = root.winfo_width()
    h = root.winfo_height()
    x = (root.winfo_screenwidth()  // 2) - (w // 2)
    y = (root.winfo_screenheight() // 2) - (h // 2)
    root.geometry(f'{w}x{h}+{x}+{y}')

    root.mainloop()


if __name__ == '__main__':
    main()
