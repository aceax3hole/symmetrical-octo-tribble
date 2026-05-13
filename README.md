# CR Status Report Automation Suite

A production-deployed Python automation suite built for a national T-Mobile program at Nokia, replacing a heavily manual Excel-and-email workflow with a fully automated, GUI-driven reporting pipeline. The tools here manage hundreds of Change Requests (CRs) across dozens of Project Managers, generating formatted Excel workbooks, tracking PM updates, and preparing bi-weekly stakeholder reports — all driven from SharePoint-synced data sources.

---

## Why This Exists

The team was managing a national construction program with hundreds of active CRs spread across many PMs. The old process:

- Manually copy-paste rows from a master tracker into per-PM workbooks
- Email those workbooks out, wait for replies
- Manually re-merge PM updates back into the master
- Manually format and distribute a bi-weekly meeting report

This suite automates all of it. What previously took hours of error-prone manual work now runs in minutes from a single click.

---

## Repository Structure

```
.
├── cr_report_generator/        # Main CR Status Report tool
│   ├── pm_bulk.py              # Core data processing engine (~3,500 lines)
│   ├── pm_bulk_gui.py          # Nokia-branded Tkinter GUI frontend
│   ├── config_manager.py       # JSON-backed configuration with path validation
│   ├── nokia_theme.py          # Brand color palette constants
│   ├── performance_history.py  # Execution-time tracking for ETA estimates
│   ├── cr_report_generator.spec  # PyInstaller packaging spec
│   └── build_exe.bat           # One-click EXE build script
├── bi_weekly_merge_engine/     # Bi-Weekly meeting report aggregator
│   ├── pm_merge_engine.py      # Stateful merge engine with deduplication
│   ├── pm_merge_gui.py         # Nokia-branded GUI for the merge tool
│   └── pm_merge.spec           # PyInstaller spec
├── docs/
│   ├── USER_GUIDE.md
│   ├── QUICK_START.md
│   └── DISTRIBUTION_CHECKLIST.md
└── requirements.txt
```

---

## Tools

### 1. CR Report Generator (`cr_report_generator/`)

The main automation engine. It reads from SharePoint-synced Excel/xlsm workbooks and produces formatted reports through seven distinct workflows:

| Workflow | What it does |
|---|---|
| Generate Standard Master Report | Filters CRs by Cx Start date and construction status, produces the master tracker |
| Generate Unfiltered Master Report | Full export with no filters — all outstanding items |
| Generate Bi-Weekly Report | Builds the formatted bi-weekly stakeholder meeting report |
| Create Missing PM Reports | Provisions new per-PM workbooks for PMs who have CRs but no report yet |
| Refresh All PM Reports | Pushes updated CR data into every existing PM workbook |
| Merge PM Bulk Updates | Pulls PM-entered updates back into the master tracker |
| Merge Bi-Weekly Updates | Integrates bi-weekly meeting notes and rotates the "Previous Date" column |

#### Architecture

```
pm_bulk_gui.py          ← Tkinter GUI (subprocess-launches pm_bulk.py)
       │
       ├── config_manager.py   ← Loads/saves cr_report_config.json, validates paths
       │
       └── pm_bulk.py          ← Business logic: pandas transforms, openpyxl
                                  formatting, Excel COM automation via win32com,
                                  MSAL token auth for SharePoint/Graph API calls
```

The GUI is compiled to a lean ~15-25 MB standalone `.exe` via PyInstaller. `pm_bulk.py` and `config_manager.py` remain as external `.py` files alongside the `.exe`, so business logic can be updated without rebuilding — users just replace the script files.

#### Key Engineering Details

**Data Pipeline (`pm_bulk.py`)**

- Reads the master `All Years CR Report.xlsm` plus several supplementary xlsx files (cancelled lines, supplier holds, end remarks, market contacts) using `pandas` with `openpyxl` engine
- Applies multi-step join and transformation logic: filters by construction status, computes derived columns, reconciles PM update tags, handles "smart tag" logic for PM review status
- Writes output workbooks with `openpyxl` direct styling (fonts, fills, borders, column widths, frozen panes) — no template dependency for the master report
- Handles Excel COM automation via `win32com.client` for workbooks that require macro execution (xlsm files)
- Authenticates to Microsoft Graph / SharePoint via MSAL device-code or client-credentials flow for remote data pulls when needed

**Configuration System (`config_manager.py`)**

Rather than hardcoding paths (which differ across team members' machines), the app uses a JSON config file (`cr_report_config.json`) that persists across sessions. On first launch, a setup wizard walks the user through configuring:

- SharePoint sync folder roots (Custom Data, PM Contacts, All Years Archive, PM Reports Base)
- Auto-derived template paths (computed relative to PM Reports Base — no manual entry needed)
- Output directory overrides

Validation runs before any workflow executes, surfacing missing paths or files with clear error messages rather than cryptic runtime failures.

**Performance History (`performance_history.py`)**

The GUI shows a real-time ETA during long-running workflows. `PerformanceHistory` records execution times per workflow to a JSON sidecar file, computing a rolling average for more accurate future estimates. On the first run of a new workflow the ETA is a static estimate; after that it adapts to the actual observed runtimes on that machine.

**GUI Design (`pm_bulk_gui.py`)**

Built with standard `tkinter` / `ttk` — no third-party GUI framework required. Key design decisions:

- Workflows run in a background `threading.Thread` so the GUI stays responsive
- `subprocess.Popen` with `stdout=PIPE, stderr=STDOUT` streams `pm_bulk.py` output line-by-line into a `ScrolledText` console widget in real time
- A first-run setup wizard (multi-page `Toplevel` dialog) and a settings dialog (tabbed `Notebook`) are implemented as self-contained classes to keep the main window logic clean
- The Nokia logo is loaded at runtime from a bundled PNG, scaled with Pillow if available, falling back to `tk.PhotoImage` — so the EXE works whether Pillow is installed or not

---

### 2. Bi-Weekly Merge Engine (`bi_weekly_merge_engine/`)

A separate, standalone tool for the bi-weekly meeting reporting cycle.

PMs each fill out their own copy of a bi-weekly update workbook, then drop the completed files into a shared folder. The merge engine:

1. Scans the folder for `.xlsx` / `.xlsm` PM update files
2. Reads the `PM Update` sheet from each file, keyed on `Equote CQT Integration ID Or Quote ID`
3. Deduplicates and merges records, tracking which files have already been processed in a `pm_merge_state.json` sidecar (so reruns are idempotent)
4. Writes a consolidated `PM_Merge_Output.xlsx` with styled headers, auto-fit columns, and frozen panes — ready to VLOOKUP/XLOOKUP back into the master tracker

#### Key Engineering Details

**Stateful Processing (`pm_merge_engine.py`)**

The engine maintains a `pm_merge_state.json` file in the target folder that records the modification time and row count of every file it has processed. On subsequent runs it skips unchanged files, appending only new or changed records. This makes it safe to run repeatedly as PMs submit updates throughout the reporting period without producing duplicates.

**Conflict Resolution**

When the same CR key appears in multiple PM files, the engine uses a defined column priority — later-submitted timestamps win for date fields, while free-text update columns are concatenated with source attribution. This avoids silent data loss while still producing a single merged row per CR.

**Output Formatting**

Uses `openpyxl` directly (not xlsxwriter) for full control over cell styles. Output includes:
- Bold, colored header row matching the Nokia brand palette
- Column widths auto-calculated from content length, capped to prevent runaway wide columns
- Frozen top row + left primary-key column for easy navigation in large outputs
- Metadata columns appended: source file name, processed timestamp, row count at time of merge

---

## Technical Stack

| Layer | Technology |
|---|---|
| Language | Python 3.8+ |
| Data processing | pandas, numpy |
| Excel I/O | openpyxl, xlrd, win32com (COM automation) |
| Authentication | MSAL (Microsoft Authentication Library) |
| HTTP | requests |
| GUI | tkinter / ttk (stdlib) |
| Packaging | PyInstaller |
| Config persistence | JSON (stdlib) |

---

## Building the EXE

```bash
# Install dependencies
pip install -r requirements.txt

# Build CR Report Generator
cd cr_report_generator
pyinstaller cr_report_generator.spec
# or: build_exe.bat

# Build Bi-Weekly Merge Tool
cd ../bi_weekly_merge_engine
pyinstaller pm_merge.spec
```

Outputs land in `dist/` inside each tool's folder.

---

## Design Principles

**Lean EXE, hot-swappable scripts.** The compiled `.exe` contains only the GUI and its stdlib dependencies. All business logic (`pm_bulk.py`, `config_manager.py`) stays as plain `.py` files alongside the `.exe`. This means the team can receive a script update by simply replacing a `.py` file — no redistribution of the binary required.

**No credentials in code.** MSAL handles all Microsoft 365 authentication. Client IDs and tenant information are loaded from the user's config file at runtime, never hardcoded.

**Fail loud before running.** Config validation runs before any workflow launches. If a required path doesn't exist or a file is missing, the user sees a clear error dialog with the specific problem — not a Python traceback mid-workflow after partial work has already been done.

**Idempotent merges.** Both the PM bulk merge and the bi-weekly merge engine are designed to be run multiple times safely. State files track what's been processed; reruns skip already-processed input without producing duplicates.

---

## Context

This suite was built and deployed for a national T-Mobile deployment program managed by Nokia. It's actively used by the program team to manage the full CR lifecycle: from report generation through PM update collection, reconciliation, and stakeholder reporting. All data is processed locally against SharePoint-synced folders — no data leaves the local machine or the organization's Microsoft 365 environment.
