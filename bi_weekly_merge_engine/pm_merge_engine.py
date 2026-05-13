"""
PM Bi-Weekly Merge Engine
Aggregates PM-returned bi-weekly update files into a single output workbook.

Usage:
    python pm_merge_engine.py --folder <path_to_pm_update_files>

Output:
    <folder>/PM_Merge_Output.xlsx   – updated each run (cumulative)
    <folder>/pm_merge_state.json    – tracks which files have been processed

The output file contains only the primary key, date input columns, update text
columns, routing-correction notes, and tracking metadata.  It is designed to
be VLOOKUP / XLOOKUP'd back into the organizer's master.
"""

import argparse
import glob
import json
import os
import sys
import re
import traceback
from datetime import datetime, date

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ============================================================================
# CONSTANTS
# ============================================================================

PM_SHEET_NAME   = "PM Update"
OUTPUT_FILENAME = "PM_Merge_Output.xlsx"
STATE_FILENAME  = "pm_merge_state.json"

KEY_COL              = "Equote CQT Integration ID Or Quote ID"
QUOTE_ID_CONCAT_COL  = "Quote ID Concatenated"
STATUS_COL           = "CR Status_Current"

# All Years column names
ALL_YEARS_FINAL_APPROVAL_COL    = "Final Approval"
ALL_YEARS_EQUOTE_REQUESTED_COL  = "eQuote Last Requested"

# The five date input columns PMs are supposed to fill
DATE_INPUT_COLS = [
    "Current Update: PM Review ETA",
    "Current Update: eQuote Submitted Date per PM",
    "Current Update: CPO Expected Date per PM",
    "Current Update: Invoice ETA per PM",
    "Current Update: Date of Latest MS to be actualized per PM",
]

# Text input columns
TEXT_INPUT_COLS = [
    "Updates from meeting held this week (current)",
    "Action Owner from meeting held this week (current)",
]

# Metadata columns written only to the output file
META_COLS = [
    "Last Updated By",
    "Last Updated At",
    "Misroute Notes",
    "Contributing Files",
]

ALL_OUTPUT_COLS = (
    [KEY_COL, QUOTE_ID_CONCAT_COL, STATUS_COL]
    + DATE_INPUT_COLS
    + TEXT_INPUT_COLS
    + META_COLS
)

# ============================================================================
# STATUS → ALLOWED DATE COLUMNS
# Matching is done by checking if the status string contains one of the
# pattern keys (case-insensitive).  Order matters: more-specific first.
# ============================================================================
STATUS_ROUTING = [
    # (status_substring,         [allowed_date_cols])
    ("CR in PM Review",          ["Current Update: PM Review ETA",
                                  "Current Update: eQuote Submitted Date per PM",
                                  "Current Update: CPO Expected Date per PM"]),
    ("CPO Pending",              ["Current Update: eQuote Submitted Date per PM",
                                  "Current Update: CPO Expected Date per PM"]),
    ("TMO to modify",            ["Current Update: eQuote Submitted Date per PM",
                                  "Current Update: CPO Expected Date per PM"]),
    ("TMO cancelled",            ["Current Update: eQuote Submitted Date per PM",
                                  "Current Update: CPO Expected Date per PM"]),
    ("MS #",                     ["Current Update: Date of Latest MS to be actualized per PM"]),
    ("Final",                    ["Current Update: Invoice ETA per PM"]),   # Final *Invoice Pending
    ("CR in PD Review",          []),   # CDE territory
    ("CR in RF Review",          []),
]

def allowed_date_cols_for_status(status: str) -> list[str]:
    """Return the list of date columns that are valid for the given CR status."""
    if not status or pd.isna(status):
        return []
    s = str(status).strip().lower()
    for pattern, cols in STATUS_ROUTING:
        if pattern.lower() in s:
            return cols
    return []


# ============================================================================
# HELPERS
# ============================================================================

def _progress(current: int, total: int, label: str = ""):
    pct = (current / total * 100) if total else 0
    msg = f"PROGRESS: {current:,}/{total:,} rows ({pct:.1f}%)"
    if label:
        msg += f"  — {label}"
    print(msg, flush=True)


def _info(msg: str):
    print(f"  {msg}", flush=True)


def _warn(msg: str):
    print(f"  [WARN] {msg}", flush=True)


def _ok(msg: str):
    print(f"  [OK]   {msg}", flush=True)


def _err(msg: str):
    print(f"  [ERROR] {msg}", flush=True)


def _banner(msg: str):
    print(f"\n{'─'*70}\n  {msg}\n{'─'*70}", flush=True)


def _try_parse_date(value) -> datetime | None:
    """
    Attempt to coerce a cell value to a datetime.
    Returns None if the value is blank/NaN or cannot be parsed.
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, (datetime, date)):
        if isinstance(value, date) and not isinstance(value, datetime):
            return datetime(value.year, value.month, value.day)
        return value
    s = str(value).strip()
    if not s or s.lower() == "nan":
        return None
    try:
        return pd.to_datetime(s, dayfirst=False).to_pydatetime()
    except Exception:
        return None


def _is_text_only(value) -> bool:
    """True if value is a non-empty string that cannot be parsed as a date."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return False
    s = str(value).strip()
    if not s or s.lower() == "nan":
        return False
    return _try_parse_date(value) is None


def _later_date(a: datetime | None, b: datetime | None) -> datetime | None:
    if a is None:
        return b
    if b is None:
        return a
    return a if a >= b else b


def _is_empty(val) -> bool:
    if val is None:
        return True
    if isinstance(val, float) and pd.isna(val):
        return True
    s = str(val).strip()
    return not s or s.lower() == "nan"


# ============================================================================
# STATE: track which files have been processed
# ============================================================================

def _load_state(folder: str) -> dict:
    path = os.path.join(folder, STATE_FILENAME)
    if os.path.isfile(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {"processed_files": {}}


def _save_state(folder: str, state: dict):
    path = os.path.join(folder, STATE_FILENAME)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(state, f, indent=2)


# ============================================================================
# DISCOVER PM UPDATE FILES
# ============================================================================

def _find_pm_files(folder: str, state: dict) -> tuple[list[str], list[str]]:
    """
    Return (new_files, skipped_files).
    Excludes the output file itself and the state file.
    """
    already = set(state.get("processed_files", {}).keys())
    new_files     = []
    skipped_files = []

    for fname in sorted(os.listdir(folder)):
        if fname.lower() == OUTPUT_FILENAME.lower():
            continue
        if fname.lower() == STATE_FILENAME.lower():
            continue
        if not (fname.lower().endswith(".xlsx") or fname.lower().endswith(".xlsm")):
            continue
        full = os.path.join(folder, fname)
        if fname in already:
            skipped_files.append(fname)
        else:
            new_files.append(full)

    return new_files, skipped_files


# ============================================================================
# READ ONE PM FILE
# ============================================================================

def _read_pm_file(filepath: str) -> pd.DataFrame | None:
    """
    Read the PM Update sheet from a returned PM file.
    Returns a DataFrame with only the relevant columns, or None on failure.
    """
    fname = os.path.basename(filepath)
    try:
        df = pd.read_excel(
            filepath,
            sheet_name=PM_SHEET_NAME,
            engine="openpyxl",
            dtype=str,
        )
    except Exception as exc:
        _warn(f"{fname}: could not read sheet '{PM_SHEET_NAME}': {exc}")
        return None

    # Verify key column exists
    if KEY_COL not in df.columns:
        _warn(f"{fname}: missing key column '{KEY_COL}' — skipping")
        return None

    # Keep only columns we care about; tolerate missing ones
    wanted = [KEY_COL, QUOTE_ID_CONCAT_COL, STATUS_COL] + DATE_INPUT_COLS + TEXT_INPUT_COLS
    available = [c for c in wanted if c in df.columns]
    missing   = [c for c in wanted if c not in df.columns]
    if missing:
        _warn(f"{fname}: missing columns (will treat as empty): {missing}")

    df = df[available].copy()

    # Add any missing columns as empty
    for c in wanted:
        if c not in df.columns:
            df[c] = None

    # Drop rows with no key
    df = df[df[KEY_COL].notna() & (df[KEY_COL].str.strip() != "")]
    df[KEY_COL] = df[KEY_COL].str.strip()

    return df


# ============================================================================
# DATE ROUTING CORRECTION
# ============================================================================

def _route_and_correct(row: pd.Series, source_file: str) -> tuple[pd.Series, str]:
    """
    For a single PM data row:
      1. Parse each date input column.
      2. Check if the date is in a column allowed for that status.
      3. If not: attempt to move it to the correct column.
      4. If a date cell contains non-parseable text: move text to Updates column.

    Returns (corrected_row, misroute_notes_string).
    """
    row = row.copy()
    status = str(row.get(STATUS_COL, "") or "").strip()
    allowed = allowed_date_cols_for_status(status)
    notes   = []

    # Single correct target for misrouted dates (only when there is exactly one)
    single_target = allowed[0] if len(allowed) == 1 else None

    for dcol in DATE_INPUT_COLS:
        raw = row.get(dcol)
        if _is_empty(raw):
            continue

        parsed = _try_parse_date(raw)

        # --- Text in a date cell ---
        if parsed is None and _is_text_only(raw):
            # If this column is already correct for the status, try to salvage a
            # date from the mixed content (e.g. "4/15/2026 - pending review").
            # If a date is found, clean the cell to just the date so it flows
            # through normal merge logic.  If no date is found, leave as-is and
            # skip — do NOT evict to the Updates column.
            if dcol in allowed:
                date_match = re.search(r'\b(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})\b', str(raw))
                if date_match:
                    extracted = _try_parse_date(date_match.group(1))
                    if extracted:
                        row[dcol] = extracted.strftime("%m/%d/%Y")
                        # Move the non-date text remainder to the Updates column
                        text_remainder = re.sub(r'\b\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4}\b', '', str(raw))
                        text_remainder = text_remainder.strip(" -–—|,;:")
                        if text_remainder:
                            updates_col = "Updates from meeting held this week (current)"
                            existing = str(row.get(updates_col, "") or "").strip()
                            if existing and existing.lower() != "nan":
                                row[updates_col] = f"{existing} | {text_remainder}"
                            else:
                                row[updates_col] = text_remainder
                            notes.append(
                                f"Mixed content in '{dcol}': date extracted, "
                                f"text moved to Updates: \"{text_remainder[:60]}\""
                            )
                        continue
                # No extractable date — leave the cell alone, don't evict
                continue
            text_val = str(raw).strip()
            # Skip column-header artifacts (the column name itself is not content)
            all_col_names = set(DATE_INPUT_COLS + TEXT_INPUT_COLS + [KEY_COL, STATUS_COL])
            if text_val in all_col_names:
                row[dcol] = None
                continue
            updates_col = "Updates from meeting held this week (current)"
            existing = str(row.get(updates_col, "") or "").strip()
            if existing and existing.lower() != "nan":
                row[updates_col] = f"{existing} | {text_val}"
            else:
                row[updates_col] = text_val
            row[dcol] = None
            notes.append(f"Text moved from '{dcol}' → Updates: \"{text_val[:60]}\"")
            continue

        if parsed is None:
            continue  # truly empty after all attempts

        # --- Date in wrong column ---
        if dcol not in allowed and allowed:
            # Move to the single correct column if one exists
            if single_target:
                existing_target = _try_parse_date(row.get(single_target))
                row[single_target] = _later_date(parsed, existing_target)
                row[dcol] = None
                notes.append(
                    f"Date {parsed.strftime('%m/%d/%Y')} moved from '{dcol}' → '{single_target}' "
                    f"(status: {status})"
                )
            else:
                # Multiple allowed columns — can't auto-route; just flag it
                notes.append(
                    f"Date {parsed.strftime('%m/%d/%Y')} in '{dcol}' may be misrouted "
                    f"(status: {status}; allowed: {allowed})"
                )

    return row, "; ".join(notes)


# ============================================================================
# MERGE ONE PM ROW INTO MASTER OUTPUT
# ============================================================================

def _merge_row(master_row: pd.Series, pm_row: pd.Series, pm_fname: str, run_ts: str) -> pd.Series:
    """
    Merge pm_row values into master_row.

    Date columns  : keep the later date.
    Text columns  : if master empty → take PM; if both populated → append with ' | '.
    Meta columns  : update tracking fields.
    Status column : always take the PM file's value (it is the source of truth for status).
    """
    out = master_row.copy()

    changed = False

    # Quote ID Concatenated — take PM's value if master is empty
    pm_qid = pm_row.get(QUOTE_ID_CONCAT_COL)
    if not _is_empty(pm_qid) and _is_empty(master_row.get(QUOTE_ID_CONCAT_COL)):
        out[QUOTE_ID_CONCAT_COL] = str(pm_qid).strip()

    # Status — take PM's value if present
    pm_status = pm_row.get(STATUS_COL)
    if not _is_empty(pm_status):
        out[STATUS_COL] = pm_status

    # Date columns
    for dcol in DATE_INPUT_COLS:
        pm_val = _try_parse_date(pm_row.get(dcol))
        if pm_val is None:
            continue
        master_val = _try_parse_date(master_row.get(dcol))
        merged = _later_date(master_val, pm_val)
        if merged != master_val:
            changed = True
        out[dcol] = merged.strftime("%m/%d/%Y") if merged else None

    # Text columns
    for tcol in TEXT_INPUT_COLS:
        pm_val = str(pm_row.get(tcol, "") or "").strip()
        if not pm_val or pm_val.lower() == "nan" or pm_val == tcol:
            continue
        master_val = str(master_row.get(tcol, "") or "").strip()
        if master_val.lower() in ("nan", "none", ""):
            master_val = ""
        if not master_val:
            out[tcol] = pm_val
            changed = True
        elif pm_val not in master_val:          # avoid duplicating identical text
            out[tcol] = f"{master_val} | {pm_val}"
            changed = True

    # Misroute notes — append if new note exists
    new_note = pm_row.get("_misroute_notes_", "")
    if new_note:
        existing_note = str(master_row.get("Misroute Notes", "") or "").strip()
        if existing_note.lower() in ("nan", "none", ""):
            existing_note = ""
        if existing_note:
            out["Misroute Notes"] = f"{existing_note} | {new_note}"
        else:
            out["Misroute Notes"] = new_note
        changed = True

    # Contributing files
    existing_files = str(master_row.get("Contributing Files", "") or "").strip()
    if existing_files.lower() in ("nan", "none", ""):
        existing_files = ""
    file_set = set(f.strip() for f in existing_files.split(";") if f.strip()) if existing_files else set()
    file_set.add(pm_fname)
    out["Contributing Files"] = "; ".join(sorted(file_set))

    if changed:
        out["Last Updated By"] = pm_fname
        out["Last Updated At"] = run_ts

    return out


# ============================================================================
# LOAD / INITIALISE OUTPUT FILE
# ============================================================================

def _load_output(folder: str) -> pd.DataFrame:
    """Load existing output file, or return an empty DataFrame."""
    path = os.path.join(folder, OUTPUT_FILENAME)
    if os.path.isfile(path):
        try:
            df = pd.read_excel(path, engine="openpyxl", dtype=str)
            # Ensure all expected columns exist
            for c in ALL_OUTPUT_COLS:
                if c not in df.columns:
                    df[c] = None
            _info(f"Loaded existing output: {len(df):,} rows")
            return df
        except Exception as exc:
            _warn(f"Could not load existing output ({exc}); starting fresh.")
    return pd.DataFrame(columns=ALL_OUTPUT_COLS)


# ============================================================================
# WRITE OUTPUT WITH LIGHT FORMATTING
# ============================================================================

def _write_output(df: pd.DataFrame, folder: str):
    path = os.path.join(folder, OUTPUT_FILENAME)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PM Merge Output"

    # ---- Header style ----
    hdr_fill   = PatternFill("solid", fgColor="005AFF")   # Nokia Blue
    hdr_font   = Font(name="Segoe UI", bold=True, color="FFFFFF", size=10)
    hdr_align  = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin       = Side(style="thin", color="CCCCCC")
    thin_border = Border(left=thin, right=thin, bottom=thin)

    # Write headers
    for col_idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font   = hdr_font
        cell.fill   = hdr_fill
        cell.alignment = hdr_align
        cell.border = thin_border

    ws.row_dimensions[1].height = 38

    # ---- Data rows ----
    body_font  = Font(name="Segoe UI", size=9)
    body_align = Alignment(vertical="top", wrap_text=False)
    flag_fill  = PatternFill("solid", fgColor="FFF2CC")   # light amber for misroute rows

    for row_idx, (_, row) in enumerate(df.iterrows(), start=2):
        has_misroute = bool(str(row.get("Misroute Notes", "") or "").strip())
        for col_idx, col_name in enumerate(df.columns, start=1):
            val = row[col_name]
            # Normalise NaN/None to empty string for Excel
            if pd.isna(val) if isinstance(val, float) else val is None:
                val = ""
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font      = body_font
            cell.alignment = body_align
            if has_misroute:
                cell.fill = flag_fill

    # ---- Column widths ----
    col_widths = {
        KEY_COL:                   24,
        QUOTE_ID_CONCAT_COL:       22,
        STATUS_COL:                28,
        "Current Update: PM Review ETA":                    18,
        "Current Update: eQuote Submitted Date per PM":     22,
        "Current Update: CPO Expected Date per PM":         22,
        "Current Update: Invoice ETA per PM":               18,
        "Current Update: Date of Latest MS to be actualized per PM": 28,
        "Updates from meeting held this week (current)":    40,
        "Action Owner from meeting held this week (current)": 24,
        "Last Updated By":         30,
        "Last Updated At":         20,
        "Misroute Notes":          45,
        "Contributing Files":      45,
    }
    for col_idx, col_name in enumerate(df.columns, start=1):
        width = col_widths.get(col_name, 16)
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    # Freeze header row
    ws.freeze_panes = "A2"

    # Auto-filter
    ws.auto_filter.ref = f"A1:{get_column_letter(len(df.columns))}1"

    wb.save(path)
    _ok(f"Output written → {path}")


# ============================================================================
# ALL YEARS INTEGRATION
# ============================================================================

def _load_cr_report_config() -> dict:
    """
    Load cr_report_config.json from the same directory as the executable/script.
    Returns an empty dict if not found.
    """
    if getattr(sys, 'frozen', False):
        search_dir = os.path.dirname(sys.executable)
    else:
        search_dir = os.path.dirname(os.path.abspath(__file__))

    cfg_path = os.path.join(search_dir, "cr_report_config.json")
    if os.path.isfile(cfg_path):
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as exc:
            _warn(f"Could not read cr_report_config.json: {exc}")
    else:
        _warn(f"cr_report_config.json not found in {search_dir}")
    return {}


def _find_latest_all_years_file(all_years_dir: str, specific_date: str | None = None) -> str | None:
    """
    Locate the All Years file.
    - If specific_date given (format M-D-YYYY), look for TMO CR Report (All Years)_{date}.xlsm
    - Otherwise pick the latest TMO CR Report (All Years)_*.xlsm by filename sort.
    - Falls back to 'All Years CR Report.xlsm' if no dated files exist.
    """
    if not all_years_dir or not os.path.isdir(all_years_dir):
        return None

    if specific_date:
        path = os.path.join(all_years_dir, f"TMO CR Report (All Years)_{specific_date}.xlsm")
        if os.path.isfile(path):
            return path
        _warn(f"Dated All Years file not found: TMO CR Report (All Years)_{specific_date}.xlsm")
        return None

    # Auto-detect: latest dated file (alphabetical = date order with M-D-YYYY naming)
    dated = sorted(glob.glob(os.path.join(all_years_dir, "TMO CR Report (All Years)_*.xlsm")))
    if dated:
        return dated[-1]

    # Fallback to static name
    static = os.path.join(all_years_dir, "All Years CR Report.xlsm")
    return static if os.path.isfile(static) else None


def _load_all_years_lookup(filepath: str) -> dict:
    """
    Load the All Years file and build a lookup keyed by Quote ID Concatenated:
        { qid: {'final_approval': datetime|None, 'equote_last_requested': datetime|None} }

    All rows sharing the same Quote ID Concatenated contribute to the same entry;
    the latest non-null date wins for each field.
    """
    _info(f"Loading All Years file: {os.path.basename(filepath)}")
    try:
        df = pd.read_excel(filepath, dtype=str)
    except Exception as exc:
        _warn(f"Could not load All Years file: {exc}")
        return {}

    if QUOTE_ID_CONCAT_COL not in df.columns:
        _warn(f"All Years file missing '{QUOTE_ID_CONCAT_COL}' — cannot apply overrides.")
        return {}

    missing_cols = [c for c in [ALL_YEARS_FINAL_APPROVAL_COL, ALL_YEARS_EQUOTE_REQUESTED_COL]
                    if c not in df.columns]
    if missing_cols:
        _warn(f"All Years file missing columns (will treat as empty): {missing_cols}")

    lookup: dict = {}
    for _, row in df.iterrows():
        qid = str(row.get(QUOTE_ID_CONCAT_COL, "") or "").strip()
        if not qid:
            continue

        final_approval = (
            _try_parse_date(row.get(ALL_YEARS_FINAL_APPROVAL_COL))
            if ALL_YEARS_FINAL_APPROVAL_COL in df.columns else None
        )
        equote_req = (
            _try_parse_date(row.get(ALL_YEARS_EQUOTE_REQUESTED_COL))
            if ALL_YEARS_EQUOTE_REQUESTED_COL in df.columns else None
        )

        if qid not in lookup:
            lookup[qid] = {"final_approval": None, "equote_last_requested": None}

        if final_approval:
            lookup[qid]["final_approval"] = _later_date(lookup[qid]["final_approval"], final_approval)
        if equote_req:
            lookup[qid]["equote_last_requested"] = _later_date(lookup[qid]["equote_last_requested"], equote_req)

    populated = sum(
        1 for v in lookup.values()
        if v["final_approval"] or v["equote_last_requested"]
    )
    _ok(f"All Years lookup: {len(lookup):,} Quote ID Concatenated values "
        f"({populated:,} with Final Approval or eQuote Last Requested dates)")
    return lookup


def _apply_all_years_overrides(master_df: pd.DataFrame, all_years_lookup: dict) -> tuple[pd.DataFrame, int]:
    """
    Enrich master_df from the All Years lookup using Quote ID Concatenated as the join key.

    Rules:
    - Final Approval date   → always overrides 'Current Update: PM Review ETA'
    - eQuote Last Requested → sets 'Current Update: eQuote Submitted Date per PM'
                              only when that cell is currently empty
    """
    if not all_years_lookup or master_df.empty:
        return master_df, 0

    pm_review_col   = "Current Update: PM Review ETA"
    equote_sub_col  = "Current Update: eQuote Submitted Date per PM"

    df = master_df.copy()
    override_count = 0

    for idx in df.index:
        qid = str(df.at[idx, QUOTE_ID_CONCAT_COL] or "").strip()
        if not qid or qid not in all_years_lookup:
            continue

        entry = all_years_lookup[qid]
        changed = False

        # Final Approval → override PM Review ETA
        final_approval = entry.get("final_approval")
        if final_approval:
            df.at[idx, pm_review_col] = final_approval.strftime("%m/%d/%Y")
            changed = True

        # eQuote Last Requested → eQuote Submitted Date (only if currently empty)
        equote_req = entry.get("equote_last_requested")
        if equote_req and _is_empty(df.at[idx, equote_sub_col]):
            df.at[idx, equote_sub_col] = equote_req.strftime("%m/%d/%Y")
            changed = True

        if changed:
            override_count += 1

    return df, override_count


# ============================================================================
# MAIN PROCESSING LOOP
# ============================================================================

def run(folder: str, all_years_date: str | None = None):
    if not os.path.isdir(folder):
        _err(f"Folder does not exist: {folder}")
        sys.exit(1)

    _banner("PM Bi-Weekly Merge Engine")
    _info(f"Folder : {folder}")

    # ---- Locate All Years file ----
    all_years_lookup: dict = {}
    cfg = _load_cr_report_config()
    all_years_dir = cfg.get("paths", {}).get("all_years_dir", "")
    all_years_file = _find_latest_all_years_file(all_years_dir, all_years_date)
    if all_years_file:
        _info(f"All Years : {all_years_file}")
        all_years_lookup = _load_all_years_lookup(all_years_file)
    else:
        _warn("All Years file not found — Final Approval and eQuote overrides will be skipped.")

    run_ts = datetime.now().strftime("%Y-%m-%d %H:%M")

    # ---- State ----
    state         = _load_state(folder)
    new_files, skipped = _find_pm_files(folder, state)

    _info(f"Files found  : {len(new_files) + len(skipped)}")
    _info(f"New (to process): {len(new_files)}")
    _info(f"Already processed (skipped): {len(skipped)}")

    if skipped:
        for f in skipped:
            _info(f"  [skip] {f}")

    if not new_files:
        _info("No new files to process.  Output file is up to date.")
        # Still write the output so caller always gets a fresh file signal
        master_df = _load_output(folder)
        _write_output(master_df, folder)
        _save_state(folder, state)
        return

    # ---- Load current output ----
    master_df = _load_output(folder)

    # Index master by key for O(1) lookup
    # Use a dict: key → row index in master_df
    if not master_df.empty:
        master_index = {str(k).strip(): i
                        for i, k in enumerate(master_df[KEY_COL])
                        if not _is_empty(k)}
    else:
        master_index = {}

    total_files   = len(new_files)
    rows_updated  = 0
    rows_added    = 0
    files_ok      = 0
    files_failed  = 0
    misroute_count = 0

    for file_num, filepath in enumerate(new_files, start=1):
        fname = os.path.basename(filepath)
        _banner(f"[{file_num}/{total_files}] {fname}")

        pm_df = _read_pm_file(filepath)
        if pm_df is None:
            files_failed += 1
            continue

        _info(f"Rows in PM file: {len(pm_df):,}")
        total_rows = len(pm_df)

        # Filter to only rows where PM actually provided any input
        input_cols_present = [c for c in DATE_INPUT_COLS + TEXT_INPUT_COLS if c in pm_df.columns]
        has_input_mask = pm_df[input_cols_present].apply(
            lambda col: col.map(lambda v: not _is_empty(v))
        ).any(axis=1)
        active_rows = pm_df[has_input_mask].copy()

        _info(f"Rows with PM input: {len(active_rows):,}")

        for row_num, (_, pm_row) in enumerate(active_rows.iterrows(), start=1):
            if row_num % 50 == 0 or row_num == len(active_rows):
                _progress(row_num, len(active_rows), fname)

            key = str(pm_row.get(KEY_COL, "")).strip()
            if not key:
                continue

            # Apply date routing correction to this PM row
            pm_row, misroute_notes = _route_and_correct(pm_row, fname)
            pm_row["_misroute_notes_"] = misroute_notes
            if misroute_notes:
                misroute_count += 1

            if key in master_index:
                # Update existing row
                master_row = master_df.iloc[master_index[key]].copy()
                merged = _merge_row(master_row, pm_row, fname, run_ts)
                master_df.iloc[master_index[key]] = merged
                rows_updated += 1
            else:
                # New key — add row
                new_row = {c: None for c in ALL_OUTPUT_COLS}
                new_row[KEY_COL]    = key
                qid_val = str(pm_row.get(QUOTE_ID_CONCAT_COL, "") or "").strip()
                new_row[QUOTE_ID_CONCAT_COL] = qid_val if qid_val else None
                new_row[STATUS_COL] = str(pm_row.get(STATUS_COL, "") or "").strip()
                new_row["Last Updated By"] = fname
                new_row["Last Updated At"] = run_ts
                new_row["Contributing Files"] = fname
                new_row["Misroute Notes"] = misroute_notes

                for dcol in DATE_INPUT_COLS:
                    v = _try_parse_date(pm_row.get(dcol))
                    new_row[dcol] = v.strftime("%m/%d/%Y") if v else None
                for tcol in TEXT_INPUT_COLS:
                    v = str(pm_row.get(tcol, "") or "").strip()
                    new_row[tcol] = v if v and v.lower() != "nan" and v != tcol else None

                new_series = pd.Series(new_row)
                master_df  = pd.concat([master_df, new_series.to_frame().T],
                                        ignore_index=True)
                master_index[key] = len(master_df) - 1
                rows_added += 1

        # Mark file as processed
        state["processed_files"][fname] = {
            "processed_at": run_ts,
            "rows_with_input": int(len(active_rows)),
        }
        files_ok += 1

    # ---- Apply All Years overrides ----
    all_years_override_count = 0
    if all_years_lookup:
        _banner("Applying All Years overrides")
        master_df, all_years_override_count = _apply_all_years_overrides(master_df, all_years_lookup)
        _ok(f"All Years overrides applied to {all_years_override_count:,} rows")

    # ---- Write output ----
    _banner("Writing output")
    _write_output(master_df, folder)
    _save_state(folder, state)

    # ---- Summary ----
    _banner("Run Summary")
    _info(f"Files processed  : {files_ok}/{total_files}")
    if files_failed:
        _warn(f"Files failed     : {files_failed}")
    _info(f"Rows updated     : {rows_updated:,}")
    _info(f"Rows added (new) : {rows_added:,}")
    _info(f"Misroute corrections: {misroute_count:,}")
    if all_years_lookup:
        _info(f"All Years overrides : {all_years_override_count:,}")
    _info(f"Output file      : {os.path.join(folder, OUTPUT_FILENAME)}")
    _ok("Done.")


# ============================================================================
# CLI ENTRY POINT
# ============================================================================

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="PM Bi-Weekly Merge Engine — aggregates PM update files."
    )
    parser.add_argument(
        "--folder",
        required=True,
        help="Path to the folder containing PM-returned bi-weekly update files.",
    )
    parser.add_argument(
        "--all-years-date",
        type=str,
        default=None,
        help=(
            "Specific date for the All Years file (format: M-D-YYYY, e.g. 3-12-2026). "
            "If not specified, the latest TMO CR Report (All Years)_*.xlsm is used."
        ),
    )
    args = parser.parse_args()

    try:
        run(args.folder, all_years_date=args.all_years_date)
    except Exception:
        _err("Unhandled exception:")
        print(traceback.format_exc(), flush=True)
        sys.exit(1)
