"""
CR Status Report Generator - Complete Version with All Calculations
Reads from synced SharePoint folders on local machine
Includes PM Update Tracking with Smart Tag Logic
"""

import pandas as pd
import numpy as np
from datetime import datetime, date, timedelta
import warnings
import re
import os
import sys
import argparse
import requests
import msal
import sys
import os

# Add current script directory to Python path so it can find config_manager
if getattr(sys, 'frozen', False):
    # Running from exe
    script_dir = os.path.dirname(sys.executable)
else:
    # Running as script
    script_dir = os.path.dirname(os.path.abspath(__file__))

if script_dir not in sys.path:
    sys.path.insert(0, script_dir)
warnings.filterwarnings('ignore')

# ============================================================================
# PARSE COMMAND-LINE ARGUMENTS FIRST
# ============================================================================
parser = argparse.ArgumentParser(
    description='CR Status Report Generator',
    formatter_class=argparse.RawDescriptionHelpFormatter,
    epilog='''
EXECUTION ORDER (Recommended Workflow):
  1. Generate Master Report (--generate-master)
  2. Merge PM Bulk Updates (--merge-pm-bulk) 
  3. ** MANUAL STEP: Refresh Power BI Dataflow (wait until 12pm CST auto-refresh or manual refresh) **
  4. Refresh All PM Reports (--refresh-pm-reports)
  
  Bi-Weekly workflow runs separately as needed.
    '''
)

# Command 1: Generate Standard Master CR Status Report
parser.add_argument('--generate-master', action='store_true',
                   help='[1] Generate Standard Master CR Status Report - Filtered by Cx Start date and construction status')

# Command 2: Generate Full Unfiltered Master CR Status Report  
parser.add_argument('--generate-unfiltered', action='store_true',
                   help='[2] Generate Full Unfiltered Master CR Status Report - Includes ALL outstanding items (no filters)')

# Command 3: Generate Bi-Weekly Report
parser.add_argument('--generate-biweekly', action='store_true',
                   help='[3] Generate Bi-Weekly Report - Creates bi-weekly meeting status report')

# Command 4: Create Missing PM Reports
parser.add_argument('--create-missing-pm-reports', action='store_true',
                   help='[4] Create Missing PM Reports - Creates reports only for PMs with CRs but no existing report file')

# Command 5: Refresh All PM Reports
parser.add_argument('--refresh-pm-reports', action='store_true',
                   help='[5] Refresh All PM Reports - WARNING: Run [6] Merge PM Bulk first, then refresh dataflow before using this')

# Command 6: Merge PM Bulk Updates into Master
parser.add_argument('--merge-pm-bulk', action='store_true',
                   help='[6] Merge PM Bulk Updates into Master - Consolidates PM updates back into master report')

# Command 7: Merge Bi-Weekly Updates into Master
parser.add_argument('--merge-biweekly', action='store_true',
                   help='[7] Merge Bi-Weekly Updates into Master - Updates master with bi-weekly notes and updates Previous Date column')

parser.add_argument(
    '--disconnect-queries',
    action='store_true',
    help='[--generate-biweekly] After refreshing, remove all Power Query connections so the report is a static snapshot'
)

parser.add_argument(
    '--yes', '-y',
    action='store_true',
    help='Skip confirmation prompts'
)

parser.add_argument(
    '--all-years-date',
    type=str,
    default=None,
    help='Specific date for All Years file (format: M-D-YYYY, e.g., 3-12-2026). If not specified, uses latest file.'
)

args = parser.parse_args()


# Start timer
script_start_time = datetime.now()

# ============================================================================
# LOAD CONFIGURATION FROM CONFIG FILE
# ============================================================================
try:
    from config_manager import load_config, validate_config, get_file_paths_from_config
    
    print("\n" + "=" * 80)
    print("LOADING CONFIGURATION")
    print("=" * 80)
    
    CONFIG = load_config()
    
    # Validate configuration
    is_valid, errors = validate_config(CONFIG)
    if not is_valid:
        print("\n CONFIGURATION ERROR: Missing or invalid paths")
        for error in errors:
            print(f"  - {error}")
        print("\n-> Please run the GUI to configure all required paths")
        print("-> Or manually edit cr_report_config.json")
        sys.exit(1)
    
    print("[OK] Configuration loaded and validated successfully")
    
    # Extract paths from config
    PATHS = CONFIG.get("paths", {})
    
except ImportError:
    print("\n[ERROR] ERROR: config_manager.py not found")
    print("-> Please ensure config_manager.py is in the same directory as this script")
    sys.exit(1)
except Exception as e:
    print(f"\n[ERROR] ERROR loading configuration: {e}")
    sys.exit(1)

# ============================================================================
# CONFIGURATION - PATHS FROM CONFIG FILE
# ============================================================================

# Load directory paths from configuration
CUSTOM_DATA_DIR = PATHS.get("custom_data_dir")
PM_CONTACTS_DIR = PATHS.get("pm_contacts_dir")
ALL_YEARS_DIR = PATHS.get("all_years_dir")
PM_REPORTS_BASE_DIR = PATHS.get("pm_reports_base_dir")
UNFILTERED_OUTPUT_DIR = PATHS.get("unfiltered_output_dir")

# Load template file paths from configuration
PM_REPORT_TEMPLATE = PATHS.get("pm_workbook_template")
BI_WEEKLY_TEMPLATE = PATHS.get("biweekly_template")

# File paths - built from configured directories
FILES = get_file_paths_from_config(CONFIG)

# Override All Years file path if specific date is requested
if args.all_years_date:
    if not ALL_YEARS_DIR or not os.path.isdir(ALL_YEARS_DIR):
        print(f"\n[ERROR] ERROR: All Years directory not configured or not found: {ALL_YEARS_DIR}")
        sys.exit(1)
    
    # Build filename from date
    specific_filename = f"TMO CR Report (All Years)_{args.all_years_date}.xlsm"
    specific_filepath = os.path.join(ALL_YEARS_DIR, specific_filename)
    
    if not os.path.isfile(specific_filepath):
        print(f"\n[ERROR] ERROR: Dated All Years file not found: {specific_filename}")
        print(f"-> Searched in: {ALL_YEARS_DIR}")
        print(f"-> Please verify the date format (M-D-YYYY) and that the file exists")
        sys.exit(1)
    
    # Override the 'main' file path in FILES dictionary
    FILES['main']['path'] = specific_filepath
    print(f"\n[INFO] Using dated All Years file: {args.all_years_date}")

# Market Contacts - Hybrid Source
MARKET_CONTACTS_FILE = FILES['market_contacts']['path']
PM_SUPPLEMENTARY_FILE = os.path.join(PM_CONTACTS_DIR, "pm_supplementary_corrections.csv")

# Integration keywords reference file — pick the latest by date in filename
_INTEGRATION_KEYWORDS_DIR = os.path.join(PM_REPORTS_BASE_DIR, "Data", "Reference Docs")
_integration_keyword_candidates = sorted(
    [f for f in os.listdir(_INTEGRATION_KEYWORDS_DIR) if f.startswith("integration_keywords") and f.endswith(".xlsx")]
) if os.path.isdir(_INTEGRATION_KEYWORDS_DIR) else []
INTEGRATION_KEYWORDS_FILE = os.path.join(_INTEGRATION_KEYWORDS_DIR, _integration_keyword_candidates[-1]) if _integration_keyword_candidates else None

# Set output filename and path based on mode
if args.generate_unfiltered:
    if not UNFILTERED_OUTPUT_DIR:
        print("\n[WARNING] WARNING: Unfiltered output directory not configured")
        print("-> Using current directory instead")
        UNFILTERED_OUTPUT_DIR = "."
    OUTPUT_FILE = os.path.join(UNFILTERED_OUTPUT_DIR, f"CR_Status_Report_UNFILTERED_{datetime.now().strftime('%Y%m%d')}.xlsx")
else:
    # Use configured default output directory or current directory
    output_dir = PATHS.get("default_output_dir") or "."
    OUTPUT_FILE = os.path.join(output_dir, f"CR_Status_Report_{datetime.now().strftime('%Y%m%d')}.xlsx")

# Print configuration summary if verbose
if CONFIG.get("settings", {}).get("show_console_output", True):
    print("\nUsing Configuration:")
    print(f"  Custom Data:     {CUSTOM_DATA_DIR}")
    print(f"  PM Contacts:     {PM_CONTACTS_DIR}")
    print(f"  All Years:       {ALL_YEARS_DIR}")
    if args.all_years_date:
        print(f"  All Years File:  TMO CR Report (All Years)_{args.all_years_date}.xlsx")
    else:
        print(f"  All Years File:  Latest")
    print(f"  PM Reports:      {PM_REPORTS_BASE_DIR}")
    print(f"  PM Template:     {PM_REPORT_TEMPLATE}")
    print(f"  BiWeekly Template: {BI_WEEKLY_TEMPLATE}")
    print(f"  Output File:     {OUTPUT_FILE}")


def sanitize_pm_name_for_path(pm_name):
    """
    Sanitize PM name to be safe for Windows file paths.
    Replaces invalid characters with underscores.
    
    Invalid Windows path characters: / \\ : * ? " < > |
    """
    if not pm_name:
        return pm_name
    
    # Replace forward slash and backslash with underscore
    sanitized = pm_name.replace('/', '_').replace('\\', '_')
    
    # Replace other invalid characters
    invalid_chars = [':', '*', '?', '"', '<', '>', '|']
    for char in invalid_chars:
        sanitized = sanitized.replace(char, '_')
    
    return sanitized

def standardize_pm_name(pm_name):
    """
    Standardize PM name to handle variations and duplicates.
    
    Examples:
    - "Shawn Stafford (CRs) - BackUp/Ewa Young" -> "Shawn Stafford_Ewa Young"
    - "Allayeh Dettwiller (Cx)" -> "Allayeh Dettwiller"
    
    Note: Replaces "/" with "_" to match clean_pm_name behavior and ensure
    consistency between PM Assignment and PM Mapping lookups.
    """
    if not pm_name or pd.isna(pm_name):
        return pm_name
    
    pm_name = str(pm_name).strip()
    
    # Remove role descriptions in parentheses like "(CRs)", "(Cx)", "(dCRs)"
    import re
    
    # Pattern: remove text in parentheses
    pm_name = re.sub(r'\s*\([^)]*\)', '', pm_name)
    
    # Remove extra descriptors like "- BackUp", "- Lead", etc.
    pm_name = re.sub(r'\s*-\s*BackUp', '', pm_name, flags=re.IGNORECASE)
    pm_name = re.sub(r'\s*-\s*Lead', '', pm_name, flags=re.IGNORECASE)
    
    # Clean up extra whitespace
    pm_name = re.sub(r'\s+', ' ', pm_name).strip()
    
    return pm_name

def find_most_recent_cr_report():
    """
    Find the most recent CR Status Report file in the output directory.
    Returns the full path to the most recent file, or None if not found.
    """
    import glob
    import os
    
    # Get the output directory from OUTPUT_FILE path
    output_dir = os.path.dirname(OUTPUT_FILE) if OUTPUT_FILE else "."
    
    # Search for CR Status Report files
    pattern = os.path.join(output_dir, "CR_Status_Report_*.xlsx")
    files = glob.glob(pattern)
    
    if not files:
        return None
    
    # Sort by modification time, most recent first
    files.sort(key=os.path.getmtime, reverse=True)
    
    return files[0]

def is_duplicate_pm_variation(pm_name, existing_pms):
    """
    Check if this PM name is a duplicate variation of an existing PM.
    Returns True if this is a verbose version of a cleaner existing name.
    
    Logic: If standardizing this name matches an existing name exactly,
    and the existing name is shorter/cleaner, skip this verbose version.
    """
    if not pm_name:
        return False
    
    standardized = standardize_pm_name(pm_name)
    
    # If standardized version already exists in our mapping, this is a duplicate
    if standardized in existing_pms and standardized != pm_name:
        # This is a verbose version, skip it
        return True
    
    return False

def clean_pm_update_current_tags(df):
    """
    Clean PM Update Current tags in a dataframe by removing time-only strings 
    and moving non-date text to Notes field.
    
    Args:
        df: DataFrame with 'PM Update Current' column
        
    Returns:
        DataFrame with cleaned PM Update Current column
    """
    import re
    
    def clean_pm_update_current(pm_update_text):
        """
        Parse PM Update Current smart tag, validate date fields, and move non-date text to Notes.
        Returns cleaned smart tag string.
        """
        if pd.isna(pm_update_text) or str(pm_update_text).strip() == "":
            return pm_update_text
        
        def is_valid_date(text):
            """Check if text is a pure date (MM/DD/YYYY format, ≤15 chars)"""
            if not text or len(text) > 15:
                return False
            
            # Reject time-only strings like "00:00:00" or "12:30:45"
            if re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', str(text).strip()):
                return False
            
            try:
                pd.to_datetime(text)
                return True
            except:
                return False
        
        def extract_date_from_text(text):
            """Extract date from text that contains both date and story. Returns (date, remaining_text)"""
            date_patterns = [
                r'\b(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})\b',  # MM/DD/YYYY or MM-DD-YYYY
                r'\b(\d{4}[/-]\d{1,2}[/-]\d{1,2})\b',    # YYYY-MM-DD
            ]
            
            for pattern in date_patterns:
                match = re.search(pattern, text)
                if match:
                    date_str = match.group(1)
                    try:
                        parsed = pd.to_datetime(date_str)
                        formatted_date = parsed.strftime("%m/%d/%Y")
                        # Remove the date from text
                        remaining = text.replace(date_str, '').strip()
                        remaining = re.sub(r'^[,;:\s-]+|[,;:\s-]+$', '', remaining)
                        return formatted_date, remaining
                    except:
                        continue
            
            return "", text
        
        # Parse the smart tag into components
        tag_text = str(pm_update_text)
        segments = [s.strip() for s in tag_text.split(';') if s.strip()]
        
        cleaned_segments = []
        extra_notes = []
        
        # Date field names that should only contain dates (EXCLUDING Updated On - it's auto-generated)
        date_fields = [
            'Submitted Date', 'CPO Target', 'MS Actual Target',
            'CQT Approval Date Target', 'Invoice/Receipt Target', 'CxS A', 'CxS F', 'CxC A', 'CxC F'
        ]
        
        for segment in segments:
            if ':' not in segment:
                cleaned_segments.append(segment)
                continue
            
            field_name, value = segment.split(':', 1)
            field_name = field_name.strip()
            value = value.strip()
            
            # Check if this is a date field
            if field_name in date_fields:
                if value:  # Only validate non-empty values
                    # Check for time-only garbage data - just skip it entirely
                    if re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', value):
                        # Time-only string like "00:00:00" - leave field empty, don't add to notes
                        cleaned_segments.append(f"{field_name}:")
                    elif is_valid_date(value):
                        # Clean date, keep it
                        cleaned_segments.append(f"{field_name}: {value}")
                    else:
                        # Has text mixed with date
                        extracted_date, remaining_text = extract_date_from_text(value)
                        
                        if extracted_date:
                            # Found a date, use it
                            cleaned_segments.append(f"{field_name}: {extracted_date}")
                        else:
                            # No valid date found, leave field empty
                            cleaned_segments.append(f"{field_name}:")
                        
                        # Move remaining text to notes (but only if it's not a time-only string)
                        if remaining_text and remaining_text.lower() != 'nan' and not re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', remaining_text):
                            extra_notes.append(f"[{field_name}] {remaining_text}")
                else:
                    # Empty value, keep as is
                    cleaned_segments.append(f"{field_name}:")
            
            elif field_name == 'Updated On':
                # Updated On is auto-generated - if there's ANY text beyond a date, move it to Notes
                if value:
                    # Check for time-only garbage - just discard it
                    if re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', value):
                        cleaned_segments.append(f"{field_name}:")
                    elif is_valid_date(value):
                        # Pure date, keep it
                        cleaned_segments.append(f"{field_name}: {value}")
                    else:
                        # Has text - only move to notes if it's not a time-only string
                        cleaned_segments.append(f"{field_name}:")
                        if not re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', value):
                            extra_notes.append(f"[Updated On - Invalid Entry] {value}")
                else:
                    # Empty, keep as is
                    cleaned_segments.append(f"{field_name}:")
            
            elif field_name == 'Note':
                # Collect existing note, but strip out any [field] time-only patterns
                if value:
                    # Split note by semicolons to process each sub-note
                    note_parts = [p.strip() for p in value.split(';') if p.strip()]
                    cleaned_note_parts = []
                    
                    for part in note_parts:
                        part_stripped = part.strip()
                        
                        # Skip notes that are [Field Name] followed by time-only string
                        # Examples: [Invoice/Receipt] 00:00:00, [CPO Target] 12:30:45
                        if re.match(r'^\[.*?\]\s*\d{1,2}:\d{2}(:\d{2})?$', part_stripped):
                            continue
                        
                        # Skip standalone time-only strings (00:00:00, 12:30:45, etc)
                        if re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', part_stripped):
                            continue
                        
                        # Skip any notes that start with [Updated On]
                        if not part_stripped.startswith('[Updated On]'):
                            cleaned_note_parts.append(part_stripped)
                    
                    if cleaned_note_parts:
                        extra_notes.insert(0, '; '.join(cleaned_note_parts))  # Put original note first
            else:
                # Non-date field, keep as is
                cleaned_segments.append(segment)
        
        # Rebuild the tag with cleaned data
        # Add Note at the end with all accumulated notes
        if extra_notes:
            note_text = "; ".join(extra_notes)
            cleaned_segments.append(f"Note: {note_text}")
        
        return "; ".join(cleaned_segments)
    
    # Apply cleaning to all PM Update Current values
    if 'PM Update Current' in df.columns:
        cleaned_count = 0
        for idx in df.index:
            original = df.at[idx, 'PM Update Current']
            if pd.notna(original) and str(original).strip():
                cleaned = clean_pm_update_current(original)
                if cleaned != original:
                    df.at[idx, 'PM Update Current'] = cleaned
                    cleaned_count += 1
        
        if cleaned_count > 0:
            print(f"  [OK] Cleaned {cleaned_count:,} PM Update Current tags (removed time-only strings)")
    
    return df

def parse_market_contacts_to_pm_mapping():
    """
    Parse permanent Market Contacts file to create complete PM mapping.
    Returns DataFrame with columns: Sub-Project, PDs, PM, PDs Email, PMs Email

    Logic:
    - If Project Name has explicit project (no <>): PM works on that project
    - If Project Name has exclusion list (<>): PM works on NTM_General (everything else)
    - Handles Additional PM1, Additional PM2, Additional PM3, Lead PM, Integration PM columns
    - Integration PM is kept separate and never combined with regular PM output
    - PM name is built by joining all populated PM fields with '/' (no surrounding spaces)
    - IMPORTANT: If a PM appears in multiple projects, creates SEPARATE rows for each
    - DEDUPLICATION: When combined PMs exist (e.g., "PM1/PM2"), skips individual PM assignments
      in same project to avoid duplicate workbooks
    """
    import pandas as pd

    if not os.path.exists(MARKET_CONTACTS_FILE):
        raise FileNotFoundError(f"Market Contacts file not found: {MARKET_CONTACTS_FILE}")

    print(f"  -> Reading: {os.path.basename(MARKET_CONTACTS_FILE)}")

    # Read the file
    df = pd.read_excel(MARKET_CONTACTS_FILE)

    # STANDARDIZE: Treat "Small Cell Hub" and "Small Cell Node" as "Small Cell"
    df['Project Name'] = df['Project Name'].replace({
        'Small Cell Hub': 'Small Cell',
        'Small Cell Node': 'Small Cell'
    })

    # Build list of all PM assignments (allowing duplicates for multi-project PMs)
    pm_assignments = []
    seen_combinations = set()  # Track unique (PM, Sub-Project, Director) combos

    for _, row in df.iterrows():
        director = row.get('PDs')
        pm1 = row.get('Additional PM1')
        pm2 = row.get('Additional PM2')
        pm3 = row.get('Additional PM3')
        integration_pm = row.get('Integration PM')
        lead_pm = row.get('Lead PM')
        project_name = row.get('Project Name')
        director_email = row.get('PDs Email', '')
        pm_email = row.get('PMs Email', '')

        # Skip rows without director
        if pd.isna(director):
            continue

        director = str(director).strip()
        if pd.isna(director_email):
            director_email = ''

        # Determine sub-project from Project Name
        sub_project = 'NTM_General'  # Default

        if pd.notna(project_name):
            project_str = str(project_name).strip()

            if project_str.startswith('<>'):
                # Exclusion list - PM works on everything EXCEPT these = NTM_General
                sub_project = 'NTM_General'
            else:
                # Explicit project assignment
                # Could be comma-separated, take first one as primary
                projects = [p.strip() for p in project_str.split(',') if p.strip()]
                if projects:
                    sub_project = projects[0]

        # Build combined PM name from regular PM columns only (Integration PM handled separately)
        pm_parts = [str(p).strip() for p in [pm1, pm2, pm3, lead_pm]
                    if pd.notna(p) and str(p).strip()]
        if not pm_parts:
            continue

        pm_raw = '/'.join(pm_parts)

        # Skip if this is a verbose duplicate of an existing cleaner name
        existing_clean_names = {standardize_pm_name(a['PM_Raw']) for a in pm_assignments}
        if is_duplicate_pm_variation(pm_raw, existing_clean_names):
            continue

        pm = standardize_pm_name(pm_raw)

        if pm:
            combo_key = (pm, sub_project, director)
            if combo_key not in seen_combinations:
                pm_assignments.append({
                    'PM': pm,
                    'PM_Raw': pm_raw,
                    'Sub-Project': sub_project,
                    'PDs': director,
                    'PDs Email': director_email,
                    'PMs Email': str(pm_email).strip() if pd.notna(pm_email) else '',
                    'Integration PM': str(integration_pm).strip() if pd.notna(integration_pm) and str(integration_pm).strip() else ''
                })
                seen_combinations.add(combo_key)
    
    print(f"  [OK] Parsed {len(pm_assignments)} PM assignments from perm file")
    
    # ========================================================================
    # DEDUPLICATION: Remove individual PMs when combined version exists
    # ========================================================================
    print(f"  -> Checking for combined PM assignments (e.g., 'PM1/PM2')...")
    
    # Identify combined PMs (those with "/" in name)
    combined_pms = {}  # Key: (sub_project, director), Value: list of combined PM records
    for assignment in pm_assignments:
        if '/' in assignment['PM']:
            key = (assignment['Sub-Project'], assignment['PDs'])
            if key not in combined_pms:
                combined_pms[key] = []
            combined_pms[key].append(assignment)
    
    # For each combined PM, identify individual PMs that should be excluded
    pms_to_exclude = set()  # Set of (PM, Sub-Project, Director) tuples to remove
    
    for (sub_project, director), combined_records in combined_pms.items():
        for combined_record in combined_records:
            combined_pm_name = combined_record['PM']
            # Split combined name into individual PM names
            individual_pms = [pm.strip() for pm in combined_pm_name.split('/')]
            
            # Mark each individual PM for exclusion in this project
            for individual_pm in individual_pms:
                pms_to_exclude.add((individual_pm, sub_project, director))
    
    # Filter out the individual PMs that are part of combined assignments
    filtered_assignments = []
    excluded_count = 0
    
    for assignment in pm_assignments:
        key = (assignment['PM'], assignment['Sub-Project'], assignment['PDs'])
        
        # Skip if this is an individual PM that's part of a combined assignment
        if key in pms_to_exclude:
            excluded_count += 1
            print(f"    ⊘ Excluding: {assignment['PM']} (part of combined assignment in {assignment['Sub-Project']})")
            continue
        
        filtered_assignments.append(assignment)
    
    pm_assignments = filtered_assignments
    
    if excluded_count > 0:
        print(f"  [OK] Excluded {excluded_count} individual PM assignment(s) that are part of combined PMs")
    else:
        print(f"  [OK] No duplicate individual assignments found")
    
    # Check for supplementary corrections file
    if os.path.exists(PM_SUPPLEMENTARY_FILE):
        print(f"  -> Loading supplementary corrections: {os.path.basename(PM_SUPPLEMENTARY_FILE)}")
        df_supplementary = pd.read_csv(PM_SUPPLEMENTARY_FILE, encoding='utf-8-sig')
        
        # Apply supplementary data (adds or overrides specific combinations)
        corrections_applied = 0
        additions_made = 0
        
        for _, row in df_supplementary.iterrows():
            pm = str(row['PM']).strip()
            sub_project = str(row['Sub-Project']).strip()
            director = str(row['PDs']).strip()
            
            combo_key = (pm, sub_project, director)
            
            # Check if this combination exists
            existing_idx = None
            for idx, assignment in enumerate(pm_assignments):
                if (assignment['PM'], assignment['Sub-Project'], assignment['PDs']) == combo_key:
                    existing_idx = idx
                    break
            
            if existing_idx is not None:
                # Update existing
                pm_assignments[existing_idx] = {
                    'PM': pm,
                    'PM_Raw': pm,
                    'Sub-Project': sub_project,
                    'PDs': director,
                    'PDs Email': str(row.get('PDs Email', '')).strip() if pd.notna(row.get('PDs Email')) else '',
                    'PMs Email': str(row.get('PMs Email', '')).strip() if pd.notna(row.get('PMs Email')) else ''
                }
                corrections_applied += 1
            else:
                # Add new
                pm_assignments.append({
                    'PM': pm,
                    'PM_Raw': pm,
                    'Sub-Project': sub_project,
                    'PDs': director,
                    'PDs Email': str(row.get('PDs Email', '')).strip() if pd.notna(row.get('PDs Email')) else '',
                    'PMs Email': str(row.get('PMs Email', '')).strip() if pd.notna(row.get('PMs Email')) else ''
                })
                seen_combinations.add(combo_key)
                additions_made += 1
        
        print(f"  [OK] Applied {corrections_applied} correction(s), {additions_made} addition(s)")
    else:
        print(f"  [INFO] No supplementary file found (optional): {PM_SUPPLEMENTARY_FILE}")
    
    # Convert to DataFrame (remove PM_Raw as it was only for internal use)
    df_mapping = pd.DataFrame([
        {
            'Sub-Project': a['Sub-Project'],
            'PDs': a['PDs'],
            'PM': a['PM'],
            'PDs Email': a['PDs Email'],
            'PMs Email': a['PMs Email'],
            'Integration PM': a.get('Integration PM', '')
        }
        for a in pm_assignments
    ])
    
    # Sort by Sub-Project, Director, PM
    df_mapping = df_mapping.sort_values(['Sub-Project', 'PDs', 'PM'])
    
    print(f"  [OK] Total: {len(df_mapping)} PM assignments after deduplication")
    
    # Show distribution
    project_counts = df_mapping.groupby('Sub-Project').size()
    print(f"  -> Sub-Project distribution:")
    for project, count in project_counts.items():
        print(f"      {project}: {count} PM assignment(s)")
    
    # Show PMs with multiple project assignments
    pm_counts = df_mapping.groupby('PM').size()
    multi_project_pms = pm_counts[pm_counts > 1]
    if len(multi_project_pms) > 0:
        print(f"  -> {len(multi_project_pms)} PM(s) assigned to multiple projects:")
        for pm, count in multi_project_pms.items():
            projects = df_mapping[df_mapping['PM'] == pm]['Sub-Project'].unique()
            print(f"      {pm}: {list(projects)}")
    
    return df_mapping

# Bi-Weekly Report Configuration
# BI_WEEKLY_TEMPLATE is loaded from config at line 131
# Only set BI_WEEKLY_REPORTS_DIR if PM_REPORTS_BASE_DIR is configured
if PM_REPORTS_BASE_DIR:
    BI_WEEKLY_REPORTS_DIR = os.path.join(PM_REPORTS_BASE_DIR, "Bi-Weekly Reports")
else:
    BI_WEEKLY_REPORTS_DIR = None

# Generate bi-weekly filename with format: "Open CRs for PM call_Data from MM-DD-YYYY"
if BI_WEEKLY_REPORTS_DIR:
    today_date = datetime.now().strftime('%m-%d-%Y')
    BI_WEEKLY_OUTPUT = os.path.join(BI_WEEKLY_REPORTS_DIR, f"Open CRs for PM call_Data from {today_date}.xlsm")
else:
    BI_WEEKLY_OUTPUT = None

# Power BI Configuration
POWERBI_WORKSPACE_ID = "c2c667bc-c287-49cc-8b37-65e1f74c6ee4"
POWERBI_DATAFLOW_ID = "5dd23e73-b260-4f3a-bb1e-61eba0f893b0"

# S2Q Master Dataflow Configuration
S2Q_WORKSPACE_ID = "161ba56a-fbc2-4e7e-9dfd-922dedf9aa5d"
S2Q_DATAFLOW_ID = "2180000d-5d88-4a07-8adf-ace49eb26d7d"
S2Q_ENTITY_NAME = "S2Q Master"

CR_STATUS_RELATION_MAP = {
    'CPO Pending': 'Equote No',
    'CR in Nat\'l PD Review': 'Quote ID Concatenated',
    'CR in PM Review': 'Quote ID Concatenated',
    'CR in Rejected Status': 'Quote ID Concatenated',
    'TMO cancelled CPO line(s)': 'Quote ID Concatenated',
    'TMO to modify CPO line with the True down value': 'Quote ID Concatenated',
}

# ============================================================================
# SMART TAG CONFIGURATION - Which tags to show per CR Status
# ============================================================================
SMART_TAG_MAP = {
    'CPO Pending': ['updated_on', 'submitted_date', 'cpo_target', 'cxs', 'cxc', 'note'],
    'CR in Nat\'l PD Review': ['updated_on', 'cqt_approval', 'note'],
    'CR in PM Review': ['updated_on', 'cqt_approval', 'note'],
    'CR in Rejected Status': ['updated_on', 'cqt_approval', 'note'],
    'MS #': ['updated_on', 'ms_actual', 'cxs', 'cxc', 'note'],  # Any status containing "MS #"
    'Final Invoice/Receipt': ['updated_on', 'invoice_receipt', 'cxs', 'cxc', 'note'],  # Status with "Final" and ("Invoice" or "receipt")
    'TMO cancelled CPO line(s)': ['updated_on', 'submitted_date', 'cpo_target', 'cxs', 'cxc', 'note'],
    'TMO to modify CPO line with the True down value': ['updated_on', 'submitted_date', 'cpo_target', 'cxs', 'cxc', 'note'],
    'DEFAULT': ['updated_on', 'note']  # Fallback for any other status
}

def get_allowed_tags_for_status(cr_status):
    """
    Determine which smart tags are allowed for a given CR Status.
    Returns a list of allowed tag keys.
    """
    if pd.isna(cr_status):
        return SMART_TAG_MAP['DEFAULT']
    
    status_str = str(cr_status).strip()
    
    # Check for exact matches first
    if status_str in SMART_TAG_MAP:
        return SMART_TAG_MAP[status_str]
    
    # Check for pattern matches
    if 'MS #' in status_str:
        return SMART_TAG_MAP['MS #']
    
    if 'Final' in status_str and ('Invoice' in status_str or 'receipt' in status_str):
        return SMART_TAG_MAP['Final Invoice/Receipt']
    
    # Default fallback
    return SMART_TAG_MAP['DEFAULT']

def get_relation_column(cr_status):
    """Get the relation column name for a given CR Status"""
    if pd.isna(cr_status):
        return None
    
    status_str = str(cr_status)
    
    if status_str in CR_STATUS_RELATION_MAP:
        return CR_STATUS_RELATION_MAP[status_str]
    
    if 'MS #' in status_str:
        return 'SMP ID'
    if 'Final' in status_str and ('Invoice' in status_str or 'receipt' in status_str):
        return 'Quote ID Concatenated'
    
    return 'Quote ID Concatenated'

# ============================================================================
# CHECK IF WE SHOULD SKIP MASTER REPORT GENERATION
# ============================================================================
SKIP_MASTER_GENERATION = False

if args.merge_pm_bulk or args.merge_biweekly or args.refresh_pm_reports or args.generate_biweekly or args.create_missing_pm_reports:
    # First check if today's file exists
    if os.path.exists(OUTPUT_FILE):
        print("=" * 80)
        print("CR STATUS REPORT GENERATOR - UPDATE MODE")
        print("=" * 80)
        print(f"\n[OK] Found existing report: {OUTPUT_FILE}")
        print("  -> Skipping master report generation")
        SKIP_MASTER_GENERATION = True
    else:
        # If today's file doesn't exist, look for most recent file
        most_recent = find_most_recent_cr_report()
        if most_recent:
            print("=" * 80)
            print("CR STATUS REPORT GENERATOR - UPDATE MODE")
            print("=" * 80)
            print(f"\n[OK] Today's report not found, using most recent: {most_recent}")
            print("  -> Skipping master report generation")
            OUTPUT_FILE = most_recent  # Use the most recent file
            SKIP_MASTER_GENERATION = True
        else:
            print("=" * 80)
            print("CR STATUS REPORT GENERATOR - COMPLETE VERSION")
            print("=" * 80)
            print(f"\n[WARNING] No existing CR Status Report found")
            print("  -> Will generate master report first")
else:
    print("=" * 80)
    print("CR STATUS REPORT GENERATOR - COMPLETE VERSION")
    print("=" * 80)

# ============================================================================
# HELPER FUNCTIONS
# ============================================================================

def to_upper_trim(text):
    """Convert text to uppercase and trim whitespace"""
    if pd.isna(text) or text == "":
        return None
    return str(text).upper().strip()

def strip_angles(text):
    """Remove angle brackets from text"""
    if pd.isna(text):
        return None
    return str(text).replace('<', '').replace('>', '')

def text_contains(text, substring):
    """Safe text contains check"""
    if pd.isna(text) or pd.isna(substring):
        return False
    return substring.upper() in str(text).upper()

def text_middle(text, start, length):
    """Extract substring (Power Query Text.Middle equivalent)"""
    if pd.isna(text):
        return ""
    text_str = str(text)
    return text_str[start:start+length]


# ============================================================================
# ROBUST EXCEL REFRESH FUNCTIONS
# ============================================================================

def wait_for_file_unlock(filepath, timeout=10):
    """
    Wait for file to become accessible (not locked by another process).
    Returns True if file is accessible, False if timeout.
    """
    import time
    start = time.time()
    while time.time() - start < timeout:
        try:
            # Try to open the file in append mode (doesn't modify, just checks access)
            with open(filepath, 'r+b'):
                return True
        except (PermissionError, IOError):
            time.sleep(0.5)
    return False


def wait_for_excel_process_exit(timeout=10):
    """
    Wait for all Excel processes to exit.
    Returns True if Excel closed, False if timeout.
    """
    import time
    try:
        import psutil
        start = time.time()
        while time.time() - start < timeout:
            excel_running = any(
                'EXCEL.EXE' in p.name().upper() 
                for p in psutil.process_iter(['name'])
            )
            if not excel_running:
                return True
            time.sleep(0.5)
        return False
    except ImportError:
        # psutil not available - just use time delay
        time.sleep(3)
        return True


def refresh_all_excel_files():
    """
    Refresh all Excel files with Power Query connections in a single Excel session.
    
    MOST ROBUST APPROACH:
    - Single Excel.Application instance (eliminates race conditions)
    - Retry logic with exponential backoff
    - Process and file lock verification
    - Graceful degradation (continues on partial failure)
    
    Returns:
        dict: {filename: {'success': bool, 'error': str or None, 'data': DataFrame or None, 'refreshed': bool}}
    """
    import pythoncom
    import win32com.client as win32
    import time
    import gc
    
    # Files to refresh
    files_config = [
        {
            'filename': 'S2Q Master.xlsx',
            'description': 'S2Q Master',
            'sheet_name': 0,
            'columns_needed': ['eQuotes Used', 'Submitted Date', 'Final Status', 'Root Cause'],
            'rename_map': {'eQuotes Used': '_s2q_join_key'}
        },
        {
            'filename': 'IA_CA Milestones.xlsx',
            'description': 'IA/CA Milestones',
            'sheet_name': None,
            'columns_needed': None,
            'rename_map': None
        }
    ]
    
    results = {}
    excel = None
    
    try:
        # Initialize COM for this thread
        pythoncom.CoInitialize()
        
        # Create single Excel instance with retry
        max_excel_init_retries = 3
        for attempt in range(max_excel_init_retries):
            try:
                if attempt == 0:
                    print(f"\n  -> Creating Excel.Application...")
                else:
                    print(f"  -> Creating Excel.Application... (attempt {attempt + 1}/{max_excel_init_retries})")
                excel = win32.dynamic.Dispatch('Excel.Application')
                excel.Visible = False
                excel.DisplayAlerts = False
                print(f"    [OK] Excel instance created")
                break
            except Exception as e:
                if attempt < max_excel_init_retries - 1:
                    print(f"    [WARNING] Failed to create Excel: {e}")
                    print(f"    -> Retrying in 3 seconds...")
                    time.sleep(3)
                else:
                    print(f"    [ERROR] Could not create Excel after {max_excel_init_retries} attempts")
                    raise
        
        # Process each file
        for file_config in files_config:
            filename = file_config['filename']
            description = file_config['description']
            filepath = os.path.join(CUSTOM_DATA_DIR, filename)
            
            # Convert to absolute Windows path for Excel COM
            filepath = os.path.abspath(filepath)
            filepath = filepath.replace('/', '\\')  # Ensure Windows backslashes
            
            # Initialize result structure
            results[filename] = {
                'success': False,
                'error': None,
                'data': None,
                'refreshed': False
            }
            
            # Check if file exists
            if not os.path.exists(filepath):
                error_msg = f"File not found: {filepath}"
                print(f"\n  [{description}]")
                print(f"    [WARNING] {error_msg}")
                results[filename]['error'] = error_msg
                continue
            
            print(f"\n  [{description}]")
            
            # Wait for file to be unlocked
            wait_for_file_unlock(filepath, timeout=5)
            
            # REFRESH PHASE with retry logic
            wb = None
            refresh_success = False
            max_refresh_retries = 3
            
            for attempt in range(max_refresh_retries):
                try:
                    print(f"    -> Opening and refreshing... (attempt {attempt + 1}/{max_refresh_retries})")
                    print(f"       File: {filepath}")
                    
                    # Open workbook
                    wb = excel.Workbooks.Open(filepath)
                    
                    # Check if workbook actually opened
                    if wb is None:
                        raise Exception(f"Workbooks.Open() returned None - file may be locked or path invalid")
                    
                    # Refresh all connections
                    wb.RefreshAll()
                    excel.CalculateUntilAsyncQueriesDone()
                    
                    # Save
                    wb.Save()
                    
                    print(f"    [OK] Refresh successful")
                    refresh_success = True
                    results[filename]['refreshed'] = True
                    break
                    
                except Exception as refresh_error:
                    if attempt < max_refresh_retries - 1:
                        # Exponential backoff: 2, 4, 8 seconds
                        wait_time = 2 ** (attempt + 1)
                        print(f"    [WARNING] Refresh failed: {refresh_error}")
                        print(f"    -> Retrying in {wait_time} seconds...")
                        
                        # Close workbook if it's open
                        if wb:
                            try:
                                wb.Close(SaveChanges=False)
                            except:
                                pass
                            wb = None
                        
                        time.sleep(wait_time)
                    else:
                        error_msg = f"Refresh failed after {max_refresh_retries} attempts: {refresh_error}"
                        print(f"    [WARNING] {error_msg}")
                        results[filename]['error'] = error_msg
                        results[filename]['refreshed'] = False
                
                finally:
                    # Always close workbook after attempt
                    if wb:
                        try:
                            wb.Close(SaveChanges=False)
                        except:
                            pass
                        wb = None
            
            # Brief pause between files to let Excel settle
            time.sleep(1)
            
            # READ PHASE - Always try to read, even if refresh failed
            if file_config['columns_needed'] is not None:
                # Wait for file to be unlocked after Excel closes it
                if not wait_for_file_unlock(filepath, timeout=10):
                    error_msg = "File still locked after Excel operations"
                    print(f"    [WARNING] {error_msg}")
                    if not results[filename]['error']:  # Don't overwrite previous error
                        results[filename]['error'] = error_msg
                    continue
                
                try:
                    print(f"    -> Reading data with pandas...")
                    df = pd.read_excel(filepath, sheet_name=file_config['sheet_name'])
                    
                    # Process columns
                    missing_cols = [
                        col for col in file_config['columns_needed'] 
                        if col not in df.columns
                    ]
                    
                    if missing_cols:
                        print(f"    [WARNING] Missing columns: {missing_cols}")
                        print(f"    Available columns: {list(df.columns)[:10]}")
                        # Add missing columns as None
                        for col in missing_cols:
                            df[col] = None
                    
                    df = df[file_config['columns_needed']].copy()
                    
                    # Rename if needed
                    if file_config['rename_map']:
                        df = df.rename(columns=file_config['rename_map'])
                    
                    results[filename]['data'] = df
                    results[filename]['success'] = True
                    print(f"    [OK] Read {len(df):,} rows successfully")
                    
                except Exception as read_error:
                    error_msg = f"Failed to read file: {read_error}"
                    print(f"    [WARNING] {error_msg}")
                    if not results[filename]['error']:
                        results[filename]['error'] = error_msg
            else:
                # For IA_CA Milestones, just mark as successful if refresh worked
                results[filename]['success'] = refresh_success
        
    except Exception as e:
        print(f"\n  [ERROR] Critical error in batch refresh: {e}")
        import traceback
        traceback.print_exc()
    
    finally:
        # Clean up Excel
        if excel:
            try:
                print(f"\n  -> Closing Excel.Application...")
                excel.Quit()
                print(f"    [OK] Excel closed")
            except Exception as e:
                print(f"    [WARNING] Error closing Excel: {e}")
            excel = None
        
        # Uninitialize COM
        try:
            pythoncom.CoUninitialize()
        except:
            pass
        
        # Force garbage collection
        gc.collect()
        
        # Wait for Excel process to fully exit
        print(f"  -> Waiting for Excel process to exit...")
        if wait_for_excel_process_exit(timeout=10):
            print(f"    [OK] Excel process exited cleanly")
        else:
            print(f"    [WARNING] Excel process may still be running")
        
        # Final wait for file system to stabilize
        time.sleep(2)
    
    return results


def fetch_s2q_dataflow():
    """
    Refresh and fetch S2Q Master data from Excel file.
    Returns DataFrame with columns: eQuotes Used, Submitted Date, Final Status, Root Cause
    """
    print("\n  -> Fetching S2Q Master data from Excel file...")
    
    try:
        import win32com.client as win32
        import time
        import gc
        
        s2q_file_path = os.path.join(CUSTOM_DATA_DIR, "S2Q Master.xlsx")
        
        # Check if file exists
        if not os.path.exists(s2q_file_path):
            print(f"    [ERROR] File not found: {s2q_file_path}")
            return None
        
        # Retry logic for Excel refresh
        max_retries = 3
        for attempt in range(max_retries):
            excel = None
            wb = None
            
            try:
                print(f"    -> Opening S2Q Master.xlsx... (attempt {attempt + 1}/{max_retries})")
                
                # Use dynamic dispatch to avoid gen_py cache issues
                excel = win32.dynamic.Dispatch('Excel.Application')
                    
                excel.Visible = False
                excel.DisplayAlerts = False
                
                wb = excel.Workbooks.Open(s2q_file_path)
                
                print(f"    -> Refreshing Power Query connections...")
                wb.RefreshAll()
                excel.CalculateUntilAsyncQueriesDone()
                
                print(f"    -> Saving refreshed data...")
                wb.Save()
                
                # Success - break retry loop
                print(f"    [OK] Refresh successful")
                break
                
            except Exception as refresh_error:
                if attempt < max_retries - 1:
                    print(f"    [WARNING] Refresh failed: {refresh_error}")
                    print(f"    -> Retrying in 3 seconds...")
                    time.sleep(3)
                else:
                    print(f"    [ERROR] Refresh failed after {max_retries} attempts: {refresh_error}")
                    return None
            
            finally:
                # Always close Excel, even on failure
                if wb:
                    try:
                        wb.Close(SaveChanges=False)
                    except:
                        pass
                
                if excel:
                    try:
                        excel.Quit()
                    except:
                        pass
                
                # Release COM objects
                wb = None
                excel = None
                gc.collect()
                time.sleep(1)
        
        # Wait for Excel to fully close
        print(f"    -> Waiting for Excel to release file lock...")
        time.sleep(2)
        
        # Now read with pandas after Excel is closed
        print(f"    -> Reading data into pandas...")
        df = pd.read_excel(s2q_file_path, sheet_name=0)  # Use sheet_name='S2Q Master' if specific sheet
        
        # Keep only the columns we need
        columns_to_keep = ['eQuotes Used', 'Submitted Date', 'Final Status', 'Root Cause']
        missing_cols = [col for col in columns_to_keep if col not in df.columns]
        
        if missing_cols:
            print(f"    [WARNING] Warning: Missing columns in S2Q Master: {missing_cols}")
            print(f"    Available columns: {list(df.columns)[:10]}")
            # Add missing columns as None
            for col in missing_cols:
                df[col] = None
        
        df = df[columns_to_keep].copy()
        
        # Rename eQuotes Used to match join key
        df = df.rename(columns={'eQuotes Used': '_s2q_join_key'})
        
        print(f"    [OK] Fetched {len(df):,} rows from S2Q Master")
        return df
        
    except Exception as e:
        print(f"    [ERROR] Error fetching S2Q Master: {str(e)}")
        import traceback
        traceback.print_exc()
        return None


# ============================================================================
# IA/CA MILESTONE LOOKUP SYSTEM
# ============================================================================

# Global variables to cache milestone lookup tables
_milestone_lookup_cache = {
    'ia_milestones': None,
    'ca_milestones': None,
    'last_refresh': None
}

def refresh_ia_ca_milestones():
    """
    Refresh the IA_CA Milestones.xlsx file using same pattern as S2Q Master.
    Returns True if successful, False otherwise.
    """
    try:
        import win32com.client as win32
        import time
        import gc
        
        ia_ca_file_path = os.path.join(CUSTOM_DATA_DIR, "IA_CA Milestones.xlsx")
        
        # Check if file exists
        if not os.path.exists(ia_ca_file_path):
            print(f"    [WARNING] IA_CA Milestones.xlsx not found at: {ia_ca_file_path}")
            print(f"    -> Will attempt to use existing data if available")
            return False
        
        print(f"\n  -> Refreshing IA_CA Milestones.xlsx...")
        
        # Retry logic for Excel refresh
        max_retries = 3
        for attempt in range(max_retries):
            excel = None
            wb = None
            
            try:
                print(f"    -> Opening IA_CA Milestones.xlsx... (attempt {attempt + 1}/{max_retries})")
                
                # Use dynamic dispatch to avoid gen_py cache issues
                excel = win32.dynamic.Dispatch('Excel.Application')
                    
                excel.Visible = False
                excel.DisplayAlerts = False
                
                wb = excel.Workbooks.Open(ia_ca_file_path)
                
                print(f"    -> Refreshing Power Query connections...")
                wb.RefreshAll()
                excel.CalculateUntilAsyncQueriesDone()
                
                print(f"    -> Saving refreshed data...")
                wb.Save()
                
                # Success - break retry loop
                print(f"    [OK] IA_CA_Milestones refresh successful")
                return True
                
            except Exception as refresh_error:
                if attempt < max_retries - 1:
                    print(f"    [WARNING] Refresh failed: {refresh_error}")
                    print(f"    -> Retrying in 3 seconds...")
                    time.sleep(3)
                else:
                    print(f"    [WARNING] Refresh failed after {max_retries} attempts: {refresh_error}")
                    print(f"    -> Will attempt to use existing data")
                    return False
            
            finally:
                # Always close Excel, even on failure
                if wb:
                    try:
                        wb.Close(SaveChanges=False)
                    except:
                        pass
                
                if excel:
                    try:
                        excel.Quit()
                    except:
                        pass
                
                # Release COM objects
                wb = None
                excel = None
                gc.collect()
                time.sleep(1)
        
        return False
        
    except Exception as e:
        print(f"    [WARNING] Could not refresh IA_CA_Milestones: {e}")
        print(f"    -> Will attempt to use existing data")
        return False


def load_ia_ca_milestone_tables():
    """
    Load and parse the IA_CA Milestones.xlsx file into lookup tables.
    Caches results globally to avoid repeated file I/O.
    Returns tuple: (ia_df, ca_df) or (None, None) if failed.
    """
    global _milestone_lookup_cache
    
    # Return cached data if available
    if (_milestone_lookup_cache['ia_milestones'] is not None and 
        _milestone_lookup_cache['ca_milestones'] is not None):
        return (_milestone_lookup_cache['ia_milestones'], 
                _milestone_lookup_cache['ca_milestones'])
    
    try:
        ia_ca_file_path = os.path.join(CUSTOM_DATA_DIR, "IA_CA Milestones.xlsx")
        
        if not os.path.exists(ia_ca_file_path):
            print(f"    [WARNING] IA_CA Milestones.xlsx not found")
            return None, None
        
        print(f"  -> Loading IA_CA_Milestones lookup tables...")
        
        # Read both sheets
        df_ia = pd.read_excel(ia_ca_file_path, sheet_name='IA_MS')
        df_ca = pd.read_excel(ia_ca_file_path, sheet_name='CA_MS')
        
        print(f"    [OK] Loaded {len(df_ia)} IA rules, {len(df_ca)} CA rules")
        
        # Cache the results
        _milestone_lookup_cache['ia_milestones'] = df_ia
        _milestone_lookup_cache['ca_milestones'] = df_ca
        _milestone_lookup_cache['last_refresh'] = datetime.now()
        
        return df_ia, df_ca
        
    except Exception as e:
        print(f"    [ERROR] Failed to load IA_CA_Milestones: {e}")
        return None, None


def parse_milestone_list(milestone_str):
    """
    Parse a milestone string into a clean list of milestone codes.
    
    Examples:
        "MS 1555, MS 5175" -> ["MS1555", "MS5175"]
        "MS 1555 , MS 15550, MS 1557" -> ["MS1555", "MS15550", "MS1557"]
        "MS1559, MS5350" -> ["MS1559", "MS5350"]
    
    Returns: list of milestone codes (e.g., ["MS1555", "MS5175"])
    """
    if pd.isna(milestone_str):
        return []
    
    # Convert to string and clean
    ms_str = str(milestone_str).strip()
    
    # Split by comma
    parts = ms_str.split(',')
    
    milestones = []
    for part in parts:
        # Clean whitespace
        part = part.strip()
        
        # Remove "MS" prefix and spaces, then add back clean "MS" prefix
        # This handles "MS 1555", "MS1555", etc.
        part = part.replace('MS', '').replace(' ', '').strip()
        
        if part:  # If we have a number
            milestones.append(f"MS{part}")
    
    return milestones


def find_milestone_match(row, lookup_df, lookup_type='IA'):
    """
    Find the most specific matching rule for a CR from the milestone lookup table.
    
    Args:
        row: DataFrame row representing a CR
        lookup_df: The IA_MS or CA_MS lookup table
        lookup_type: 'IA' or 'CA' (for column name reference)
    
    Returns:
        List of milestone codes (e.g., ["MS1555", "MS5175"]) or empty list if no match
    """
    if lookup_df is None or lookup_df.empty:
        return []
    
    # Get CR attributes
    sub_project = row.get('Sub-Project', '')
    abio_type = row.get('ABIO Project Type', '')
    region = row.get('Region', '')
    item_code = row.get('Item Code', '')
    phase_type = str(row.get('Phase Type', '')).strip()
    
    # Determine if this is a Civil CR
    is_civil = 'civil' in phase_type.lower()
    
    # Find all matching rows (we'll pick the most specific later)
    matches = []
    
    for idx, lookup_row in lookup_df.iterrows():
        # Primary match: Project name
        if lookup_row.get('Project', '') != sub_project:
            continue
        
        # Track specificity (higher = more specific)
        specificity = 1  # Base score for project match
        
        # Check ABIO Project Type (if column exists)
        if 'ABIO Project Type' in lookup_df.columns:
            lookup_abio = lookup_row.get('ABIO Project Type', '')
            # Skip check if blank/NaN - means "all ABIO types match"
            if pd.notna(lookup_abio) and str(lookup_abio).strip() and str(lookup_abio).strip().lower() != 'nan':
                lookup_abio_str = str(lookup_abio).strip()
                
                # Check if lookup contains comma-separated list of ABIO types
                if ',' in lookup_abio_str:
                    # Multiple ABIO types in lookup - check if CR's ABIO type is in the list
                    abio_list = [a.strip() for a in lookup_abio_str.split(',')]
                    if abio_type not in abio_list:
                        continue  # CR's ABIO type not in the allowed list
                    specificity += 10
                else:
                    # Single ABIO type - exact match required
                    if lookup_abio_str != abio_type:
                        continue
                    specificity += 10
        
        # Check Region
        if 'Region' in lookup_df.columns:
            lookup_region = lookup_row.get('Region', '')
            # Skip check if blank/NaN - means "all regions match"
            if pd.notna(lookup_region) and str(lookup_region).strip() and str(lookup_region).strip().lower() != 'nan':
                lookup_region_str = str(lookup_region).strip()
                if lookup_region_str.startswith('<>'):
                    # Inverse match - all regions EXCEPT specified ones
                    excluded_regions = lookup_region_str.replace('<>', '').strip().split(',')
                    excluded_regions = [r.strip() for r in excluded_regions]
                    if region in excluded_regions:
                        continue
                    specificity += 5
                else:
                    # Exact match required
                    if lookup_region_str != region:
                        continue
                    specificity += 10
        
        # Check Item Code
        if 'Item Code' in lookup_df.columns:
            lookup_item = lookup_row.get('Item Code', '')
            # Skip check if lookup_item is NaN/blank - means "all item codes match"
            if pd.notna(lookup_item) and str(lookup_item).strip() and str(lookup_item).strip().lower() != 'nan':
                lookup_item_str = str(lookup_item).strip()
                if lookup_item_str.startswith('<>'):
                    # Inverse match - all item codes EXCEPT specified ones
                    excluded_items = lookup_item_str.replace('<>', '').strip().split(',')
                    excluded_items = [ic.strip() for ic in excluded_items]
                    if item_code in excluded_items:
                        continue  # Skip this row - item code is excluded
                    specificity += 5
                else:
                    # Exact match required - item code must be in the list
                    item_codes = [ic.strip() for ic in lookup_item_str.split(',')]
                    if item_code not in item_codes:
                        continue
                    specificity += 15
        
        # Check Phase Type
        lookup_phase = lookup_row.get('Phase Type', '')
        # Skip check if blank/NaN - means "all phase types match"
        if pd.notna(lookup_phase) and str(lookup_phase).strip() and str(lookup_phase).strip().lower() != 'nan':
            lookup_phase_str = str(lookup_phase).strip()
            
            if lookup_phase_str.startswith('<>'):
                # Inverse match - exclude specified phase type(s)
                excluded_phase = lookup_phase_str.replace('<>', '').strip()
                
                # Check if the CR's phase type contains the excluded phase (case-insensitive substring match)
                if excluded_phase.lower() in phase_type.lower():
                    continue  # Skip this rule - phase type is excluded
                specificity += 8
            elif lookup_phase_str == 'Civil':
                # Exact match - must be civil
                if not is_civil:
                    continue
                specificity += 8
            else:
                # Exact match - phase type must contain the specified value (case-insensitive substring match)
                if lookup_phase_str.lower() not in phase_type.lower():
                    continue
                specificity += 8
        
        # This row matches - get the milestone list
        ms_column = f'MS to be considered for {lookup_type} of CRs'
        milestone_str = lookup_row.get(ms_column, '')
        milestones = parse_milestone_list(milestone_str)
        
        if milestones:
            matches.append({
                'specificity': specificity,
                'milestones': milestones,
                'lookup_row': lookup_row
            })
    
    # Return most specific match
    if matches:
        matches.sort(key=lambda x: x['specificity'], reverse=True)
        return matches[0]['milestones']
    
    return []



def get_invoice_milestone(row, lookup_df):
    """
    Get the invoice milestone from the "For Crane" column for MSC/VAR/EST quote CRs.
    Used to determine if final invoice is needed.
    
    EXCLUSION: Returns None if CR Category contains 'invoice' - invoice-based items
    don't require the same crane invoice milestone tracking as quote-based items.
    
    Returns: milestone code (e.g., "MS1555") or None
    """
    if lookup_df is None or lookup_df.empty:
        return None
    
    # Check CR Category - exclude if it contains 'invoice'
    cr_category = str(row.get('CR Category', '')).lower()
    if 'invoice' in cr_category:
        return None  # Invoice-based items don't use crane quote milestone logic
    
    # Only applicable to quote CRs with MSC/VAR/EST item codes
    item_code = row.get('Item Code', '')
    if not any(x in item_code for x in ['MSC', 'VAR', 'EST']):
        return None
    
    # Find matching row (same logic as find_milestone_match)
    sub_project = row.get('Sub-Project', '')
    
    for idx, lookup_row in lookup_df.iterrows():
        if lookup_row.get('Project', '') != sub_project:
            continue
        
        # Get the "For Crane" milestone
        crane_ms = lookup_row.get('For Crane', '')
        if pd.notna(crane_ms) and crane_ms:
            # Parse to get clean milestone code
            # "MS 1555 Construction Complete Actual" -> "MS1555"
            crane_clean = str(crane_ms).replace('MS', '').split()[0].strip()
            if crane_clean:
                return f"MS{crane_clean}"
    
    return None

def load_excel_file(file_key):
    """Load Excel file from local path"""
    file_info = FILES[file_key]
    path = file_info['path']
    sheet = file_info['sheet']
    
    try:
        if sheet:
            df = pd.read_excel(path, sheet_name=sheet)
        else:
            df = pd.read_excel(path)
        return df
    except Exception as e:
        raise Exception(f"Error loading {path}: {str(e)}")

# ============================================================================
# MAIN EXECUTION - SKIP IF USING PM BULK FLAGS AND FILE EXISTS
# ============================================================================

if not SKIP_MASTER_GENERATION:
    print("\n[1/9] Loading data sources...")
    
    data = {}
    errors = []

    # Load Main Data
    try:
        print("  -> Loading: Main Data (All Years CR Report)...")
        df = load_excel_file('main')
        print(f"    [OK] Loaded {len(df):,} rows")
        data['main'] = df
    except Exception as e:
        errors.append(f"Main Data: {str(e)}")
        print(f"    [ERROR] Error: {e}")

    # Load CPO Cancelled
    try:
        print("  -> Loading: CPO Line cancelled...")
        df = load_excel_file('cpo_cancelled')
        print(f"    [OK] Loaded {len(df):,} rows")
        data['cpo_cancelled'] = df
    except Exception as e:
        errors.append(f"CPO Cancelled: {str(e)}")
        print(f"    [ERROR] Error: {e}")

    # Load TMO Lines
    try:
        print("  -> Loading: TMO Lines to be modified...")
        df = load_excel_file('tmo_lines')
        print(f"    [OK] Loaded {len(df):,} rows")
        data['tmo_lines'] = df
    except Exception as e:
        errors.append(f"TMO Lines: {str(e)}")
        print(f"    [ERROR] Error: {e}")

    # Load End Remarks
    try:
        print("  -> Loading: End Remarks Custom...")
        df = load_excel_file('end_remarks')
        print(f"    [OK] Loaded {len(df):,} rows")
        data['end_remarks'] = df
    except Exception as e:
        errors.append(f"End Remarks: {str(e)}")
        print(f"    [ERROR] Error: {e}")

    # Load Supplier on Hold
    try:
        print("  -> Loading: Supplier on Hold...")
        df = load_excel_file('supplier_hold')
        print(f"    [OK] Loaded {len(df):,} rows")
        data['supplier_hold'] = df
    except Exception as e:
        errors.append(f"Supplier on Hold: {str(e)}")
        print(f"    [ERROR] Error: {e}")

    # Load Market Contacts with mapping tables
    try:
        print("  -> Loading: Market Contacts workbook...")
        
        market_contacts_raw = load_excel_file('market_contacts')
        print(f"    [OK] Market Contacts: {len(market_contacts_raw):,} rows")
        
        # FIRST: Extract mapping columns
        # INTELLIGENT MAPPING COLUMNS DETECTION
        # Instead of hardcoding column positions (K, L, M), detect them by analyzing the data
        # Look for columns that match the expected patterns:
        #   - Phase Type column: Contains values like "Crane", "Troubleshooting", "Precon", "Deployment"
        #   - Items/Category column: Contains MSC codes, VAR codes, or category keywords
        
        col_phase_type = None
        col_items_category = None
        
        print(f"    -> Detecting mapping columns by analyzing data patterns...")
        
        # Strategy: Look for two adjacent columns where:
        # 1. First column contains phase type keywords
        # 2. Second column contains item codes or category keywords
        
        phase_type_keywords = ['crane', 'troubleshooting', 'precon', 'deployment', 'scoping', 
                               'c&i', 'abio', 'small cell', 'cni', 'diy']
        item_code_patterns = ['msc', 'var', 'pre-con', 'deployment', 'c&i']
        
        # Check each column pair
        for i in range(len(market_contacts_raw.columns) - 1):
            col1_name = market_contacts_raw.columns[i]
            col2_name = market_contacts_raw.columns[i + 1]
            
            # Skip if already identified columns (Markets, Region, etc.)
            if col1_name in ['Markets', 'Region', 'Project Name', 'Phase Type', 'Item Codes',
                            'Quote Type', 'PDs', 'Additional PM1', 'Additional PM2',
                            'Additional PM3', 'Lead PM', 'Integration PM', 'PDs Email', 'PMs Email']:
                continue
            
            # Get sample values from first 15 rows (where mapping data typically is)
            col1_values = market_contacts_raw[col1_name].iloc[:15].dropna().astype(str).str.lower()
            col2_values = market_contacts_raw[col2_name].iloc[:15].dropna().astype(str).str.lower()
            
            # Check if col1 looks like Phase Type column
            col1_matches = sum(any(keyword in val for keyword in phase_type_keywords) for val in col1_values)
            
            # Check if col2 looks like Item Codes/Category column
            col2_matches = sum(any(pattern in val for pattern in item_code_patterns) for val in col2_values)
            
            # If we found a good match (at least 2 matches in each column)
            if col1_matches >= 2 and col2_matches >= 2:
                col_phase_type = col1_name
                col_items_category = col2_name
                print(f"    [OK] Detected mapping columns:")
                print(f"        Phase Type: Column '{col_phase_type}' (matched {col1_matches} phase type keywords)")
                print(f"        Items/Category: Column '{col_items_category}' (matched {col2_matches} item code patterns)")
                break
        
        # Fallback: If pattern detection fails, try hardcoded positions (T=col 19, U=col 20)
        if not col_phase_type or not col_items_category:
            print(f"    [WARNING] Pattern-based detection failed, trying hardcoded positions...")

            # Reference tables start at column T (index 19)
            if 'Column_T' in market_contacts_raw.columns:
                col_phase_type = 'Column_T'
            elif 'Unnamed: 19' in market_contacts_raw.columns:
                col_phase_type = 'Unnamed: 19'

            if col_phase_type:
                if 'Column_U' in market_contacts_raw.columns:
                    col_items_category = 'Column_U'
                elif 'Unnamed: 20' in market_contacts_raw.columns:
                    col_items_category = 'Unnamed: 20'

            if col_phase_type and col_items_category:
                print(f"    [OK] Found via fallback: Phase Type in '{col_phase_type}', Items/Category in '{col_items_category}'")
        
        if col_phase_type and col_items_category:
            # Rename for easier handling
            mapping_data = market_contacts_raw[[col_phase_type, col_items_category]].copy()
            mapping_data.columns = ['Column_PhaseType', 'Column_ItemsCategory']
            mapping_data['Index'] = range(len(mapping_data))
            
            # PART 1: Item Code to Phase Type (Index <= 10)
            itemcode_section = mapping_data[(mapping_data['Index'] <= 10) & 
                                           mapping_data['Column_PhaseType'].notna() & 
                                           mapping_data['Column_ItemsCategory'].notna()].copy()
            
            item_codes_expanded = []
            for _, row in itemcode_section.iterrows():
                phase_type = row['Column_PhaseType']  # Phase Type
                item_codes_str = str(row['Column_ItemsCategory'])  # Item codes
                # Handle exclusion syntax (<>)
                if item_codes_str.startswith('<>'):
                    item_codes_str = item_codes_str[2:]
                item_codes = item_codes_str.split(',')
                item_codes = [code.strip() for code in item_codes if code.strip()]
                for item_code in item_codes:
                    item_codes_expanded.append({'Item Code': item_code, 'Phase Type': phase_type})
            
            data['item_mapping'] = pd.DataFrame(item_codes_expanded)
            print(f"    [OK] ItemCodePhaseMapping: {len(data['item_mapping']):,} rows")
            print(f"    [OK] Found mapping columns: Phase Type in '{col_phase_type}', Items/Category in '{col_items_category}'")
            
            # PART 2: Phase Type to Category (Index > 10)
            category_section = mapping_data[(mapping_data['Index'] > 10) & 
                                           mapping_data['Column_PhaseType'].notna() & 
                                           mapping_data['Column_ItemsCategory'].notna()].copy()
            
            data['phase_category'] = category_section[['Column_PhaseType', 'Column_ItemsCategory']].rename(
                columns={'Column_PhaseType': 'Phase Type', 'Column_ItemsCategory': 'Category'}
            )
            print(f"    [OK] PhaseTypeCategoryMapping: {len(data['phase_category']):,} rows")
        else:
            # Mapping columns not found - create empty dataframes so script can continue
            print(f"    [WARNING] Warning: Mapping columns not found - PM Assignment may be incomplete")
            print(f"    -> Pattern detection searched for phase type keywords: {phase_type_keywords[:5]}...")
            print(f"    -> Pattern detection searched for item code patterns: {item_code_patterns}")
            print(f"    -> Fallback positions checked: T/U (Unnamed: 19/20)")
            print(f"    -> Available columns: {list(market_contacts_raw.columns)[:20]}")
            print(f"    -> First 5 rows of data:")
            for i in range(min(5, len(market_contacts_raw))):
                print(f"       Row {i}: {list(market_contacts_raw.iloc[i])[:10]}")
            data['item_mapping'] = pd.DataFrame(columns=['Item Code', 'Phase Type'])
            data['phase_category'] = pd.DataFrame(columns=['Phase Type', 'Category'])
        
        # SECOND: Clean Market Contacts for PM Assignment (from RAW data)
        # Keep only needed columns
        contacts_cols_to_keep = ["Markets", "Region", "Project Name", "Phase Type", "Item Codes",
                                 "Quote Type", "PDs", "Additional PM1", "Additional PM2",
                                 "Additional PM3", "Lead PM", "Integration PM", "PDs Email", "PMs Email"]
        # Only keep columns that exist
        contacts_cols_to_keep = [col for col in contacts_cols_to_keep if col in market_contacts_raw.columns]
        market_contacts_cleaned = market_contacts_raw[contacts_cols_to_keep].copy()

        # Rename columns to match query
        rename_map = {
            "Markets": "Market",
            "Project Name": "Sub-Project",
        }
        market_contacts_cleaned = market_contacts_cleaned.rename(columns=rename_map)

        # Build Assigned PM by joining all populated PM columns with '/'
        # Integration PM is intentionally excluded — handled separately via keyword matching
        pm_name_cols = ["Additional PM1", "Additional PM2", "Additional PM3", "Lead PM"]
        available_pm_cols = [c for c in pm_name_cols if c in market_contacts_cleaned.columns]
        market_contacts_cleaned['Assigned PM'] = market_contacts_cleaned[available_pm_cols].apply(
            lambda row: '/'.join([str(v).strip() for v in row if pd.notna(v) and str(v).strip()]),
            axis=1
        )
        market_contacts_cleaned['Assigned PM'] = market_contacts_cleaned['Assigned PM'].replace('', None)

        # Trim and uppercase specific columns
        for col in ['Region', 'Market', 'Sub-Project']:
            if col in market_contacts_cleaned.columns:
                market_contacts_cleaned[col] = market_contacts_cleaned[col].apply(
                    lambda x: str(x).upper().strip() if pd.notna(x) else None
                )
        
        print(f"    [OK] Market Contacts cleaned: {len(market_contacts_cleaned):,} rows")
        data['market_contacts'] = market_contacts_cleaned
            
    except Exception as e:
        errors.append(f"Market Contacts: {str(e)}")
        print(f"    [ERROR] Error: {e}")

    # Check for critical errors
    if 'main' not in data:
        print("\n[ERROR] Cannot proceed without main data source")
        exit(1)

    if len(errors) > 0:
        print(f"\n[WARNING] {len(errors)} data sources failed to load")
        print("Continuing with available data...")

    print("\n[OK] Data loading complete!")

# ============================================================================
# DATA PROCESSING
# ============================================================================

    print("\n[2/9] Setting up base data...")
    df = data['main'].copy()

    # Early filtering for performance - remove already closed records
    # EXCEPT: Always keep cancelled CPO lines and True Down records regardless of Problem Class
    # This filter ALWAYS applies, even in unfiltered mode
    print("  -> Filtering out closed records (except cancelled CPO and True Down)...")
    initial_count = len(df)

    if 'Problem Class' in df.columns:
        # Create mask for records to filter out
        # Filter Problem Class 02 & 03, but keep them if they meet protected criteria
        closed_mask = df['Problem Class'].isin(['02 CAd, Closed and Invoiced', '03 Closed'])
        
        # Check for protected status BEFORE End Remarks is calculated
        # 1. Cancelled CPO: has Details of CPO Line Cancellations populated
        is_cancelled_cpo = df['Details of CPO Line Cancellations'].notna() if 'Details of CPO Line Cancellations' in df.columns else pd.Series(False, index=df.index)
        
        # 2. True Down: will be merged from TMO lines file, but we need to check after merge
        # So for now, we'll apply the filter and then check again after TMO merge
        
        # Filter: remove closed records UNLESS they're cancelled CPO lines
        # Note: True Down check will happen after TMO merge (see below)
        df = df[~(closed_mask & ~is_cancelled_cpo)].copy()
        
        filtered_count = initial_count - len(df)
        print(f"  [OK] Filtered out {filtered_count:,} closed records (Problem Class 02 & 03)")
        print(f"  [OK] Preserved cancelled CPO lines (True Down check happens after TMO merge)")
    else:
        print("  [WARNING] Warning: Problem Class column not found - skipping early filter")

    # Filter out CO items based on specific criteria
    # Keep CO items that: (1) are pending CPO, OR (2) need milestone updates
    if args.generate_unfiltered:
        print("  -> FULL UNFILTERED MODE: Skipping 'co' filter (keeping all records)")
    else:
        print("  -> Filtering CO records (keeping pending CPO and MS update items)...")
        before_co_filter = len(df)
        
        if 'Equote CQT Integration ID Or Quote ID' in df.columns:
            def should_filter_co(row):
                """
                Determine if a CO item should be filtered out.
                Keep CO items that:
                1. Are pending CPO (no Customer PO or RO orders), OR
                2. Need milestone updates (have missing milestone data)
                
                Filter out CO items that are completed (have valid CPO and all MS updated).
                """
                equote_id = str(row.get('Equote CQT Integration ID Or Quote ID', '')).lower()
                
                # Check if this is a CO item (has 'co' in positions 7-9)
                is_co_item = (len(equote_id) >= 9 and 'co' in equote_id[7:9])
                
                # If not a CO item, don't filter
                if not is_co_item:
                    return False
                
                # Check Customer PO status
                customer_po = str(row.get('Customer PO', ''))
                is_cpo_pending = (
                    pd.isna(row.get('Customer PO')) 
                    or customer_po in ['Blank', '', 'None'] 
                    or customer_po.startswith('RO')
                )
                
                # If CPO is pending, KEEP this item (don't filter)
                if is_cpo_pending:
                    return False
                
                # Check if milestone updates are needed
                # Look for common milestone columns that might need updates
                milestone_cols = [col for col in df.columns if col.startswith('MS') and col[2:].isdigit()]
                has_missing_milestones = False
                
                # Check if any expected milestones are missing
                # This is a simplified check - the full Pending MS logic runs later
                for ms_col in milestone_cols[:10]:  # Check first 10 milestone columns
                    if pd.isna(row.get(ms_col)):
                        has_missing_milestones = True
                        break
                
                # If milestones need updating, KEEP this item (don't filter)
                if has_missing_milestones:
                    return False
                
                # CO item has valid CPO AND all milestones updated = filter it out
                return True
            
            # Apply the filter
            df = df[~df.apply(should_filter_co, axis=1)].copy()
            co_filtered_count = before_co_filter - len(df)
            print(f"  [OK] Filtered out {co_filtered_count:,} completed CO records")
            print(f"  [OK] Kept CO items pending CPO or needing MS updates")
        else:
            print("  [WARNING] Warning: Equote CQT Integration ID Or Quote ID column not found - skipping 'co' filter")

    if 'Marked Up Price' in df.columns:
        df = df.rename(columns={'Marked Up Price': 'Pre-Marked Up Price'})
        # CO records may still be present (pending CPO or needing MS updates)
        df['Marked Up Price'] = df['Pre-Marked Up Price'].fillna(0)
    else:
        df['Marked Up Price'] = 0

    df['Unique reference'] = df['ICR ID'].astype(str) + df['Equote CQT Integration ID Or Quote ID'].astype(str)
    df = df.drop_duplicates(subset=['Unique reference'])
    print(f"  [OK] After deduplication: {len(df):,} rows")

    # ============================================================================
    # MERGE LOOKUP TABLES
    # ============================================================================

    print("\n[3/9] Merging lookup tables...")

    # Merge CPO Cancelled
    if 'cpo_cancelled' in data:
        cpo_cancelled = data['cpo_cancelled'].copy()
        if 'Unique' in cpo_cancelled.columns:
            cpo_cancelled['Unique'] = cpo_cancelled['Unique'].astype(str)
            
            # Check if main data already has 'Details of CPO Line Cancellations' column
            if 'Details of CPO Line Cancellations' in df.columns:
                # Drop the existing column first to avoid _x, _y suffixes
                df = df.drop(columns=['Details of CPO Line Cancellations'], errors='ignore')
            
            df = df.merge(cpo_cancelled[['Unique', 'Details of CPO Line Cancellations']], 
                         left_on='Unique reference', right_on='Unique', how='left')
            df = df.drop(columns=['Unique'], errors='ignore')
            
    # Ensure CPO Cancelled Details column exists (even if merge didn't happen)
    if 'Details of CPO Line Cancellations' not in df.columns:
        df['Details of CPO Line Cancellations'] = None

    # Merge TMO Lines
    if 'tmo_lines' in data:
        tmo_lines = data['tmo_lines'].copy()
        print(f"  -> TMO Lines: {len(tmo_lines):,} rows loaded")
        
        # Create Unique Ref by concatenating ICR ID + Equote CQT Integration ID (same as main data)
        if 'ICR ID' in tmo_lines.columns and 'Equote CQT Integration ID Or Quote ID' in tmo_lines.columns:
            tmo_lines['Unique Ref'] = tmo_lines['ICR ID'].astype(str) + tmo_lines['Equote CQT Integration ID Or Quote ID'].astype(str)
            
            # The presence of a record in this file means it's a TMO to modify line
            # Create a status column with the fixed value
            tmo_lines['TMO Status'] = 'TMO to modify CPO line with the True down value'
            
            print(f"  -> Created Unique Ref from ICR ID + Equote CQT Integration ID")
            
            # Check if main data already has 'CR Status' column
            if 'CR Status' in df.columns:
                df = df.drop(columns=['CR Status'], errors='ignore')
            
            before_count = len(df)
            df = df.merge(tmo_lines[['Unique Ref', 'TMO Status']], 
                         left_on='Unique reference', right_on='Unique Ref', how='left')
            df = df.drop(columns=['Unique Ref'], errors='ignore')
            df = df.rename(columns={'TMO Status': 'Crane Status'})
            
            matched_count = df['Crane Status'].notna().sum()
            print(f"  [OK] TMO Lines merged: {matched_count:,} records matched out of {before_count:,}")
            
            # IMPORTANT: Restore any True Down records that were filtered out due to Problem Class
            # These should be preserved even if they're marked as closed/invoiced
            print(f"  -> Checking for True Down records that were filtered out...")
            
            # Get the original data to check for filtered True Down records
            original_df = data['main'].copy()
            original_df['Unique reference'] = original_df['ICR ID'].astype(str) + original_df['Equote CQT Integration ID Or Quote ID'].astype(str)
            
            # Find records in TMO file that aren't in current df (were filtered out)
            tmo_unique_refs = set(tmo_lines['Unique Ref'].values)
            current_unique_refs = set(df['Unique reference'].values)
            filtered_tmo_refs = tmo_unique_refs - current_unique_refs
            
            if filtered_tmo_refs:
                print(f"  -> Found {len(filtered_tmo_refs):,} True Down records that were filtered - restoring...")
                
                # Get these records from original data
                restored_records = original_df[original_df['Unique reference'].isin(filtered_tmo_refs)].copy()
                
                # Merge TMO status onto restored records
                restored_records = restored_records.merge(
                    tmo_lines[['Unique Ref', 'TMO Status']], 
                    left_on='Unique reference', 
                    right_on='Unique Ref', 
                    how='left'
                )
                restored_records = restored_records.drop(columns=['Unique Ref'], errors='ignore')
                restored_records = restored_records.rename(columns={'TMO Status': 'Crane Status'})
                
                # Apply same column processing as main df
                if 'Marked Up Price' in restored_records.columns:
                    restored_records = restored_records.rename(columns={'Marked Up Price': 'Pre-Marked Up Price'})
                    restored_records['Marked Up Price'] = restored_records['Pre-Marked Up Price'].fillna(0)
                else:
                    restored_records['Marked Up Price'] = 0
                
                # Concatenate back to main df
                df = pd.concat([df, restored_records], ignore_index=True)
                df = df.drop_duplicates(subset=['Unique reference'], keep='last')
                
                print(f"  [OK] Restored {len(restored_records):,} True Down records")
            else:
                print(f"  [OK] No filtered True Down records found - all accounted for")
        else:
            print(f"  [WARNING] Warning: Required columns not found in TMO Lines file")
            print(f"     Available columns: {list(tmo_lines.columns)}")
    else:
        print(f"  [WARNING] Warning: TMO Lines data not loaded")

    # Ensure Crane Status column exists (even if merge didn't happen)
    if 'Crane Status' not in df.columns:
        df['Crane Status'] = None

    df['Ref Supplier'] = df.apply(
        lambda row: row['Supplier ReAssigned'] if pd.notna(row.get('Supplier ReAssigned')) and row.get('Supplier ReAssigned') != ''
        else row.get('CQT Supplier'), axis=1
    )

    # Merge Supplier on Hold
    if 'supplier_hold' in data:
        supplier_hold = data['supplier_hold'].copy()
        if 'Supplier' in supplier_hold.columns:
            df = df.merge(supplier_hold[['Supplier', 'Supplier Status']], 
                         left_on='Ref Supplier', right_on='Supplier', how='left', suffixes=('', '_supp'))
            df = df.drop(columns=['Supplier'], errors='ignore')

    # Merge End Remarks Custom
    if 'end_remarks' in data:
        end_remarks = data['end_remarks'].copy()
        if 'Unique Merged' in end_remarks.columns:
            end_remarks['Unique Merged'] = end_remarks['Unique Merged'].astype(str)
            df = df.merge(end_remarks[['Unique Merged', 'Updates']], 
                         left_on='Unique reference', right_on='Unique Merged', how='left')
            df = df.drop(columns=['Unique Merged'], errors='ignore')
            df = df.rename(columns={'Updates': 'Custom Updates'})

    print(f"  [OK] Merged lookup tables")

# ============================================================================
# CALCULATE BASE FIELDS
# ============================================================================

    print("\n[4/9] Calculating base fields...")
    df['Customer Price'] = df['Sales Amount'].fillna(df['Marked Up Price'])
    df['Supplier Price'] = df['Approved Cost'].fillna(df['Quote Total'])

    def calc_cx_start(row):
        if pd.notna(row.get('MS1550')):
            return row['MS1550']
        elif row.get('Sub-Project') == 'TMO CnI DIY':
            return row.get('MS1970')
        elif row.get('Sub-Project') == 'General':
            return row.get('MS1899')
        return None

    df['Cx Start Date'] = df.apply(calc_cx_start, axis=1)

    def calc_cx_start_fcst(row):
        """Calculate Cx Start Forecast date from Magenta columns where status = 'p' (forecast)"""
        subproj = row.get('Sub-Project')
        
        # Helper function to check if status is forecast
        def is_forecast(status_val):
            if pd.isna(status_val):
                return False
            status_str = str(status_val).strip().lower()
            return status_str == 'p'
        
        # Check MS1550 first
        if is_forecast(row.get('Magenta MS # 1550 Status')) and pd.notna(row.get('Magenta MS # 1550 Date')):
            return row['Magenta MS # 1550 Date']
        
        # Check MS1551 if MS1550 doesn't have forecast
        if is_forecast(row.get('Magenta MS # 1551 Status')) and pd.notna(row.get('Magenta MS # 1551 Date')):
            return row['Magenta MS # 1551 Date']
        
        # Sub-project specific logic
        if subproj == 'TMO CnI DIY':
            if is_forecast(row.get('Magenta MS # 1970 Status')) and pd.notna(row.get('Magenta MS # 1970 Date')):
                return row['Magenta MS # 1970 Date']
        
        if subproj == 'General':
            if is_forecast(row.get('Magenta MS # 1899 Status')) and pd.notna(row.get('Magenta MS # 1899 Date')):
                return row['Magenta MS # 1899 Date']
        
        return None

    df['Cx Start Fcst'] = df.apply(calc_cx_start_fcst, axis=1)

    # Load milestone lookup tables for Cx calculations (cached after first call)
    _cx_ia_df, _cx_ca_df = load_ia_ca_milestone_tables()

    def calc_cx_complete(row):
        # Try CA milestones first (higher bar — final acceptance)
        ca_milestones = find_milestone_match(row, _cx_ca_df, 'CA') if _cx_ca_df is not None else []
        if ca_milestones:
            first_date = row.get(ca_milestones[0])
            if pd.notna(first_date):
                return first_date

        # Try IA milestones
        ia_milestones = find_milestone_match(row, _cx_ia_df, 'IA') if _cx_ia_df is not None else []
        if ia_milestones:
            first_date = row.get(ia_milestones[0])
            if pd.notna(first_date):
                return first_date

        return None

    df['CX Complete as per Project'] = df.apply(calc_cx_complete, axis=1)

    def calc_cx_status(row):
        subproj = row.get('Sub-Project')

        # --- Cx Completed: check CA milestones first, then IA ---
        # First milestone in the list being populated is sufficient for completion
        ca_milestones = find_milestone_match(row, _cx_ca_df, 'CA') if _cx_ca_df is not None else []
        if ca_milestones and pd.notna(row.get(ca_milestones[0])):
            return 'Cx Completed'

        ia_milestones = find_milestone_match(row, _cx_ia_df, 'IA') if _cx_ia_df is not None else []
        if ia_milestones and pd.notna(row.get(ia_milestones[0])):
            return 'Cx Completed'

        # --- Cx Started ---
        if subproj == 'NTM' and (pd.notna(row.get('MS1550')) or pd.notna(row.get('MS1551'))):
            return 'Cx Started'
        if pd.notna(row.get('MS1550')):
            return 'Cx Started'

        # --- Default ---
        return 'Cx Not Started Yet'

    df['Cx Status'] = df.apply(calc_cx_status, axis=1)

    # ============================================================================
    # ITEM CODE FOR LIFT - Calculate BEFORE Crane CR flag
    # ============================================================================
    
    def calc_item_code_for_lift(row):
        item_code = str(row.get('Item Code', ''))
        
        # Crane codes (MSC legacy + VAR current)
        if any(code in item_code for code in ['MSC001', 'MSC002', 'MSC003', 
                                               'VAR001', 'VAR002', 'VAR003']):
            return 'Crane'
        
        # Lift codes (MSC legacy + VAR current)
        if any(code in item_code for code in ['MSC004', 'MSC005', 'MSC006',
                                               'VAR004', 'VAR005', 'VAR006']):
            return 'Lift'
        
        # Scaffolding codes (MSC legacy + VAR current + EST estimated)
        if any(code in item_code for code in ['MSC011', 'VAR011', 'EST03']):
            return 'Scaffolding'
        
        # Permit codes (VAR + EST estimated)
        if any(code in item_code for code in ['VAR007', 'EST02']):
            return 'Permit'
        
        # EST01 - Estimated Crane/Lift costs
        if 'EST01' in item_code:
            return 'Crane/ Lift'
        
        # EST04 - Estimated Traffic Control costs
        if 'EST04' in item_code:
            return 'Traffic Control'
        
        # ZZZ003 is crane management fee - does not need invoice by itself
        return None

    df['Item code for lift'] = df.apply(calc_item_code_for_lift, axis=1)

    def calc_crane_cr(row):
        """
        Determine if this is a Crane CR (crane/lift/scaffolding/permit work).
        Simple categorization - if it's crane-related work, flag it.
        """
        cr_category = row.get('CR Category', '')
        
        # Method 1: CR Category indicates crane work
        if (cr_category == 'Initial Crane w 3rd party Quote' 
            and pd.isna(row.get('Initial Related CQT ID')) 
            and row.get('Cx Status') == 'Cx Completed'):
            return 'Crane CR'
        
        if (cr_category == 'Initial Crane w 3rd party Invoice'
            and pd.isna(row.get('Initial Related CQT ID'))
            and row.get('Cx Status') == 'Cx Completed'):
            return 'Crane CR'
        
        # Method 2: Item code categorization
        item_code_for_lift = row.get('Item code for lift')
        if item_code_for_lift in ['Crane', 'Lift', 'Crane/ Lift', 'Scaffolding', 'Permit', 'Traffic Control']:
            return 'Crane CR'
        
        return None
    
    df['Crane CR'] = df.apply(calc_crane_cr, axis=1)

    print(f"  [OK] Calculated base fields")

    # ============================================================================
    # CALCULATE END REMARKS AND RELATED FIELDS
    # ============================================================================

    print("\n[5/9] Calculating End Remarks and related fields...")

    def calc_end_remarks(row):
        custom_updates = row.get('Custom Updates')
        if pd.notna(custom_updates):
            return custom_updates
        
        problem_class = row.get('Problem Class')
        quote_status = row.get('Quote Status')
        cpo_cancelled = row.get('Details of CPO Line Cancellations')
        crane_status = row.get('Crane Status')
        approved_cost = row.get('Approved Cost', 0)
        sales_amount = row.get('Sales Amount', 0)
        customer_price = row.get('Customer Price', 0)
        customer_po = str(row.get('Customer PO', ''))
        equote_id = str(row.get('Equote CQT Integration ID Or Quote ID', ''))
        so_sog1 = row.get('SO# SOG#1')
        so_sog2 = row.get('SO# SOG#2')
        cbm_ms10 = row.get('CBM Value MS#10', 0)
        cbm_ms20 = row.get('CBM Value MS#20', 0)
        quote_type = row.get('Quote Type')
        spo_ms10 = row.get('SPO# MS#10')
        spo_ms20 = row.get('SPO# MS#20')
        supplier_price = row.get('Supplier Price', 0)
        ref_supplier = row.get('Ref Supplier')
        
        # CRITICAL: Check for Problem Class and Quote Status first (highest priority)
        # Pattern-based Problem Class handling for scalability
        
        # First, handle explicitly numbered Problem Classes (13-19)
        if problem_class == '19 Rejected':
            return '09. CR in Rejected Status'
        if problem_class == '18 CRM Review':
            return '00. CR in CM Review'
        if problem_class == '16 PM Review':
            return '01. CR in PM Review'
        if problem_class == '13 Appealed' or quote_status == 'Appealed' or quote_status == 'PM Appealed':
            if quote_status == 'PM Appealed':
                return '01. CR in PM Review'
            return '00. CR in CM Review'
        if problem_class == '15 PD Review' or quote_status in ['PD Review', 'Lead CDM Review']:
            return '02. CR in PD Review'
        if problem_class == '14 National PD Review' or quote_status == 'National PD Review':
            return '02. CR in PD Review'
        if problem_class == '17 CDM Review' or quote_status == 'CDM Review':
            return '00. CR in CM Review'
        
        # CRITICAL: CPO cancelled / true down always override everything else (including '12 CPO to Receive')
        if pd.notna(cpo_cancelled):
            return '08. TMO cancelled CPO line(s)'
        if crane_status == 'TMO to modify CPO line with the True down value':
            return 'TMO to modify CPO line with the True down value'
        
        # ========================================================================
        # INTELLIGENT PROBLEM CLASS PATTERN MATCHING
        # ========================================================================
        # This section uses pattern recognition to handle Problem Classes generically
        # rather than hardcoding each specific value
        
        if pd.notna(problem_class):
            problem_class_lower = str(problem_class).lower()
            
            # Pattern: "Internally Accepted" or "IA" with "missing Customer Acceptance" or "missing CA"
            # Examples: "06 Internally Accepted, missing Customer Acceptance", "IA missing CA"
            if ('internally accepted' in problem_class_lower or 'ia' in problem_class_lower) and \
               ('missing customer acceptance' in problem_class_lower or 'missing ca' in problem_class_lower):
                # IA complete but CA milestone missing
                # Decision: Is this item ready for CA, or still in IA workflow?
                # 
                # Logic: Check if there's a VALID CPO
                # - If valid CPO exists → Item is ready for CA → '07. CA Pending'
                # - If NO valid CPO → Item still in IA workflow (waiting for final invoice/CPO) → '06. IA Pending'
                #
                # This handles crane items (which need final invoice before CPO) and any other
                # items that complete IA but don't yet have a valid CPO
                
                has_valid_cpo = pd.notna(row.get('Customer PO')) and \
                                customer_po not in ['Blank', '', 'None'] and \
                                text_middle(customer_po, 0, 2) != 'RO'
                
                if has_valid_cpo:
                    # Before returning CA Pending, check if SO is still incomplete (CBM=0)
                    # SO Pending takes priority over CA Pending for Sellable items
                    if quote_type == 'Sellable':
                        if pd.isna(so_sog1) and pd.isna(so_sog2):
                            return '04. SO Pending'
                        if customer_price != 0 and pd.notna(so_sog1) and cbm_ms10 == 0 and pd.isna(so_sog2):
                            return '04. SO Pending'
                        if customer_price != 0 and pd.isna(so_sog1) and pd.notna(so_sog2) and cbm_ms20 == 0:
                            return '04. SO Pending'
                    # Valid CPO exists and SO is complete - ready for Customer Acceptance
                    return '07. CA Pending'
                else:
                    # No valid CPO yet - still in IA workflow
                    return '06. IA Pending'
            
            # Pattern: "CPO to Receive" or "Customer PO Pending"
            # Examples: "12 CPO to Receive", "CPO Pending", "Waiting for Customer PO"
            if 'cpo to receive' in problem_class_lower or \
               'customer po pending' in problem_class_lower or \
               ('cpo' in problem_class_lower and 'pending' in problem_class_lower):
                return '03. CPO Pending'
            
            # Pattern: "SPO Pending" or "Supplier PO Pending"
            # Examples: "SPO Pending", "Waiting for Supplier PO", "Supplier Purchase Order needed"
            if ('spo' in problem_class_lower and 'pending' in problem_class_lower) or \
               'supplier po pending' in problem_class_lower or \
               'supplier purchase order' in problem_class_lower:
                return '05. SPO Pending'
            
            # Pattern: "SO Pending" or "Sales Order Pending"
            # Examples: "SO Pending", "Sales Order needed", "Waiting for SO"
            if ('so' in problem_class_lower and 'pending' in problem_class_lower) or \
               'sales order pending' in problem_class_lower:
                return '04. SO Pending'
            
            # Pattern: "IA Pending" or "Internal Acceptance Pending"
            # Examples: "IA Pending", "Waiting for Internal Acceptance", "Internal Approval needed"
            if ('ia' in problem_class_lower and 'pending' in problem_class_lower) or \
               'internal acceptance pending' in problem_class_lower or \
               'internal approval' in problem_class_lower:
                return '06. IA Pending'
            
            # Pattern: "CA Pending" or "Customer Acceptance Pending"
            # Examples: "CA Pending", "Waiting for Customer Acceptance", "Customer Approval needed"
            if ('ca' in problem_class_lower and 'pending' in problem_class_lower) or \
               'customer acceptance pending' in problem_class_lower or \
               'customer approval' in problem_class_lower:
                return '07. CA Pending'
        
        # Legacy explicit check for backwards compatibility
        if problem_class == '12 CPO to Receive':
            return '03. CPO Pending'

        # --------------------------------------------------------------------------
        # Pending statuses (must come BEFORE any Closed logic)
        # --------------------------------------------------------------------------
        if customer_price != 0 and (
            pd.isna(row.get('Customer PO')) or customer_po in ['Blank', '', 'None'] or text_middle(customer_po, 0, 2) == 'RO'
        ):
            return '03. CPO Pending'

        if len(equote_id) >= 9 and 'co' in equote_id[7:9] and (
            pd.isna(row.get('Customer PO')) or customer_po in ['Blank', '', 'None'] or text_middle(customer_po, 0, 2) == 'RO'
        ):
            return '03. CPO Pending'

        if pd.isna(so_sog1) and pd.isna(so_sog2) and quote_type == 'Sellable':
            return '04. SO Pending'

        if customer_price != 0 and pd.notna(so_sog1) and cbm_ms10 == 0 and pd.isna(so_sog2) and quote_type == 'Sellable':
            return '04. SO Pending'

        if customer_price != 0 and pd.isna(so_sog1) and pd.notna(so_sog2) and cbm_ms20 == 0 and quote_type == 'Sellable':
            return '04. SO Pending'

        if (pd.isna(spo_ms10) or str(spo_ms10) == '') and (pd.isna(spo_ms20) or str(spo_ms20) == '') and supplier_price != 0 and ref_supplier == 'DEMO vendor':
            return 'Vendor to be assigned by PM'

        if (pd.isna(spo_ms10) or str(spo_ms10) == '') and (pd.isna(spo_ms20) or str(spo_ms20) == '') and supplier_price != 0:
            return '05. SPO Pending'

        # Check for IA Pending (Internal Acceptance) - if SPO exists but no IA milestone
        if (pd.notna(spo_ms10) or pd.notna(spo_ms20)) and \
           pd.isna(row.get('Int Acceptance MS#10')) and pd.isna(row.get('Int Acceptance MS#20')):
            return '06. IA Pending'

        # Check for CA Pending (Customer Acceptance)
        # Must have valid Customer PO (not Blank, not RO prefix) to check for CA Pending
        has_valid_cpo = pd.notna(row.get('Customer PO')) and customer_po not in ['Blank', '', 'None'] and text_middle(customer_po, 0, 2) != 'RO'
        
        if has_valid_cpo and pd.isna(row.get('Cust Acceptance MS#10')) and pd.isna(row.get('Cust Acceptance MS#20')):
            # For non-sellable items with CBM=0, we don't require an SO to be CA Pending
            # This handles AHLOB and other non-sellable sub-projects where CBM Value = 0
            if quote_type != 'Sellable' and cbm_ms10 == 0 and cbm_ms20 == 0:
                return '07. CA Pending'
            # For sellable items or non-sellable with CBM > 0, require SO to be present
            elif pd.notna(so_sog1) or pd.notna(so_sog2):
                return '07. CA Pending'

        # --------------------------------------------------------------------------
        # Closed statuses — evaluated last to avoid misclassifying Pending rows
        # --------------------------------------------------------------------------
        # FOC cases should always be Closed when both amounts are 0
        if approved_cost == 0 and sales_amount == 0:
            # Check if this is FOC (Free of Charge) - should be Closed
            if pd.notna(customer_po) and 'FOC' in str(customer_po).upper():
                return '10. Closed'
            
            # Otherwise, exclude CPO Pending cases
            if not (
                customer_price != 0 and (
                    pd.isna(row.get('Customer PO')) or customer_po in ['Blank', '', 'None'] or text_middle(customer_po, 0, 2) == 'RO'
                )
            ):
                return '10. Closed'

        # Check if both IA and CA milestones exist
        if (pd.notna(row.get('Int Acceptance MS#10')) or pd.notna(row.get('Int Acceptance MS#20'))) and \
           (pd.notna(row.get('Cust Acceptance MS#10')) or pd.notna(row.get('Cust Acceptance MS#20'))):
            return '10. Closed'
        
        # If sales is 0 and IA exists
        if sales_amount == 0 and (pd.notna(row.get('Int Acceptance MS#10')) or pd.notna(row.get('Int Acceptance MS#20'))):
            return '10. Closed'
        
        # If CA exists and approved cost is 0
        if (pd.notna(row.get('Cust Acceptance MS#10')) or pd.notna(row.get('Cust Acceptance MS#20'))) and approved_cost == 0:
            return '10. Closed'

        # Default fallback
        return 'wip'

    df['Change Management Remarks'] = df.apply(calc_end_remarks, axis=1)


    # ============================================================================
    # Pending MS calculation (uses IA/CA Milestone lookup tables)
    # ============================================================================
    
    # Load milestone lookup tables FIRST
    print("\n  -> Loading IA/CA Milestone lookup tables...")
    ia_milestones_df, ca_milestones_df = load_ia_ca_milestone_tables()
    
    if ia_milestones_df is not None and ca_milestones_df is not None:
        print(f"    [OK] IA/CA Milestone lookups loaded successfully")
    else:
        print(f"    [WARNING] Could not load IA/CA Milestone lookups - will use hardcoded logic")

    def calc_pending_ms_with_lookup(row):
        """
        Calculate Pending MS message using IA/CA milestone lookup tables.
        Falls back to hardcoded logic if lookup tables not available.
        Returns appropriate "MS # actual date not updated" message or None.
        """
        end_remarks = row.get('Change Management Remarks')
        
        # Only process IA Pending or CA Pending
        if end_remarks not in ['06. IA Pending', '07. CA Pending']:
            return None
        
        # Determine which lookup table to use
        lookup_type = 'IA' if end_remarks == '06. IA Pending' else 'CA'
        lookup_df = ia_milestones_df if lookup_type == 'IA' else ca_milestones_df
        
        # If lookup tables not available, fall back to old hardcoded logic
        if lookup_df is None or lookup_df.empty:
            return calc_pending_ms_hardcoded(row)
        
        # Get required milestones from lookup table
        required_milestones = find_milestone_match(row, lookup_df, lookup_type)
        
        # If no match found in lookup, try hardcoded logic
        if not required_milestones:
            return calc_pending_ms_hardcoded(row)
        
        # Check which milestones are missing
        missing_milestones = []
        present_milestones = []
        
        for ms_code in required_milestones:
            # Extract the number from MS code (e.g., "MS1555" -> "1555")
            ms_num = ms_code.replace('MS', '')
            # Check if this milestone column exists and has data
            ms_value = row.get(ms_code)
            if pd.isna(ms_value):
                missing_milestones.append(ms_num)
            else:
                present_milestones.append(ms_num)
        
        # If all milestones present, no message needed
        if not missing_milestones:
            return None
        
        # Generate appropriate message based on what's missing
        return f"MS # {'/'.join(missing_milestones)} actual date not updated"
    
    def calc_pending_ms_hardcoded(row):
        """
        FALLBACK: Original hardcoded milestone logic.
        Used when lookup tables are not available.
        """
        subproj = row.get('Sub-Project')
        phase_type = row.get('Phase Type')
        end_remarks = row.get('Change Management Remarks')
        item_code = str(row.get('Item Code', ''))
        region = row.get('Region', '')

        # Helper shortcut
        def isna(x): return pd.isna(x)
        
        # Helper function to check if item code contains any of the specified codes
        def has_item_code(codes_list):
            """Check if item_code contains any code from the list"""
            if pd.isna(item_code) or item_code.strip() == '':
                return False
            for code in codes_list:
                if code in item_code:
                    return True
            return False
        
        # Helper function to check if phase type is NOT a certain value
        def is_not_phase(phase_value):
            """Check if phase_type does NOT CONTAIN the specified value (case-insensitive)"""
            if pd.isna(phase_type):
                return True  # Treat NaN as "not matching" - does not contain the value
            # Check if phase_value substring is NOT in phase_type (case-insensitive)
            return phase_value.upper() not in str(phase_type).upper()
        
        # Crane item codes list
        crane_item_codes = ['MSC001', 'MSC002', 'MSC003', 'MSC004', 'MSC005', 'MSC006',
                           'VAR001', 'VAR002', 'VAR003', 'VAR004', 'VAR005', 'VAR006', 'ZZZ003']

        # ========================================================================
        # NTM - Complex logic based on Item Code, Phase Type, and End Remarks
        # ========================================================================
        if subproj == 'NTM':
            # CA Pending logic
            if end_remarks == '07. CA Pending':
                if is_not_phase('Civil'):
                    # Non-Civil: MS1555 AND MS5175
                    ms1555, ms5175 = row.get('MS1555'), row.get('MS5175')
                    if isna(ms1555) and isna(ms5175):
                        return "MS # 1555/5175 actual date not updated"
                    if not isna(ms1555) and isna(ms5175):
                        return "MS # 5175 actual date not updated"
                    if isna(ms1555) and not isna(ms5175):
                        return "MS # 1555 actual date not updated"
                else:  # Civil
                    # Civil: MS1551 AND MS4750
                    ms1551, ms4750 = row.get('MS1551'), row.get('MS4750')
                    if isna(ms1551) and isna(ms4750):
                        return "MS # 1551/4750 actual date not updated"
                    if not isna(ms1551) and isna(ms4750):
                        return "MS # 4750 actual date not updated"
                    if isna(ms1551) and not isna(ms4750):
                        return "MS # 1551 actual date not updated"
            
            # IA Pending logic
            elif end_remarks == '06. IA Pending':
                # With specific item codes
                if has_item_code(crane_item_codes):
                    # Check if Phase Type CONTAINS 'Civil' (case-insensitive, handles NaN)
                    is_civil = (not isna(phase_type) and 'CIVIL' in str(phase_type).upper())
                    if is_civil:
                        # Civil: MS1551 AND MS1553
                        ms1551, ms1553 = row.get('MS1551'), row.get('MS1553')
                        if isna(ms1551) and isna(ms1553):
                            return "MS # 1551/1553 actual date not updated"
                        if not isna(ms1551) and isna(ms1553):
                            return "MS # 1553 actual date not updated"
                        if isna(ms1551) and not isna(ms1553):
                            return "MS # 1551 actual date not updated"
                    else:
                        # Non-Civil: MS1555 AND MS15550
                        ms1555, ms15550 = row.get('MS1555'), row.get('MS15550')
                        if isna(ms1555) and isna(ms15550):
                            return "MS # 1555/15550 actual date not updated"
                        if not isna(ms1555) and isna(ms15550):
                            return "MS # 15550 actual date not updated"
                        if isna(ms1555) and not isna(ms15550):
                            return "MS # 1555 actual date not updated"
                else:
                    # Without those item codes
                    # Check if Phase Type CONTAINS 'Civil' (case-insensitive, handles NaN)
                    is_civil = (not isna(phase_type) and 'CIVIL' in str(phase_type).upper())
                    if is_civil:
                        # Civil: MS1551 AND MS1553
                        ms1551, ms1553 = row.get('MS1551'), row.get('MS1553')
                        if isna(ms1551) and isna(ms1553):
                            return "MS # 1551/1553 actual date not updated"
                        if not isna(ms1551) and isna(ms1553):
                            return "MS # 1553 actual date not updated"
                        if isna(ms1551) and not isna(ms1553):
                            return "MS # 1551 actual date not updated"
                    else:
                        # Non-Civil: MS1555 AND MS15550 AND MS1557
                        ms1555, ms15550, ms1557 = row.get('MS1555'), row.get('MS15550'), row.get('MS1557')
                        if isna(ms1555) and isna(ms15550) and isna(ms1557):
                            return "MS # 1555/15550/1557 actual date not updated"
                        if not isna(ms1555) and isna(ms15550) and isna(ms1557):
                            return "MS # 15550/1557 actual date not updated"
                        if not isna(ms1555) and not isna(ms15550) and isna(ms1557):
                            return "MS # 1557 actual date not updated"
                        if isna(ms1555) and not isna(ms15550) and isna(ms1557):
                            return "MS # 1555/1557 actual date not updated"
                        if isna(ms1555) and not isna(ms15550) and not isna(ms1557):
                            return "MS # 1555 actual date not updated"
                        if isna(ms1555) and isna(ms15550) and not isna(ms1557):
                            return "MS # 1555/15550 actual date not updated"
                        if not isna(ms1555) and isna(ms15550) and not isna(ms1557):
                            return "MS # 15550 actual date not updated"

        # ========================================================================
        # Lead The Way: MS1555
        # ========================================================================
        elif subproj == 'Lead The Way' and isna(row.get('MS1555')):
            return "MS # 1555 actual date not updated"

        # ========================================================================
        # TMO Anchor: MS1555
        # ========================================================================
        elif subproj == 'TMO Anchor' and isna(row.get('MS1555')):
            return "MS # 1555 Actual date not updated"

        # ========================================================================
        # TMO Anchor Ericsson Markets: MS1555
        # ========================================================================
        elif subproj == 'TMO Anchor Ericsson Markets' and isna(row.get('MS1555')):
            return "MS # 1555 actual date not updated"

        # ========================================================================
        # Small Cell Hub
        # ========================================================================
        elif subproj == 'Small Cell Hub':
            # Check if Phase Type CONTAINS 'Site Acquisition' (case-insensitive)
            is_site_acquisition = (pd.notna(phase_type) and 'SITE ACQUISITION' in str(phase_type).upper())
            if is_site_acquisition:
                # Site Acquisition: MS1504 AND MS3710 (no MS1403 per table)
                ms1504, ms3710 = row.get('MS1504'), row.get('MS3710')
                if isna(ms1504) and isna(ms3710):
                    return "MS # 1504/3710 Actual date not updated"
                if not isna(ms1504) and isna(ms3710):
                    return "MS # 3710 Actual date not updated"
                if isna(ms1504) and not isna(ms3710):
                    return "MS # 1504 Actual date not updated"
            else:
                # Non-Site Acquisition: MS1555 AND MS4750
                ms1555, ms4750 = row.get('MS1555'), row.get('MS4750')
                if isna(ms1555) and isna(ms4750):
                    return "MS # 1555/4750 actual date not updated"
                if not isna(ms1555) and isna(ms4750):
                    return "MS # 4750 actual date not updated"
                if isna(ms1555) and not isna(ms4750):
                    return "MS # 1555 actual date not updated"

        # ========================================================================
        # General: MS1899
        # ========================================================================
        elif subproj == 'General' and isna(row.get('MS1899')):
            return "MS # 1899 actual date not updated"

        # ========================================================================
        # ABIO Swap plus 5G Midband
        # ========================================================================
        elif subproj == 'ABIO Swap plus 5G Midband':
            # For IA Pending: MS1555 AND MS15550 AND MS1557
            if end_remarks == '06. IA Pending':
                ms1555, ms15550, ms1557 = row.get('MS1555'), row.get('MS15550'), row.get('MS1557')
                if isna(ms1555) and isna(ms15550) and isna(ms1557):
                    return "MS # 1555/15550/1557 actual date not updated"
                if not isna(ms1555) and isna(ms15550) and isna(ms1557):
                    return "MS # 15550/1557 actual date not updated"
                if not isna(ms1555) and not isna(ms15550) and isna(ms1557):
                    return "MS # 1557 actual date not updated"
                if isna(ms1555) and not isna(ms15550) and isna(ms1557):
                    return "MS # 1555/1557 actual date not updated"
                if isna(ms1555) and not isna(ms15550) and not isna(ms1557):
                    return "MS # 1555 actual date not updated"
                if isna(ms1555) and isna(ms15550) and not isna(ms1557):
                    return "MS # 1555/15550 actual date not updated"
                if not isna(ms1555) and isna(ms15550) and not isna(ms1557):
                    return "MS # 15550 actual date not updated"
            
            # For CA Pending: Complex logic based on Item Code and Region
            elif end_remarks == '07. CA Pending':
                # Item Code = RF0010 -> MS2045
                if 'RF0010' in item_code and isna(row.get('MS2045')):
                    return "MS # 2045 actual date not updated"
                
                # Item Code = NBN3-G -> MS1970
                elif 'NBN3-G' in item_code and isna(row.get('MS1970')):
                    return "MS # 1970 actual date not updated"
                
                # Item Code = RF0005 -> MS2066 AND MS5350
                elif 'RF0005' in item_code:
                    ms2066, ms5350 = row.get('MS2066'), row.get('MS5350')
                    if isna(ms2066) and isna(ms5350):
                        return "MS # 2066/5350 actual date not updated"
                    if not isna(ms2066) and isna(ms5350):
                        return "MS # 5350 actual date not updated"
                    if isna(ms2066) and not isna(ms5350):
                        return "MS # 2066 actual date not updated"
                
                # Region = SOUTH -> MS1555 AND MS2043 AND MS5350
                elif str(region).upper() == 'SOUTH':
                    ms1555, ms2043, ms5350 = row.get('MS1555'), row.get('MS2043'), row.get('MS5350')
                    if isna(ms1555) and isna(ms2043) and isna(ms5350):
                        return "MS # 1555/2043/5350 actual date not updated"
                    if not isna(ms1555) and isna(ms2043) and isna(ms5350):
                        return "MS # 2043/5350 actual date not updated"
                    if not isna(ms1555) and not isna(ms2043) and isna(ms5350):
                        return "MS # 5350 actual date not updated"
                    if isna(ms1555) and not isna(ms2043) and isna(ms5350):
                        return "MS # 1555/5350 actual date not updated"
                    if isna(ms1555) and not isna(ms2043) and not isna(ms5350):
                        return "MS # 1555 actual date not updated"
                    if isna(ms1555) and isna(ms2043) and not isna(ms5350):
                        return "MS # 1555/2043 actual date not updated"
                    if not isna(ms1555) and isna(ms2043) and not isna(ms5350):
                        return "MS # 2043 actual date not updated"
                
                # Default: MS1555 AND MS5175
                else:
                    ms1555, ms5175 = row.get('MS1555'), row.get('MS5175')
                    if isna(ms1555) and isna(ms5175):
                        return "MS # 1555/5175 actual date not updated"
                    if not isna(ms1555) and isna(ms5175):
                        return "MS # 5175 actual date not updated"
                    if isna(ms1555) and not isna(ms5175):
                        return "MS # 1555 actual date not updated"

        # ========================================================================
        # TMO CnI DIY: MS1970
        # ========================================================================
        elif subproj == 'TMO CnI DIY' and isna(row.get('MS1970')):
            return "MS # 1970 actual date not updated"

        # ========================================================================
        # Tiger Team DIY: MS1970
        # ========================================================================
        elif subproj == 'Tiger Team DIY' and isna(row.get('MS1970')):
            return "MS # 1970 actual date not updated"

        # ========================================================================
        # B41 AEHC Swap: MS2001
        # ========================================================================
        elif subproj == 'B41 AEHC Swap' and isna(row.get('MS2001')):
            return "MS # 2001 actual date not updated"

        # ========================================================================
        # Small Cell Node: MS1559 AND MS5350
        # ========================================================================
        elif subproj == 'Small Cell Node':
            ms1559, ms5350 = row.get('MS1559'), row.get('MS5350')
            if isna(ms1559) and isna(ms5350):
                return "MS # 1559/5350 actual date not updated"
            if not isna(ms1559) and isna(ms5350):
                return "MS # 5350 actual date not updated"
            if isna(ms1559) and not isna(ms5350):
                return "MS # 1559 actual date not updated"

        # ========================================================================
        # Anchor LTW Catalogue: MS1555
        # ========================================================================
        elif subproj == 'Anchor LTW Catalogue' and isna(row.get('MS1555')):
            return "MS # 1555 Actual date not updated"

        # ========================================================================
        # AHLOB Modernization - REMOVED: Now uses lookup table exclusively
        # ========================================================================
        # (AHLOB logic removed - it should match via the IA_CA Milestones.xlsx lookup)

        # ========================================================================
        # NPO EME: with RF0064
        # ========================================================================
        elif subproj == 'NPO EME' and 'RF0064' in item_code:
            # IA Pending: MS1970
            if end_remarks == '06. IA Pending' and isna(row.get('MS1970')):
                return "MS # 1970 actual date not updated"
            # CA Pending: MS3075 AND MS1970 AND MS5175
            elif end_remarks == '07. CA Pending':
                ms3075, ms1970, ms5175 = row.get('MS3075'), row.get('MS1970'), row.get('MS5175')
                if isna(ms3075) and isna(ms1970) and isna(ms5175):
                    return "MS # 3075/1970/5175 actual date not updated"
                if not isna(ms3075) and isna(ms1970) and isna(ms5175):
                    return "MS # 1970/5175 actual date not updated"
                if not isna(ms3075) and not isna(ms1970) and isna(ms5175):
                    return "MS # 5175 actual date not updated"
                if isna(ms3075) and not isna(ms1970) and isna(ms5175):
                    return "MS # 3075/5175 actual date not updated"
                if isna(ms3075) and not isna(ms1970) and not isna(ms5175):
                    return "MS # 3075 actual date not updated"
                if isna(ms3075) and isna(ms1970) and not isna(ms5175):
                    return "MS # 3075/1970 actual date not updated"
                if not isna(ms3075) and isna(ms1970) and not isna(ms5175):
                    return "MS # 1970 actual date not updated"

        return None


    # Apply to DataFrame
    df['Pending MS'] = df.apply(calc_pending_ms_with_lookup, axis=1)

    # Note: Early filtering already removed Problem Class "02 CAd, Closed and Invoiced" & "03 Closed"
    # This additional filter keeps items that have special conditions even if they appear closed
    print(f"  [OK] Calculated Pending MS")


    # IA Pending (Number)
    def calc_ia_pending_num(row):
        """
        Calculate IA Pending based on milestone mapping table.
        Returns 1 if conditions are met, 0 otherwise.
        """
        end_remarks = row.get('Change Management Remarks')
        subproj = row.get('Sub-Project')
        phase_type = row.get('Phase Type', '')
        item_code = str(row.get('Item Code', ''))
        crane_cr = row.get('Crane CR')

        # Only process if End Remarks is "06. IA Pending"
        if end_remarks != '06. IA Pending':
            return 0

        # -------------------------------------------------------------------------
        # LOOKUP TABLE (primary): resolves ABIO Project Type, Region, Item Code
        # Skip for Crane CRs — crane uses its own milestone override below
        # -------------------------------------------------------------------------
        if crane_cr != 'Crane CR' and ia_milestones_df is not None and not ia_milestones_df.empty:
            required_milestones = find_milestone_match(row, ia_milestones_df, 'IA')
            if required_milestones:
                return 1 if all(pd.notna(row.get(ms)) for ms in required_milestones) else 0

        # Helper function to check if item code contains any of the specified codes
        def has_item_code(codes_list):
            """Check if item_code contains any code from the list"""
            if pd.isna(item_code) or item_code.strip() == '':
                return False
            for code in codes_list:
                if code in item_code:
                    return True
            return False
        
        # Helper function to check if phase type is NOT a certain value
        def is_not_phase(phase_value):
            """Check if phase_type does NOT CONTAIN the specified value (case-insensitive)"""
            if pd.isna(phase_type):
                return True  # Treat NaN as "not matching" - does not contain the value
            # Check if phase_value substring is NOT in phase_type (case-insensitive)
            return phase_value.upper() not in str(phase_type).upper()
        
        # Crane item codes list
        crane_item_codes = ['MSC001', 'MSC002', 'MSC003', 'MSC004', 'MSC005', 'MSC006',
                           'VAR001', 'VAR002', 'VAR003', 'VAR004', 'VAR005', 'VAR006', 'ZZZ003']
        
        # -------------------------------------------------------------------------
        # SPECIAL CASE: If Crane CR = 'Crane CR', use "For Crane" milestone logic
        # -------------------------------------------------------------------------
        if crane_cr == 'Crane CR':
            # For Crane milestone requirements (from "For Crane" column)
            if subproj == 'NTM':
                return 1 if pd.notna(row.get('MS1555')) else 0
            elif subproj == 'Lead The Way':
                return 1 if pd.notna(row.get('MS1555')) else 0
            elif subproj == 'TMO Anchor':
                return 1 if pd.notna(row.get('MS1555')) else 0
            elif subproj == 'Small Cell Hub' and is_not_phase('Site Acquisition'):
                return 1 if pd.notna(row.get('MS1555')) else 0
            elif subproj == 'Small Cell Hub' and not is_not_phase('Site Acquisition'):
                # Site Acquisition phase
                return 1 if pd.notna(row.get('MS1504')) else 0
            elif subproj == 'General':
                return 1 if pd.notna(row.get('MS1899')) else 0
            elif subproj == 'TMO Anchor Ericsson Markets':
                return 1 if pd.notna(row.get('MS1555')) else 0
            elif subproj == 'ABIO Swap plus 5G Midband':
                return 1 if pd.notna(row.get('MS1555')) else 0
            elif subproj == 'TMO CnI DIY':
                return 1 if pd.notna(row.get('MS1970')) else 0
            elif subproj == 'Tiger Team DIY':
                return 1 if pd.notna(row.get('MS1970')) else 0
            elif subproj == 'B41 AEHC Swap':
                return 1 if pd.notna(row.get('MS2001')) else 0
            elif subproj == 'Small Cell Node':
                return 1 if pd.notna(row.get('MS1559')) else 0
            elif subproj == 'Anchor LTW Catalogue':
                return 1 if pd.notna(row.get('MS1555')) else 0
            elif subproj == 'AHLOB Modernization':
                # IA for crane: MS1555 AND MS15550 AND MS1557
                return 1 if (pd.notna(row.get('MS1555')) and pd.notna(row.get('MS15550')) and pd.notna(row.get('MS1557'))) else 0
            elif subproj == 'NPO EME':
                return 1 if pd.notna(row.get('MS1970')) else 0
            else:
                return 0
        
        # -------------------------------------------------------------------------
        # REGULAR IA PENDING LOGIC (Non-Crane)
        # -------------------------------------------------------------------------
        
        # NTM - with specific item codes
        if subproj == 'NTM' and has_item_code(crane_item_codes):
            # Check if Phase Type CONTAINS 'Civil' (case-insensitive, handles NaN)
            is_civil = (pd.notna(phase_type) and 'CIVIL' in str(phase_type).upper())
            if is_civil:
                # Civil: MS1551 AND MS1553
                return 1 if (pd.notna(row.get('MS1551')) and pd.notna(row.get('MS1553'))) else 0
            else:
                # Non-Civil: MS1555 AND MS15550 AND MS1557 (matches Pending MS logic)
                return 1 if (pd.notna(row.get('MS1555')) and pd.notna(row.get('MS15550')) and pd.notna(row.get('MS1557'))) else 0
        
        # NTM - without those specific item codes
        elif subproj == 'NTM':
            # Check if Phase Type CONTAINS 'Civil' (case-insensitive, handles NaN)
            is_civil = (pd.notna(phase_type) and 'CIVIL' in str(phase_type).upper())
            if is_civil:
                # Civil: MS1551 AND MS1553
                return 1 if (pd.notna(row.get('MS1551')) and pd.notna(row.get('MS1553'))) else 0
            else:
                # Non-Civil: MS1555 AND MS15550 AND MS1557
                return 1 if (pd.notna(row.get('MS1555')) and pd.notna(row.get('MS15550')) and pd.notna(row.get('MS1557'))) else 0
        
        # Lead The Way: MS1555
        elif subproj == 'Lead The Way':
            return 1 if pd.notna(row.get('MS1555')) else 0
        
        # TMO Anchor: MS1555
        elif subproj == 'TMO Anchor':
            return 1 if pd.notna(row.get('MS1555')) else 0
        
        # Small Cell Hub - Non-Site Acquisition: MS1555 AND MS4750
        elif subproj == 'Small Cell Hub' and is_not_phase('Site Acquisition'):
            return 1 if (pd.notna(row.get('MS1555')) and pd.notna(row.get('MS4750'))) else 0
        
        # Small Cell Hub - Site Acquisition: MS1504 AND MS3710
        elif subproj == 'Small Cell Hub' and not is_not_phase('Site Acquisition'):
            return 1 if (pd.notna(row.get('MS1504')) and pd.notna(row.get('MS3710'))) else 0
        
        # General: MS1899
        elif subproj == 'General':
            return 1 if pd.notna(row.get('MS1899')) else 0
        
        # TMO Anchor Ericsson Markets: MS1555
        elif subproj == 'TMO Anchor Ericsson Markets':
            return 1 if pd.notna(row.get('MS1555')) else 0
        
        # ABIO Swap plus 5G Midband: MS1555 AND MS15550 AND MS1557
        elif subproj == 'ABIO Swap plus 5G Midband':
            return 1 if (pd.notna(row.get('MS1555')) and pd.notna(row.get('MS15550')) and pd.notna(row.get('MS1557'))) else 0
        
        # TMO CnI DIY: MS1970
        elif subproj == 'TMO CnI DIY':
            return 1 if pd.notna(row.get('MS1970')) else 0
        
        # Tiger Team DIY: MS1970
        elif subproj == 'Tiger Team DIY':
            return 1 if pd.notna(row.get('MS1970')) else 0
        
        # B41 AEHC Swap: MS2001
        elif subproj == 'B41 AEHC Swap':
            return 1 if pd.notna(row.get('MS2001')) else 0
        
        # Small Cell Node: MS1559 AND MS5350
        elif subproj == 'Small Cell Node':
            return 1 if (pd.notna(row.get('MS1559')) and pd.notna(row.get('MS5350'))) else 0
        
        # Anchor LTW Catalogue: MS1555
        elif subproj == 'Anchor LTW Catalogue':
            return 1 if pd.notna(row.get('MS1555')) else 0
        
        # AHLOB Modernization: MS1555 AND MS15550 AND MS1557
        elif subproj == 'AHLOB Modernization':
            return 1 if (pd.notna(row.get('MS1555')) and pd.notna(row.get('MS15550')) and pd.notna(row.get('MS1557'))) else 0
        
        # NPO EME with RF0064: MS1970
        elif subproj == 'NPO EME' and 'RF0064' in item_code:
            return 1 if pd.notna(row.get('MS1970')) else 0
        
        else:
            return 0

    df['IA Pending (Number)'] = df.apply(calc_ia_pending_num, axis=1)

    # CA Pending (Number)
    def calc_ca_pending_num(row):
        """
        Calculate CA Pending based on milestone mapping table.
        Returns 1 if conditions are met, 0 otherwise.
        """
        end_remarks = row.get('Change Management Remarks')
        subproj = row.get('Sub-Project')
        phase_type = row.get('Phase Type', '')
        item_code = str(row.get('Item Code', ''))
        region = row.get('Region', '')

        # Only process if End Remarks is "07. CA Pending"
        if end_remarks != '07. CA Pending':
            return 0

        # -------------------------------------------------------------------------
        # LOOKUP TABLE (primary): resolves ABIO Project Type, Region, Item Code
        # -------------------------------------------------------------------------
        if ca_milestones_df is not None and not ca_milestones_df.empty:
            required_milestones = find_milestone_match(row, ca_milestones_df, 'CA')
            if required_milestones:
                return 1 if all(pd.notna(row.get(ms)) for ms in required_milestones) else 0

        # Helper function to check if phase type is NOT a certain value
        def is_not_phase(phase_value):
            """Check if phase_type does NOT CONTAIN the specified value (case-insensitive)"""
            if pd.isna(phase_type):
                return True  # Treat NaN as "not matching" - does not contain the value
            # Check if phase_value substring is NOT in phase_type (case-insensitive)
            return phase_value.upper() not in str(phase_type).upper()

        # Helper function to check if region is NOT a certain value
        def is_not_region(region_value):
            """Check if region is NOT the specified value"""
            if pd.isna(region):
                return True  # Treat NaN as "not matching"
            return str(region).upper() != str(region_value).upper()

        # -------------------------------------------------------------------------
        # CA PENDING LOGIC (hardcoded fallback when no lookup match)
        # -------------------------------------------------------------------------
        
        # NTM - Check Phase Type with case-insensitive comparison
        if subproj == 'NTM':
            # Check if Phase Type CONTAINS 'Civil' (case-insensitive, handles NaN)
            is_civil = (pd.notna(phase_type) and 'CIVIL' in str(phase_type).upper())
            if is_civil:
                # Civil: MS1551 AND MS4750
                return 1 if (pd.notna(row.get('MS1551')) and pd.notna(row.get('MS4750'))) else 0
            else:
                # Non-Civil: MS1555 AND MS5175
                return 1 if (pd.notna(row.get('MS1555')) and pd.notna(row.get('MS5175'))) else 0
        
        # Lead The Way: MS1555
        elif subproj == 'Lead The Way':
            return 1 if pd.notna(row.get('MS1555')) else 0
        
        # TMO Anchor: MS1555
        elif subproj == 'TMO Anchor':
            return 1 if pd.notna(row.get('MS1555')) else 0
        
        # Small Cell Hub - Non-Site Acquisition: MS1555 AND MS4750
        elif subproj == 'Small Cell Hub' and is_not_phase('Site Acquisition'):
            return 1 if (pd.notna(row.get('MS1555')) and pd.notna(row.get('MS4750'))) else 0
        
        # Small Cell Hub - Site Acquisition: MS1504 AND MS3710
        elif subproj == 'Small Cell Hub' and not is_not_phase('Site Acquisition'):
            return 1 if (pd.notna(row.get('MS1504')) and pd.notna(row.get('MS3710'))) else 0
        
        # General: MS1899
        elif subproj == 'General':
            return 1 if pd.notna(row.get('MS1899')) else 0
        
        # TMO Anchor Ericsson Markets: MS1555
        elif subproj == 'TMO Anchor Ericsson Markets':
            return 1 if pd.notna(row.get('MS1555')) else 0
        
        # ABIO Swap plus 5G Midband - Check Item Code first (most specific)
        elif subproj == 'ABIO Swap plus 5G Midband':
            # Priority 1: Item Code = RF0010 -> MS2045
            if 'RF0010' in item_code:
                return 1 if pd.notna(row.get('MS2045')) else 0
            
            # Priority 2: Item Code = NBN3-G -> MS1970
            elif 'NBN3-G' in item_code:
                return 1 if pd.notna(row.get('MS1970')) else 0
            
            # Priority 3: Item Code = RF0005 -> MS2066 AND MS5350
            elif 'RF0005' in item_code:
                return 1 if (pd.notna(row.get('MS2066')) and pd.notna(row.get('MS5350'))) else 0
            
            # Priority 4: Region = SOUTH -> MS1555 AND MS2043 AND MS5350
            elif str(region).upper() == 'SOUTH':
                return 1 if (pd.notna(row.get('MS1555')) and pd.notna(row.get('MS2043')) and pd.notna(row.get('MS5350'))) else 0
            
            # Priority 5: Region <> SOUTH (fallback) -> MS1555 AND MS5175
            else:
                return 1 if (pd.notna(row.get('MS1555')) and pd.notna(row.get('MS5175'))) else 0
        
        # TMO CnI DIY: MS1970
        elif subproj == 'TMO CnI DIY':
            return 1 if pd.notna(row.get('MS1970')) else 0
        
        # Tiger Team DIY: MS1970
        elif subproj == 'Tiger Team DIY':
            return 1 if pd.notna(row.get('MS1970')) else 0
        
        # B41 AEHC Swap: MS2001
        elif subproj == 'B41 AEHC Swap':
            return 1 if pd.notna(row.get('MS2001')) else 0
        
        # Small Cell Node: MS1559 AND MS5350
        elif subproj == 'Small Cell Node':
            return 1 if (pd.notna(row.get('MS1559')) and pd.notna(row.get('MS5350'))) else 0
        
        # Anchor LTW Catalogue: MS1555
        elif subproj == 'Anchor LTW Catalogue':
            return 1 if pd.notna(row.get('MS1555')) else 0
        
        # AHLOB Modernization: MS1555 AND MS1557
        elif subproj == 'AHLOB Modernization':
            return 1 if (pd.notna(row.get('MS1555')) and pd.notna(row.get('MS1557'))) else 0
        
        # NPO EME with RF0064: MS3075 AND MS1970 AND MS5175
        elif subproj == 'NPO EME' and 'RF0064' in item_code:
            return 1 if (pd.notna(row.get('MS3075')) and pd.notna(row.get('MS1970')) and pd.notna(row.get('MS5175'))) else 0
        
        else:
            return 0

    df['CA Pending (Number)'] = df.apply(calc_ca_pending_num, axis=1)

    # Item code for lift
    # Crane lift type
    def calc_crane_lift_type(row):
        crane_cr = row.get('Crane CR')
        end_remarks = row.get('Change Management Remarks')
        item_code_for_lift = row.get('Item code for lift')
        cx_complete_per_project = row.get('CX Complete as per Project')
        customer_po = str(row.get('Customer PO', ''))
        cr_category = str(row.get('CR Category', ''))
        item_code = str(row.get('Item Code', ''))
        
        # Check for valid CPO coverage (not blank, not RO risk order)
        has_valid_cpo = (pd.notna(row.get('Customer PO')) and 
                        customer_po not in ['Blank', '', 'None'] and 
                        customer_po[:2] != 'RO' if len(customer_po) >= 2 else True)
        
        # SIMPLE RULE: Only show Invoice Pending if:
        # 1. EST item code (estimated costs need invoice), OR
        # 2. CR Category contains "quote" (quote-based needs invoice)
        # Otherwise, NO Invoice Pending (VAR with invoice, MSC closed items, etc.)
        
        has_est_code = any(est in item_code for est in ['EST01', 'EST02', 'EST03', 'EST04'])
        needs_invoice = has_est_code or 'quote' in cr_category.lower()
        
        if not needs_invoice:
            return None  # No invoice pending for VAR invoice-based, closed items, etc.
        
        # Special case: Scaffolding with CX Complete and IA Pending
        if (item_code_for_lift == 'Scaffolding' 
            and pd.notna(cx_complete_per_project)
            and end_remarks == '06. IA Pending'
            and has_valid_cpo):
            return 'Final Scaffolding Invoice Pending'
        
        # Crane-related work that needs invoice
        # Requirements: CX Complete as per Project has date, IA Pending, valid CPO, Crane CR flag
        if (crane_cr == 'Crane CR' 
            and pd.notna(cx_complete_per_project)
            and end_remarks == '06. IA Pending'
            and (has_valid_cpo or has_est_code)):
            if item_code_for_lift == 'Crane':
                return 'Final Crane Invoice Pending'
            elif item_code_for_lift == 'Lift':
                return 'Final Lift Invoice Pending'
            elif item_code_for_lift == 'Crane/ Lift':
                return 'Final Crane/ Lift Invoice Pending'
            elif item_code_for_lift == 'Scaffolding':
                return 'Final Scaffolding Invoice Pending'
            elif item_code_for_lift == 'Permit':
                return 'Final Permit Invoice Pending'
            elif item_code_for_lift == 'Traffic Control':
                return 'Final Traffic Control Invoice Pending'
        return None

    df['Crane lift type'] = df.apply(calc_crane_lift_type, axis=1)

    print(f"  [OK] Calculated End Remarks and related fields")

    # ============================================================================
    # PM ASSIGNMENT LOGIC
    # ============================================================================

    print("\n[6/9] Calculating PM Assignment (this may take a while)...")

    # Prepare Item Code mapping
    if 'item_mapping' in data:
        item_mapping = data['item_mapping'].copy()
        item_mapping['Item Code'] = item_mapping['Item Code'].apply(lambda x: to_upper_trim(strip_angles(x)))
        item_mapping['Phase Type'] = item_mapping['Phase Type'].apply(lambda x: to_upper_trim(strip_angles(x)))
    else:
        item_mapping = pd.DataFrame(columns=['Item Code', 'Phase Type'])

    # Prepare Phase Category mapping
    if 'phase_category' in data:
        phase_category = data['phase_category'].copy()
        phase_category['Phase Type'] = phase_category['Phase Type'].apply(lambda x: to_upper_trim(strip_angles(x)))
        phase_category['Category'] = phase_category['Category'].apply(to_upper_trim)
        
        def split_categories(cat):
            if pd.isna(cat):
                return []
            return [c.strip() for c in str(cat).split(',')]
        
        phase_category['CategoryList'] = phase_category['Category'].apply(split_categories)
    else:
        phase_category = pd.DataFrame(columns=['Phase Type', 'Category', 'CategoryList'])

    # Lookup phase from category
    def phase_lookup(input_text):
        if pd.isna(input_text):
            return None
        
        txt = to_upper_trim(input_text)
        if txt is None:
            return None
        
        for _, row in phase_category.iterrows():
            for cat in row['CategoryList']:
                if cat and cat in txt:
                    return row['Phase Type']
        
        return txt

    # Prepare market contacts
    if 'market_contacts' in data:
        contacts = data['market_contacts'].copy()
        contacts['Market'] = contacts['Market'].apply(lambda x: to_upper_trim(x))
        contacts['Sub-Project'] = contacts['Sub-Project'].apply(lambda x: to_upper_trim(x) if pd.notna(x) else None)
        contacts['Phase Type'] = contacts['Phase Type'].apply(lambda x: phase_lookup(to_upper_trim(x)) if pd.notna(x) else None)
        contacts['Item Codes'] = contacts['Item Codes'].apply(lambda x: str(x).strip() if pd.notna(x) else None)
        contacts['Quote Type'] = contacts['Quote Type'].apply(
            lambda x: to_upper_trim(x) if pd.notna(x) and str(x).strip() else None
        ) if 'Quote Type' in contacts.columns else None

        # Parse project rules
        def parse_project_rule(sub_project_text):
            if pd.isna(sub_project_text) or sub_project_text == '':
                return {'IsExclusion': False, 'ProjectList': []}
            is_exclusion = sub_project_text.startswith('<>')
            cleaned = sub_project_text[2:] if is_exclusion else sub_project_text
            project_list = [to_upper_trim(p.strip()) for p in cleaned.split(',') if p.strip()]
            return {'IsExclusion': is_exclusion, 'ProjectList': project_list}
        
        contacts['ProjectRule'] = contacts['Sub-Project'].apply(parse_project_rule)
        
        # Parse item codes
        def parse_item_codes(item_codes_text):
            if pd.isna(item_codes_text) or str(item_codes_text).strip() == '':
                return [None]
            return [to_upper_trim(code) for code in str(item_codes_text).split(',')]
        
        contacts['ItemCodeList'] = contacts['Item Codes'].apply(parse_item_codes)
        contacts_expanded = contacts.explode('ItemCodeList').reset_index(drop=True)
        
        contacts_strict = contacts_expanded[
            contacts_expanded['ItemCodeList'].notna() & contacts_expanded['Phase Type'].notna()
        ].copy()
        
        contacts_phase_only = contacts_expanded[
            contacts_expanded['ItemCodeList'].isna() & contacts_expanded['Phase Type'].notna()
        ].copy()
        
        contacts_project_only = contacts_expanded[
            contacts_expanded['Phase Type'].isna()
        ].copy()

        # --- Clean up Assigned PMs in contact tables ---
        import re
        def clean_pm_name(name):
            if pd.isna(name):
                return None
            name = str(name)
            
            # Special case: Convert "Ray (Allen Yates)" to "Ray Yates"
            if "Ray" in name and "Allen Yates" in name:
                return "Ray Yates"
            
            name = re.sub(r"\(.*?\)", "", name)
            name = re.sub(r"-\s*BackUp", "", name, flags=re.IGNORECASE)
            name = re.sub(r"-\s*Backup", "", name, flags=re.IGNORECASE)
            name = " ".join(name.split())
            name = name.strip(" -")
            return name

        for df_contacts in [contacts_strict, contacts_phase_only, contacts_project_only]:
            if not df_contacts.empty and 'Assigned PM' in df_contacts.columns:
                df_contacts['Assigned PM'] = df_contacts['Assigned PM'].apply(clean_pm_name)

    else:
        contacts_strict = pd.DataFrame()
        contacts_phase_only = pd.DataFrame()
        contacts_project_only = pd.DataFrame()

    # Normalize main dataframe keys
    df['Key_Market'] = df['Market'].apply(lambda x: to_upper_trim(strip_angles(x)))
    df['Key_SubProject'] = df['Sub-Project'].apply(lambda x: to_upper_trim(strip_angles(x)))
    df['Key_Item'] = df['Item Code'].apply(lambda x: to_upper_trim(strip_angles(x)))
    df['Key_Phase'] = df['Phase Type'].apply(lambda x: to_upper_trim(strip_angles(x)))

    # Merge with item mapping
    df = df.merge(
        item_mapping.rename(columns={'Item Code': 'Key_Item', 'Phase Type': 'Mapped Phase Type'}),
        on='Key_Item',
        how='left'
    )

    # Resolve phase type
    def resolve_phase_type(row):
        mapped = to_upper_trim(row.get('Mapped Phase Type'))
        result = phase_lookup(mapped) if mapped else None
        if result:
            return to_upper_trim(result)
        return phase_lookup(to_upper_trim(row.get('Key_Phase')))

    df['Resolved Phase Type'] = df.apply(resolve_phase_type, axis=1)

    # Project rule match
    def project_matches_rule(project, rule):
        if not rule['ProjectList']:
            return not rule['IsExclusion']
        if rule['IsExclusion']:
            return project not in rule['ProjectList']
        else:
            return project in rule['ProjectList']

    # Find PMs — returns (pm, pds) tuple so both columns are resolved in one pass
    def find_pms(row):
        market = row['Key_Market']
        subproject = row['Key_SubProject']
        phase = row['Resolved Phase Type']
        item = row['Key_Item']
        cr_quote_type = to_upper_trim(row.get('Quote Type'))

        def quote_type_matches(contact_row):
            """If the contact row has a Quote Type, the CR's Quote Type must match it."""
            contact_qt = contact_row.get('Quote Type')
            if contact_qt is None or pd.isna(contact_qt):
                return True  # No restriction on this contact row
            return to_upper_trim(contact_qt) == cr_quote_type

        def extract(match):
            pm = match.get('Assigned PM')
            pds = match.get('PDs')
            int_pm = match.get('Integration PM', '')
            pm_val = str(pm).strip() if pd.notna(pm) and str(pm).strip() != '' else None
            pds_val = str(pds).strip() if pd.notna(pds) and str(pds).strip() != '' else None
            int_pm_val = str(int_pm).strip() if pd.notna(int_pm) and str(int_pm).strip() != '' else ''
            return pm_val, pds_val, int_pm_val

        if not contacts_strict.empty:
            strict_matches = contacts_strict[
                (contacts_strict['Market'] == market) &
                (contacts_strict['Phase Type'] == phase) &
                (contacts_strict['ItemCodeList'] == item)
            ]
            strict_matches = strict_matches[
                strict_matches['ProjectRule'].apply(lambda rule: project_matches_rule(subproject, rule))
            ]
            if not strict_matches.empty:
                for _, match in strict_matches.iterrows():
                    if not quote_type_matches(match):
                        continue
                    pm_val, pds_val, int_pm_val = extract(match)
                    if pm_val:
                        return pm_val, pds_val, int_pm_val

        if not contacts_phase_only.empty:
            phase_matches = contacts_phase_only[
                (contacts_phase_only['Market'] == market) &
                (contacts_phase_only['Phase Type'] == phase)
            ]
            phase_matches = phase_matches[
                phase_matches['ProjectRule'].apply(lambda rule: project_matches_rule(subproject, rule))
            ]
            if not phase_matches.empty:
                for _, match in phase_matches.iterrows():
                    if not quote_type_matches(match):
                        continue
                    pm_val, pds_val, int_pm_val = extract(match)
                    if pm_val:
                        return pm_val, pds_val, int_pm_val

        if not contacts_project_only.empty:
            project_matches = contacts_project_only[
                (contacts_project_only['Market'] == market) |
                (contacts_project_only['Market'].isna()) |
                (contacts_project_only['Market'] == '')
            ]
            project_matches = project_matches[
                project_matches['ProjectRule'].apply(lambda rule: project_matches_rule(subproject, rule))
            ]
            if not project_matches.empty:
                for _, match in project_matches.iterrows():
                    if not quote_type_matches(match):
                        continue
                    pm_val, pds_val, int_pm_val = extract(match)
                    if pm_val:
                        return pm_val, pds_val, int_pm_val

        return None, None, ''

    # Apply PM and Director assignment in one pass
    _pm_dir = pd.DataFrame(df.apply(find_pms, axis=1).tolist(), index=df.index, columns=['_pm', '_pds', '_integration_pm'])

    df['PM Assignment'] = _pm_dir['_pm']
    df['PM Assignment'] = df['PM Assignment'].apply(clean_pm_name)

    # Overwrite Director Assignment from perm contacts; fall back to source value if no match
    existing_director = df['Director Assignment'] if 'Director Assignment' in df.columns else pd.Series(None, index=df.index)
    df['Director Assignment'] = _pm_dir['_pds'].where(_pm_dir['_pds'].notna(), existing_director)

    print(f"  [OK] PM Assignment complete")
    print(f"  [OK] Director Assignment updated from perm contacts ({_pm_dir['_pds'].notna().sum()} matched, {_pm_dir['_pds'].isna().sum()} fallback to source)")

    # ============================================================================
    # MERGE S2Q MASTER DATA AND IA/CA MILESTONES
    # ============================================================================
    
    print("\n[6.5/9] Refreshing Excel data sources...")
    
    # Refresh ALL Excel files in single session (robust approach - eliminates race conditions)
    excel_results = refresh_all_excel_files()
    
    # Extract S2Q Master data
    df_s2q = None
    if excel_results.get('S2Q Master.xlsx', {}).get('success'):
        df_s2q = excel_results['S2Q Master.xlsx']['data']
    else:
        error = excel_results.get('S2Q Master.xlsx', {}).get('error', 'Unknown error')
        print(f"\n  [WARNING] S2Q Master data not available: {error}")
    
    # Refresh and load IA/CA Milestone lookup tables
    print("\n[6.6/9] Verifying IA/CA Milestone lookup refresh...")
    
    # Check if IA_CA Milestones was refreshed successfully
    ia_ca_refreshed = excel_results.get('IA_CA Milestones.xlsx', {}).get('refreshed', False)
    if ia_ca_refreshed:
        print(f"  [OK] IA_CA Milestones.xlsx was refreshed successfully")
    else:
        error = excel_results.get('IA_CA Milestones.xlsx', {}).get('error', 'Unknown error')
        print(f"  [WARNING] IA_CA Milestones refresh failed: {error}")
        print(f"  -> Will attempt to use existing data")
    
    # Note: IA/CA milestone tables were already loaded earlier before Pending MS calculation
    
    if df_s2q is not None and not df_s2q.empty:
        # Create join key in main dataframe
        df['_s2q_join_key'] = df['Equote No'].astype(str).str.strip()
        
        # Clean join key in S2Q dataflow
        df_s2q['_s2q_join_key'] = df_s2q['_s2q_join_key'].astype(str).str.strip()
        
        # Count matches before merge
        before_merge = len(df)
        matching_keys = df['_s2q_join_key'].isin(df_s2q['_s2q_join_key']).sum()
        
        # Left merge to keep all master records
        df = df.merge(
            df_s2q[['_s2q_join_key', 'Submitted Date', 'Final Status', 'Root Cause']],
            on='_s2q_join_key',
            how='left'
        )
        
        # Drop the temporary join key
        df = df.drop(columns=['_s2q_join_key'])
        
        # Reorder columns to place S2Q columns after FK
        cols = df.columns.tolist()
        
        # Find FK column position
        if 'FK' in cols:
            fk_index = cols.index('FK')
            
            # Remove S2Q columns from current position
            s2q_cols = ['Submitted Date', 'Final Status', 'Root Cause']
            remaining_cols = [col for col in cols if col not in s2q_cols]
            
            # Insert S2Q columns after FK
            new_cols = remaining_cols[:fk_index + 1] + s2q_cols + remaining_cols[fk_index + 1:]
            df = df[new_cols]
        
        print(f"  [OK] S2Q Master merge complete:")
        print(f"    - {matching_keys:,} records matched")
        print(f"    - Added columns: Submitted Date, Final Status, Root Cause")
    else:
        print(f"  [WARNING] Warning: S2Q Master data not available, continuing without it")
        # Add empty columns so script doesn't break
        df['Submitted Date'] = None
        df['Final Status'] = None
        df['Root Cause'] = None
    
    # Rename S2Q columns to add [S2Q] prefix for clarity in final output
    df = df.rename(columns={
        'Submitted Date': '[S2Q]Submitted Date',
        'Final Status': '[S2Q]Final Status'
    })
    print(f"  [OK] Renamed S2Q columns with [S2Q] prefix")


    # ============================================================================
    # CR STATUS FOR SLIDES
    # ============================================================================

    print("\n[7/9] Calculating CR Status for Slides...")

    def calc_cr_status_for_slides(row):
        end_remarks = row.get('Change Management Remarks')
        quote_status = row.get('Quote Status')
        crane_lift_type = row.get('Crane lift type')
        ia_pending = row.get('IA Pending (Number)', 0)
        ca_pending = row.get('CA Pending (Number)', 0)
        pending_ms = row.get('Pending MS')
        ref_supplier = row.get('Ref Supplier')
        supplier_status = row.get('Supplier Status')
    
        # Closed/Rejected/Review statuses (unchanged)
        if end_remarks == '10. Closed':
            return None
        if end_remarks == '08. TMO cancelled CPO line(s)':
            return 'TMO cancelled CPO line(s)'
        if end_remarks == '09. CR in Rejected Status':
            return 'CR in Rejected Status'
        if end_remarks == '01. CR in PM Review':
            return 'CR in PM Review'
        if end_remarks == '00. CR in CM Review':
            return 'CR in CM Review'
        if quote_status == 'PD Review':
            return 'CR in PD Review'
        if quote_status == 'National PD Review':
            return 'CR in National PD Review'
        if quote_status == 'Lead CDM Review':
            return 'CR in Lead CDM Review'
    
        # CPO/SO/SPO Pending (unchanged)
        if end_remarks == '03. CPO Pending' and crane_lift_type == 'Final Crane Invoice Pending':
            return 'CPO Pending and Final Crane Invoice Pending'
        if end_remarks == '03. CPO Pending' and crane_lift_type == 'Final Lift Invoice Pending':
            return 'CPO Pending and Final Lift Invoice Pending'
        if end_remarks == '03. CPO Pending' and crane_lift_type == 'Final Scaffolding Invoice Pending':
            return 'CPO Pending and Final Scaffolding Invoice Pending'
        if end_remarks == '03. CPO Pending' and crane_lift_type == 'Final Permit Invoice Pending':
            return 'CPO Pending and Final Permit Invoice Pending'
        if end_remarks == '03. CPO Pending' and crane_lift_type == 'Final Traffic Control Invoice Pending':
            return 'CPO Pending and Final Traffic Control Invoice Pending'
        if end_remarks == 'TMO to modify CPO line with the True down value':
            return 'TMO to modify CPO line with the True down value'
        if end_remarks == '03. CPO Pending':
            return 'CPO Pending'
        if end_remarks == '04. SO Pending':
            return 'SO Pending'
        if end_remarks == '05. SPO Pending' and row.get('Quote Type') == 'Sellable':
            return 'SPO Pending'
        if end_remarks == '05. SPO Pending':
            return 'SPO Pending.'
    
        # Crane/Lift/Scaffolding invoices — Final (invoice ready)
        if crane_lift_type == 'Final Crane Invoice Pending':
            return 'Final Crane Invoice Pending'
        if crane_lift_type == 'Final Lift Invoice Pending':
            return 'Final Lift Invoice Pending'
        if crane_lift_type == 'Final Scaffolding Invoice Pending':
            return 'Final Scaffolding Invoice Pending'
        if crane_lift_type == 'Final Crane/ Lift Invoice Pending':
            return 'Final Crane/ Lift Invoice Pending'
        if crane_lift_type == 'Final Permit Invoice Pending':
            return 'Final Permit Invoice Pending'
        if crane_lift_type == 'Final Traffic Control Invoice Pending':
            return 'Final Traffic Control Invoice Pending'

        # Crane estimate lines — crane type is set but not yet a final invoice
        if pd.notna(crane_lift_type) and str(crane_lift_type).strip():
            return 'Crane Invoice Needed'
    
        # ========================================================================
        # MILESTONE MESSAGES FIRST - Show specific milestone requirements
        # ========================================================================
        # CRITICAL: Check pending_ms FIRST to show specific milestone messages
        # This ensures milestone requirements are shown even if vendor is on hold
        if pd.notna(pending_ms):
            return pending_ms
    
        # ========================================================================
        # THEN check supplier on hold (only if milestones are complete)
        # ========================================================================
        # Only show "on hold" status when milestones are already satisfied
        # IMPORTANT: Only show supplier name for IA Pending, NOT for CA Pending
    
        if supplier_status == 'On Hold' and pd.notna(ref_supplier):
            # Supplier is on hold - show specific status based on End Remarks
            if end_remarks == '06. IA Pending':
                # ONLY for IA Pending - show supplier name
                return f"{ref_supplier} on Hold - IA Pending"
            elif end_remarks == '07. CA Pending':
                # For CA Pending - do NOT show supplier name, just show generic message
                # Fall through to normal CA pending logic below
                pass
            elif end_remarks == '03. CPO Pending':
                return f"{ref_supplier} on Hold - CPO Pending"
            else:
                # Supplier on hold but no specific status (for IA or CPO only)
                if end_remarks in ['06. IA Pending', '03. CPO Pending']:
                    return f"{ref_supplier} on Hold"
    
        # ========================================================================
        # FINALLY check generic ia_pending/ca_pending (if no milestones needed and vendor not on hold)
        # ========================================================================
    
        if ia_pending == 1:
            return 'CDE will Review and Trigger IA'
        if ca_pending == 1:
            return 'CDE will verify and Trigger CA'
    
        # Default fallback
        return 'Check'

    df['CR Status_Current'] = df.apply(calc_cr_status_for_slides, axis=1)

    print(f"  [OK] CR Status_Current complete")

    # ============================================================================
    # PM ASSIGNMENT OVERRIDES — non-PM responsible parties
    # Applied after CR Status so we can inspect the resolved status value.
    # These sentinel labels let the bi-weekly Power Query identify and keep
    # items that should never be filtered out due to missing PM dates.
    # ============================================================================
    def override_pm_for_non_pm_items(row):
        cr_status = str(row.get('CR Status_Current', ''))
        current_pm = row.get('PM Assignment')

        # CDE-owned: CM Review, any CDE status, SPO Pending (with trailing period)
        if 'CDE' in cr_status or cr_status == 'CR in CM Review' or cr_status == 'SPO Pending.':
            return 'Change Management'
        # CPO Tiger Team: SO Pending, SPO Pending (no trailing period)
        if cr_status in ('SO Pending', 'SPO Pending'):
            return 'CPO Tiger Team'
        # Procurement: any on-hold vendor status
        if 'on Hold' in cr_status:
            return 'Procurement'

        return current_pm

    df['PM Assignment'] = df.apply(override_pm_for_non_pm_items, axis=1)

    cde_count  = (df['PM Assignment'] == 'Change Management').sum()
    tt_count   = (df['PM Assignment'] == 'CPO Tiger Team').sum()
    proc_count = (df['PM Assignment'] == 'Procurement').sum()
    print(f"  [OK] PM Assignment overrides: {cde_count} Change Management, {tt_count} CPO Tiger Team, {proc_count} Procurement")

    # ============================================================================
    # INTEGRATION PM ASSIGNMENT
    # ============================================================================
    # If a row's Item Description contains any integration keyword AND the matched
    # perm contacts row has an Integration PM populated, assign ONLY that Integration PM.
    # Integration PM never combines with regular PMs.
    print("\n  -> Applying Integration PM assignment...")
    _integration_applied = 0

    if INTEGRATION_KEYWORDS_FILE and os.path.exists(INTEGRATION_KEYWORDS_FILE):
        try:
            _kw_df = pd.read_excel(INTEGRATION_KEYWORDS_FILE)
            _kw_col = _kw_df.columns[0]
            _integration_keywords = [
                str(k).strip().lower() for k in _kw_df[_kw_col].dropna()
                if str(k).strip()
            ]
            print(f"  [OK] Loaded {len(_integration_keywords)} integration keywords from {os.path.basename(INTEGRATION_KEYWORDS_FILE)}")

            # _integration_pm comes directly from the same matched perm contacts row
            # that resolved PM Assignment — so it's guaranteed to be from the right row.
            # Override PM Assignment ONLY when:
            #   1. The matched row has Integration PM populated
            #   2. Item Description contains a keyword
            # Otherwise normal PM Assignment is returned untouched.
            _int_pm_series = _pm_dir['_integration_pm'].fillna('')

            def _apply_integration_pm(row):
                int_pm = _int_pm_series.loc[row.name]
                if not int_pm or int_pm.lower() == 'nan':
                    return row['PM Assignment']
                desc = str(row.get('Item Description', '') or '').lower()
                if desc and any(kw in desc for kw in _integration_keywords):
                    return int_pm
                return row['PM Assignment']

            df['PM Assignment'] = df.apply(_apply_integration_pm, axis=1)
            _integration_applied = (_pm_dir['_integration_pm'] != '').sum()
            print(f"  [OK] Integration PM applied to {_integration_applied} row(s) with keyword match")

        except Exception as e:
            print(f"  [WARNING] Could not apply Integration PM assignment: {e}")
    else:
        print(f"  [WARNING] Integration keywords file not found — skipping Integration PM assignment")

    # ============================================================================
    # ACTION OWNER
    # ============================================================================

    print("\n[8/9] Calculating Action Owner...")

    def calc_action_owner(row):
        end_remarks = row.get('Change Management Remarks')
        cr_status = row.get('CR Status_Current', '')
        
        if end_remarks == '10. Closed':
            return None
        if cr_status == 'CPO Pending':
            return 'ACCOUNT MANAGER/ TMO'
        if 'on Hold' in cr_status:
            return 'Procurement'
        if cr_status == 'CR in Rejected Status':
            return 'Supplier and PM'
        if cr_status == 'CR in PD Review':
            return 'PD'
        if cr_status == 'CR in CM Review':
            return 'CDE'
        if 'CDE' in cr_status:
            return 'CDE'
        if cr_status == 'SPO Pending.':
            return 'CDE'
        if cr_status == 'CR in PM Review':
            return 'PM'
        if cr_status == 'TMO cancelled CPO line(s)':
            return 'PM'
        if cr_status == 'TMO to modify CPO line with the True down value':
            return 'PM'
        if cr_status == 'CR in National PD Review':
            return 'National PD'
        if cr_status == 'CR in Lead CDM Review':
            return 'Lead CDM'
        if cr_status == 'SO Pending':
            return 'CPO Tiger Team'
        if cr_status == 'SPO Pending':
            return 'CPO Tiger Team'
        if 'MS #' in cr_status:
            return 'PM- MS Actualization'
        if 'CPO Pending and Final' in cr_status:
            return 'ACCOUNT MANAGER/ TMO and PM'
        if 'Final' in cr_status:
            return 'PM'
        return 'PM'

    df['Action Owner'] = df.apply(calc_action_owner, axis=1)

    print(f"  [OK] Action Owner complete")

    # ============================================================================
    # NOTE REQUIRED
    # ============================================================================

    print("\n[9/9] Calculating Note Required...")

    # Add Today's Date and reference date calculations
    df['Today\'s Date'] = pd.to_datetime('today').date()

    # Convert date columns to datetime
    date_cols = ['Quote Submitted Date', 'Appealed Date', 'CM Approved', 'PM Approved', 'MS1555', 'Customer PO Received']
    for col in date_cols:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors='coerce')

    # Calculate reference days
    today_dt = pd.to_datetime(df['Today\'s Date'])
    df['Ref-1'] = (today_dt - pd.to_datetime(df['Quote Submitted Date'])).dt.days
    df['Ref-2'] = (today_dt - pd.to_datetime(df['Appealed Date'])).dt.days
    df['Ref-3'] = (today_dt - pd.to_datetime(df['CM Approved'])).dt.days
    df['Ref-4'] = (today_dt - pd.to_datetime(df['PM Approved'])).dt.days
    df['Ref-5'] = (today_dt - pd.to_datetime(df['MS1555'])).dt.days
    df['Ref-6'] = (today_dt - pd.to_datetime(df['Customer PO Received'])).dt.days

    # ============================================================================
    # FORMAT ALL DATE COLUMNS TO SHORT DATE (MM/DD/YYYY)
    # ============================================================================

    print("  -> Formatting date columns to short date (MM/DD/YYYY)...")

    all_date_columns = [
        # === Base date columns ===
        'Quote Submitted Date', 'CM Approved', 'PM Approved', 'PD Approved', 'Final Approval',
        'Rejected Date', 'Appealed Date', 'eQuote Last Requested', 'Raised Date',
        'RO applied date', 'RO released date', 'Customer PO Received',
        '[SW]Contract Creation Date', 'SO Created SOG#1', 'CPO Received Date SOG#1',
        'Cust Acceptance MS#10', 'BBR Date MS#10', 'Invoice Date MS 10',
        'SO Created SOG#2', 'CPO Received Date SOG#2', 'Cust Acceptance MS#20',
        'BBR Date MS#20', 'Invoice Date MS 20', 'SPO Date MS#10', 'Int Acceptance MS#10',
        'GR Date MS#10', 'SPO Date MS#20', 'Int Acceptance MS#20', 'GR Date MS#20',
        'CPO Cancellation Date', 'Cx Start Date', 'Cx Start Fcst', 'CX Complete as per Project', 'MS1403', 'MS1504', 'MS1550', 'MS1551',
        'MS1553', 'MS1555', 'MS1557', 'MS1559', 'MS1899', 'MS1970', 'MS2001', 'MS2043',
        'MS2063', 'MS2400', 'MS3710', 'MS4750', 'MS5175', 'MS5350', 'MS15550', 'MS1549',
        "Today's Date", 'Last_Run_Date', 'Next_Check_Date',

        # === Explicit Magenta milestone date columns ===
        'Magenta MS # 1403 Date', 'Magenta MS # 1504 Date', 'Magenta MS # 1550 Date',
        'Magenta MS # 1551 Date', 'Magenta MS # 1553 Date', 'Magenta MS # 1555 Date',
        'Magenta MS # 1557 Date', 'Magenta MS # 1559 Date', 'Magenta MS # 1970 Date',
        'Magenta MS # 4750 Date', 'Magenta MS # 5175 Date', 'Magenta MS # 5350 Date',
        'Magenta MS # 15550 Date'
    ]

    for col in all_date_columns:
        if col in df.columns:
            # Convert to datetime, then format to mm/dd/yyyy string
            df[col] = pd.to_datetime(df[col], errors='coerce').dt.strftime("%m/%d/%Y")

    print(f"  [OK] Formatted {len([c for c in all_date_columns if c in df.columns])} date columns to short date (MM/DD/YYYY)")



    def format_cx_tag(row, cx_type):
        """
        Format Cx tag with actual or forecast date.
        cx_type: 'start' or 'complete'
        Returns formatted tag like "CxS A: 10/22/2025" or "CxC F: 12/25/2025" or "CxS F:" (empty forecast placeholder)
        """
        if cx_type == 'start':
            actual_col = 'Cx Start Date'
            forecast_col = 'CxS Fcst'
            tag_prefix = 'CxS'
        else:  # complete
            actual_col = 'CX Complete as per Project'
            forecast_col = 'CxC Fcst'
            tag_prefix = 'CxC'
        
        # Check for actual date first
        actual_date = row.get(actual_col)
        if pd.notna(actual_date):
            actual_str = str(actual_date).strip()
            # Skip time-only strings like "00:00:00"
            if not re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', actual_str):
                try:
                    formatted = pd.to_datetime(actual_date).strftime('%m/%d/%Y')
                    return f'{tag_prefix} A: {formatted}'
                except:
                    pass
        
        # Fall back to forecast date
        forecast_date = row.get(forecast_col)
        if pd.notna(forecast_date):
            forecast_str = str(forecast_date).strip()
            # Skip time-only strings like "00:00:00"
            if not re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', forecast_str):
                try:
                    formatted = pd.to_datetime(forecast_date).strftime('%m/%d/%Y')
                    return f'{tag_prefix} F: {formatted}'
                except:
                    pass
        
        # Return empty F placeholder if no dates available (for PM to fill in)
        return f'{tag_prefix} F:'

    def calc_pm_update_current(row):
        """
        Generate status-specific smart tag template based on CR Status Current.
        Only includes tags that are relevant for the specific CR status.
        
        For CPO Pending, TMO cancelled, or TMO to modify statuses:
        - Submitted Date populated from S2Q Submitted Date (if available)
        - Falls back to [SW]Contract Creation Date (if S2Q unavailable)
        - Falls back to empty (for PM to fill) if both unavailable
        """
        # Get CR Status and determine allowed tags
        cr_status = str(row.get('CR Status_Current', ''))
        allowed_tags = get_allowed_tags_for_status(cr_status)
        
        # Build tag parts based on allowed tags for this status
        tag_parts = []
        
        # Updated On - always included if in allowed_tags
        if 'updated_on' in allowed_tags:
            tag_parts.append("Updated On:")
        
        # Submitted Date - auto-populate for specific statuses
        if 'submitted_date' in allowed_tags:
            should_populate_submitted = (
                'CPO Pending' in cr_status or
                'TMO cancelled CPO line(s)' in cr_status or
                'TMO to modify CPO line with the True down value' in cr_status
            )
            
            submitted_date_value = ''
            if should_populate_submitted:
                # Priority 1: S2Q Submitted Date
                s2q_submitted = row.get('[S2Q]Submitted Date')  # From S2Q dataflow
                if pd.notna(s2q_submitted):
                    s2q_str = str(s2q_submitted).strip()
                    # Skip time-only strings like "00:00:00"
                    if not re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', s2q_str):
                        try:
                            submitted_date_value = pd.to_datetime(s2q_submitted).strftime('%m/%d/%Y')
                        except:
                            pass
                
                # Priority 2: [SW]Contract Creation Date (if S2Q not available)
                if not submitted_date_value:
                    sw_contract = row.get('[SW]Contract Creation Date')
                    if pd.notna(sw_contract):
                        sw_str = str(sw_contract).strip()
                        # Skip time-only strings like "00:00:00"
                        if not re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', sw_str):
                            try:
                                submitted_date_value = pd.to_datetime(sw_contract).strftime('%m/%d/%Y')
                            except:
                                pass
            
            tag_parts.append(f"Submitted Date: {submitted_date_value}")
        
        # CPO Target
        if 'cpo_target' in allowed_tags:
            tag_parts.append("CPO Target:")
        
        # MS Actual Target
        if 'ms_actual' in allowed_tags:
            tag_parts.append("MS Actual Target:")
        
        # CQT Approval Date Target
        if 'cqt_approval' in allowed_tags:
            tag_parts.append("CQT Approval Date Target:")
        
        # Invoice/Receipt Target
        if 'invoice_receipt' in allowed_tags:
            tag_parts.append("Invoice/Receipt Target:")
        
        # CxS - Format with actual or forecast
        if 'cxs' in allowed_tags:
            cxs_tag = format_cx_tag(row, 'start')
            tag_parts.append(cxs_tag)
        
        # CxC - Format with actual or forecast
        if 'cxc' in allowed_tags:
            cxc_tag = format_cx_tag(row, 'complete')
            tag_parts.append(cxc_tag)
        
        # Note - always included if in allowed_tags
        if 'note' in allowed_tags:
            tag_parts.append("Note:")
        
        # Join all tag parts with semicolon separator
        return '; '.join(tag_parts)

    df['PM Update Current'] = df.apply(calc_pm_update_current, axis=1)

    print(f"  [OK] PM Update Current complete")

    # ============================================================================
    # BI-WEEKLY MERGE DISPATCH (CALL THE REAL MERGE FUNCTION)
    # ============================================================================

    if args.merge_biweekly:
        print("\n[BI-WEEKLY MERGE] Applying meeting updates...")

        if os.path.exists(OUTPUT_FILE):
            merge_biweekly_updates(OUTPUT_FILE)
        else:
            print(f"\n[ERROR] ERROR: Master report not found: {OUTPUT_FILE}")
            sys.exit(1)
    # ============================================================================
    # BI-WEEKLY MERGE: UPDATE PM UPDATE CURRENT & PREVIOUS
    # ============================================================================

    if args.merge_biweekly:
        print("\n[BI-WEEKLY MERGE] Applying meeting updates...")

        # Required columns coming from bi-weekly workbook
        REQUIRED_COLUMNS = [
            "CxS Fcst",
            "CxC Fcst",
            "Current Update: eQuote Submitted Date per PM",
            "Current Update: CPO Expected Date per PM",
            "Current Update: Date of Latest MS to be actualized per PM",
            "Current Update: PM Review ETA",
            "Current Update: Invoice ETA per PM",
            "Note",
            "Updated"
        ]

        # Validate sheet load
        if len(df_biweekly) == 0:
            print("  [ERROR] ERROR: No bi-weekly data loaded — cannot merge.")
            sys.exit(1)

        # Combine all bi-weekly sheets vertically
        df_biweekly = pd.concat(df_biweekly.values(), ignore_index=True)

        # Keep only rows that have your key ID
        if "Equote CQT Integration ID Or Quote ID" not in df_biweekly.columns:
            print("  [ERROR] ERROR: Bi-weekly report missing key ID column.")
            sys.exit(1)

        # Keep necessary fields only
        bw = df_biweekly[
            ["Equote CQT Integration ID Or Quote ID"] + REQUIRED_COLUMNS
        ].copy()

        # Merge into master
        df = df.merge(
            bw,
            on="Equote CQT Integration ID Or Quote ID",
            how="left",
            suffixes=("", "_bw")
        )

        print("  [OK] Bi-weekly data merged — building smart tags...")

        # ----------------------------------------------------
        # Move CURRENT -> PREVIOUS
        # ----------------------------------------------------
        if "PM Update Current" in df.columns:
            df["PM Update Previous"] = df["PM Update Current"]
        else:
            df["PM Update Previous"] = None

        # ----------------------------------------------------
        # Build NEW Current Update from bi-weekly values
        # ----------------------------------------------------
        def build_smart_tag(row):
            """
            Creates the PM Update Current tag from bi-weekly fields.
            Blank fields remain blank (Option A).
            """
            return (
                f"Updated On: {row.get('Updated', '')}; "
                f"Submitted Date: {row.get('Current Update: eQuote Submitted Date per PM', '')}; "
                f"CPO Target: {row.get('Current Update: CPO Expected Date per PM', '')}; "
                f"MS Actual Target: {row.get('Current Update: Date of Latest MS to be actualized per PM', '')}; "
                f"CQT Approval Date Target: {row.get('Current Update: PM Review ETA', '')}; "
                f"Invoice/Receipt Target: {row.get('Current Update: Invoice ETA per PM', '')}; "
                f"CxS: {row.get('CxS Fcst', '')}; "
                f"CxC: {row.get('CxC Fcst', '')}; "
                f"Note: {row.get('Note', '')}"
            )

        df["PM Update Current"] = df.apply(build_smart_tag, axis=1)

        print("  [OK] PM Update Previous updated")
        print("  [OK] PM Update Current rebuilt from bi-weekly data")



    # ============================================================================
    # PM UPDATE TRACKING - PERSISTENCE AND REACTIVATION LOGIC
    # ============================================================================

    print("\n[10/11] Implementing PM Update Tracking...")

    # Check if previous report exists (including today's file from a prior run)
    # Find the most recent CR report to preserve PM Update data from
    import glob
    
    # Get the directory where OUTPUT_FILE is located
    output_directory = os.path.dirname(OUTPUT_FILE)
    if not output_directory:
        output_directory = "."  # Current directory if no path specified
    
    pattern = os.path.join(output_directory, "CR_Status_Report_*.xlsx")
    all_files = glob.glob(pattern)
    
    print(f"  -> Searching for previous reports in: {output_directory}")
    print(f"  -> Pattern: {pattern}")
    print(f"  -> Found {len(all_files)} total CR Status Report files")
    
    # Sort by modification time (most recent first)
    # NOTE: Do NOT exclude OUTPUT_FILE — if today's file already exists on disk from a
    # prior run, it is a valid previous report to read preservation data from.
    # The file hasn't been overwritten yet at this point (save happens later at step 11).
    previous_files = list(all_files)
    print(f"  -> Candidate previous reports: {len(previous_files)} files")
    if previous_files:
        previous_files.sort(key=os.path.getmtime, reverse=True)
        previous_report_file = previous_files[0]
        previous_report_exists = True
    else:
        previous_report_exists = False
        previous_report_file = None

    if previous_report_exists:
        print(f"  -> Found previous report: {previous_report_file}")
        print(f"  -> Loading previous PM updates...")
        
        try:
            # Use read_only mode to avoid memory allocation issues with large files
            df_previous = pd.read_excel(previous_report_file, engine='openpyxl', engine_kwargs={'read_only': True})
            
            print(f"  -> Previous file has {len(df_previous):,} rows")
            
            # CRITICAL: Check for duplicates in join key and remove them to prevent Cartesian product
            if 'Equote CQT Integration ID Or Quote ID' in df_previous.columns:
                duplicates_before = df_previous.duplicated(subset=['Equote CQT Integration ID Or Quote ID']).sum()
                if duplicates_before > 0:
                    print(f"  [WARNING] Found {duplicates_before:,} duplicate join keys in previous file - removing duplicates...")
                    df_previous = df_previous.drop_duplicates(subset=['Equote CQT Integration ID Or Quote ID'], keep='last')
                    print(f"  [OK] Deduplicated to {len(df_previous):,} rows")
            
            # ============================================================================
            # PART 1: Preserve dated "PM Update Previous" columns from bi-weekly merges
            # ============================================================================
            # Find ALL columns that start with "PM Update Previous" (these are dated bi-weekly columns)
            previous_cols_to_preserve = [col for col in df_previous.columns if col.startswith('PM Update Previous')]
            
            print(f"  -> Found {len(previous_cols_to_preserve)} PM Update Previous column(s) in previous report:")
            for col in previous_cols_to_preserve:
                print(f"     - {col}")
            
            if previous_cols_to_preserve:
                # Merge each dated Previous column from old master
                for prev_col in previous_cols_to_preserve:
                    if 'Equote CQT Integration ID Or Quote ID' in df_previous.columns:
                        rows_before = len(df)
                        df = df.merge(
                            df_previous[['Equote CQT Integration ID Or Quote ID', prev_col]],
                            on='Equote CQT Integration ID Or Quote ID',
                            how='left',
                            suffixes=('', '_old')
                        )
                        rows_after = len(df)
                        if rows_after != rows_before:
                            print(f"  [ERROR] ERROR: Merge created duplicates! {rows_before:,} -> {rows_after:,} rows")
                            print(f"  -> This indicates duplicate keys in previous file for column: {prev_col}")
                            sys.exit(1)
                        print(f"  [OK] Preserved dated bi-weekly column: {prev_col}")
            
            # ============================================================================
            # PART 2: Preserve "PM Update Current" for PM workbook continuity
            # ============================================================================
            # SMART MERGE: Keep PM updates from previous, but use fresh template for blanks
            if 'Equote CQT Integration ID Or Quote ID' in df_previous.columns and 'PM Update Current' in df_previous.columns:
                # Rename the freshly generated column so we can compare
                if 'PM Update Current' in df.columns:
                    df = df.rename(columns={'PM Update Current': 'PM Update Current_Fresh'})
                else:
                    # Shouldn't happen, but safety check
                    df['PM Update Current_Fresh'] = None
                
                # Merge the previous column
                rows_before = len(df)
                df = df.merge(
                    df_previous[['Equote CQT Integration ID Or Quote ID', 'PM Update Current']],
                    on='Equote CQT Integration ID Or Quote ID',
                    how='left',
                    suffixes=('', '_Previous')
                )
                rows_after = len(df)
                if rows_after != rows_before:
                    print(f"  [ERROR] ERROR: Merge created duplicates! {rows_before:,} -> {rows_after:,} rows")
                    sys.exit(1)
                
                # SMART LOGIC: Use previous IF it has status-relevant content, otherwise use fresh template
                # Map tag keys to their label strings in the smart tag
                TAG_LABELS = {
                    'updated_on': 'Updated On:',
                    'submitted_date': 'Submitted Date:',
                    'cpo_target': 'CPO Target:',
                    'ms_actual': 'MS Actual Target:',
                    'cqt_approval': 'CQT Approval Date Target:',
                    'invoice_receipt': 'Invoice/Receipt Target:',
                    'cxs': 'CxS',
                    'cxc': 'CxC',
                    'note': 'Note:',
                }
                
                def choose_pm_update(row):
                    previous_val = row.get('PM Update Current')
                    fresh_val = row.get('PM Update Current_Fresh', '')
                    
                    # If previous has meaningful content (not just the empty template), keep it
                    if pd.notna(previous_val) and str(previous_val).strip() != '':
                        prev_str = str(previous_val)
                        
                        # Use CR Status Current to determine which tags are relevant
                        cr_status = str(row.get('CR Status_Current', ''))
                        allowed_tags = get_allowed_tags_for_status(cr_status)
                        
                        # Check if any status-relevant field has content
                        def field_has_value(label):
                            if label not in prev_str:
                                return False
                            # Note is always last (no trailing semicolon)
                            if label == 'Note:':
                                return prev_str.split('Note:')[-1].strip() != ''
                            # All other fields end at the next semicolon
                            after = prev_str.split(label, 1)[1]
                            value = after.split(';')[0].strip()
                            return value != ''
                        
                        has_content = any(
                            field_has_value(TAG_LABELS[tag])
                            for tag in allowed_tags
                            if tag in TAG_LABELS
                        )
                        if has_content:
                            return previous_val  # Keep PM's updates
                    
                    # Otherwise use fresh template (which may have S2Q date auto-populated)
                    return fresh_val
                
                df['PM Update Current'] = df.apply(choose_pm_update, axis=1)
                
                # Clean up temporary columns
                df = df.drop(columns=['PM Update Current_Fresh'], errors='ignore')
                
                filled_count = df['PM Update Current'].notna().sum()
                has_content_count = df['PM Update Current'].apply(lambda x: 
                    pd.notna(x) and 'Updated On: ;' not in str(x) and str(x).strip() != ''
                ).sum()
                
                print(f"  [OK] Smart merge of PM Update Current:")
                print(f"    - {filled_count:,} records have smart tags")
                print(f"    - {has_content_count:,} records preserved PM updates from previous")
                print(f"    - {filled_count - has_content_count:,} records using fresh template (with S2Q dates)")
            else:
                if 'PM Update Current' not in df.columns:
                    df['PM Update Current'] = None
                print(f"  [WARNING] Previous file missing PM Update Current - keeping fresh template")

            # ============================================================================
            # PART 3: Preserve bi-weekly meeting columns from previous master
            # ============================================================================
            # These columns are populated by the bi-weekly merge-back (option 7) and must
            # remain static across master regenerations until the next bi-weekly merge.
            biweekly_cols_to_preserve = [
                "PM Updates from previous week's meeting",
                "Action Owner from previous week's meeting",
                "CR Status at Last Meeting"
            ]

            for bw_col in biweekly_cols_to_preserve:
                if bw_col in df_previous.columns:
                    # Check if there's actual content worth preserving
                    non_empty = df_previous[bw_col].apply(
                        lambda x: pd.notna(x) and str(x).strip() != '' and str(x).strip().lower() != 'none'
                    ).sum()

                    if non_empty > 0:
                        rows_before = len(df)
                        df = df.merge(
                            df_previous[['Equote CQT Integration ID Or Quote ID', bw_col]],
                            on='Equote CQT Integration ID Or Quote ID',
                            how='left',
                            suffixes=('', '_prev_master')
                        )
                        rows_after = len(df)
                        if rows_after != rows_before:
                            print(f"  [ERROR] ERROR: Merge created duplicates! {rows_before:,} -> {rows_after:,} rows")
                            print(f"  -> This indicates duplicate keys in previous file for column: {bw_col}")
                            sys.exit(1)

                        # If the column already existed (created blank earlier), overwrite with preserved data
                        if bw_col + '_prev_master' in df.columns:
                            df[bw_col] = df[bw_col + '_prev_master']
                            df = df.drop(columns=[bw_col + '_prev_master'], errors='ignore')

                        print(f"  [OK] Preserved '{bw_col}' ({non_empty:,} records with content)")
                    else:
                        print(f"  -> '{bw_col}' in previous master but empty - skipping")
                else:
                    print(f"  -> '{bw_col}' not found in previous master - will be created blank")

            # ====================================================================
            # RESET ACTION OWNER WHEN CR STATUS HAS CHANGED SINCE LAST MEETING
            # ====================================================================
            # If CR Status_Current differs from what it was at the last meeting,
            # the old action owner is stale - replace it with the current PM Assignment.
            if ('CR Status at Last Meeting' in df.columns and
                    'CR Status_Current' in df.columns and
                    "Action Owner from previous week's meeting" in df.columns and
                    'PM Assignment' in df.columns):
                status_changed = (
                    df['CR Status at Last Meeting'].notna() &
                    df['CR Status_Current'].notna() &
                    (df['CR Status at Last Meeting'].astype(str).str.strip() !=
                     df['CR Status_Current'].astype(str).str.strip())
                )
                df.loc[status_changed, "Action Owner from previous week's meeting"] = \
                    df.loc[status_changed, 'PM Assignment']

            # ====================================================================
            # REFRESH AUTO-GENERATED ACTION OWNERS WHEN PM ASSIGNMENT CHANGED
            # ====================================================================
            # Guard: only update rows where the previous action owner exactly matched
            # the previous PM Assignment (meaning it was auto-generated, not operator-entered).
            # If a meeting operator manually typed a name, it won't match PM Assignment
            # and will be left alone.
            if ("Action Owner from previous week's meeting" in df.columns and
                    'PM Assignment' in df.columns and
                    'PM Assignment' in df_previous.columns and
                    "Action Owner from previous week's meeting" in df_previous.columns):

                # Pull previous PM Assignment for comparison only (don't overwrite current)
                prev_pm_df = df_previous[['Equote CQT Integration ID Or Quote ID', 'PM Assignment',
                                          "Action Owner from previous week's meeting"]].copy()
                prev_pm_df = prev_pm_df.rename(columns={
                    'PM Assignment': '_prev_pm',
                    "Action Owner from previous week's meeting": '_prev_action_owner'
                })
                df = df.merge(prev_pm_df, on='Equote CQT Integration ID Or Quote ID', how='left')

                # Auto-generated: previous action owner exactly matched previous PM Assignment
                was_auto = (
                    df['_prev_action_owner'].notna() &
                    df['_prev_pm'].notna() &
                    (df['_prev_action_owner'].astype(str).str.strip() ==
                     df['_prev_pm'].astype(str).str.strip())
                )
                # PM Assignment has since changed (PM swapped, added, or removed)
                pm_changed = (
                    df['_prev_pm'].notna() &
                    df['PM Assignment'].notna() &
                    (df['_prev_pm'].astype(str).str.strip() !=
                     df['PM Assignment'].astype(str).str.strip())
                )
                df.loc[was_auto & pm_changed, "Action Owner from previous week's meeting"] = \
                    df.loc[was_auto & pm_changed, 'PM Assignment']

                df = df.drop(columns=['_prev_pm', '_prev_action_owner'], errors='ignore')

            # ====================================================================
            # INVALIDATE ACTION OWNER WHEN IT CONTAINS A REMOVED PM
            # ====================================================================
            # Build the set of all currently active individual PM names from
            # PM Assignment (split on "/" to handle combined entries).
            # If any name in Action Owner from previous week's meeting is not
            # in this set, the entire value is stale and replaced with PM Assignment.
            if ("Action Owner from previous week's meeting" in df.columns and
                    'PM Assignment' in df.columns):
                active_pms = set()
                for val in df['PM Assignment'].dropna():
                    for part in str(val).split('/'):
                        name = part.strip()
                        if name:
                            active_pms.add(name.lower())

                def _ao_has_removed_pm(row):
                    ao = row.get("Action Owner from previous week's meeting")
                    if not pd.notna(ao) or not str(ao).strip():
                        return False
                    ao_str = str(ao).strip()
                    # Single name = operator-entered, always preserve
                    if '/' not in ao_str:
                        return False
                    for part in ao_str.split('/'):
                        name = part.strip()
                        if name and name.lower() not in active_pms:
                            return True
                    return False

                removed_pm_mask = df.apply(_ao_has_removed_pm, axis=1)
                df.loc[removed_pm_mask, "Action Owner from previous week's meeting"] = \
                    df.loc[removed_pm_mask, 'PM Assignment']

            # ====================================================================
            # APPLY BIWEEKLY TEMPLATE ACTION OWNER RULES (upstream into master)
            # ====================================================================
            # Mirrors the Power Query logic in biweekly_template.txt lines 264-286.
            # These rules run last so they are the final authority:
            #   1. PD Review status  → Director Assignment ?? PM Assignment ?? Action Owner
            #   2. MS # 2045 status  → hardcoded NPO string
            #   3. AO_Prev populated → keep (already resolved by resets above)
            #   4. AO_Prev null      → PM Assignment ?? Action Owner
            def _apply_ao_template_rules(row):
                status      = str(row.get('CR Status_Current', '') or '').strip()
                ao_prev     = row.get("Action Owner from previous week's meeting")
                ao_prev_str = str(ao_prev).strip() if pd.notna(ao_prev) else ''
                pm_assign   = row.get('PM Assignment')
                pm_str      = str(pm_assign).strip() if pd.notna(pm_assign) else ''
                dir_assign  = row.get('Director Assignment')
                dir_str     = str(dir_assign).strip() if pd.notna(dir_assign) else ''
                action_owner= row.get('Action Owner')
                ao_str      = str(action_owner).strip() if pd.notna(action_owner) else ''

                # Rule 1: PD Review — director takes ownership
                if 'PD Review' in status:
                    return dir_str or pm_str or ao_str or ao_prev_str

                # Rule 2: MS # 2045 — hardcoded NPO team
                if status == 'MS # 2045 actual date not updated':
                    return 'NPO - Manu Rios/Gladys Shinmoto/Vikram Gajjala'

                # Rule 3: existing value — keep it (resets above already updated if stale)
                if ao_prev_str:
                    return ao_prev_str

                # Rule 4: fallback to PM Assignment then Action Owner
                return pm_str or ao_str

            if ("Action Owner from previous week's meeting" in df.columns and
                    'CR Status_Current' in df.columns and
                    'PM Assignment' in df.columns):
                df["Action Owner from previous week's meeting"] = df.apply(
                    _apply_ao_template_rules, axis=1
                )

        except Exception as e:
            print(f"  [WARNING] Error reading previous file: {e}")
            if 'PM Update Current' not in df.columns:
                df['PM Update Current'] = None
    else:
        print(f"  -> No existing report found - this is the first run")
        # No previous columns to preserve, PM Update Current already created by calc_pm_update_current

    # ============================================================================
    # CLEAN PM UPDATE CURRENT - MOVE NON-DATE TEXT TO NOTES
    # ============================================================================
    print(f"  -> Cleaning PM Update Current tags (moving non-date text to Notes)...")
    
    def clean_pm_update_current(pm_update_text):
        """
        Parse PM Update Current smart tag, validate date fields, and move non-date text to Notes.
        Returns cleaned smart tag string.
        """
        if pd.isna(pm_update_text) or str(pm_update_text).strip() == "":
            return pm_update_text
        
        import re
        
        def is_valid_date(text):
            """Check if text is a pure date (MM/DD/YYYY format, ≤15 chars)"""
            if not text or len(text) > 15:
                return False
            
            # Reject time-only strings like "00:00:00" or "12:30:45"
            if re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', str(text).strip()):
                return False
            
            try:
                pd.to_datetime(text)
                return True
            except:
                return False
        
        def extract_date_from_text(text):
            """Extract date from text that contains both date and story. Returns (date, remaining_text)"""
            date_patterns = [
                r'\b(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})\b',  # MM/DD/YYYY or MM-DD-YYYY
                r'\b(\d{4}[/-]\d{1,2}[/-]\d{1,2})\b',    # YYYY-MM-DD
            ]
            
            for pattern in date_patterns:
                match = re.search(pattern, text)
                if match:
                    date_str = match.group(1)
                    try:
                        parsed = pd.to_datetime(date_str)
                        formatted_date = parsed.strftime("%m/%d/%Y")
                        # Remove the date from text
                        remaining = text.replace(date_str, '').strip()
                        remaining = re.sub(r'^[,;:\s-]+|[,;:\s-]+$', '', remaining)
                        return formatted_date, remaining
                    except:
                        continue
            
            return "", text
        
        # Parse the smart tag into components
        tag_text = str(pm_update_text)
        segments = [s.strip() for s in tag_text.split(';') if s.strip()]
        
        cleaned_segments = []
        extra_notes = []
        
        # Date field names that should only contain dates (EXCLUDING Updated On - it's auto-generated)
        date_fields = [
            'Submitted Date', 'CPO Target', 'MS Actual Target',
            'CQT Approval Date Target', 'Invoice/Receipt Target', 'CxS A', 'CxS F', 'CxC A', 'CxC F'
        ]
        
        for segment in segments:
            if ':' not in segment:
                cleaned_segments.append(segment)
                continue
            
            field_name, value = segment.split(':', 1)
            field_name = field_name.strip()
            value = value.strip()
            
            # Check if this is a date field
            if field_name in date_fields:
                if value:  # Only validate non-empty values
                    # Check for time-only garbage data - just skip it entirely
                    if re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', value):
                        # Time-only string like "00:00:00" - leave field empty, don't add to notes
                        cleaned_segments.append(f"{field_name}:")
                    elif is_valid_date(value):
                        # Clean date, keep it
                        cleaned_segments.append(f"{field_name}: {value}")
                    else:
                        # Has text mixed with date
                        extracted_date, remaining_text = extract_date_from_text(value)
                        
                        if extracted_date:
                            # Found a date, use it
                            cleaned_segments.append(f"{field_name}: {extracted_date}")
                        else:
                            # No valid date found, leave field empty
                            cleaned_segments.append(f"{field_name}:")
                        
                        # Move remaining text to notes (but only if it's not a time-only string)
                        if remaining_text and remaining_text.lower() != 'nan' and not re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', remaining_text):
                            extra_notes.append(f"[{field_name}] {remaining_text}")
                else:
                    # Empty value, keep as is
                    cleaned_segments.append(f"{field_name}:")
            
            elif field_name == 'Updated On':
                # Updated On is auto-generated - if there's ANY text beyond a date, move it to Notes
                if value:
                    # Check for time-only garbage - just discard it
                    if re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', value):
                        cleaned_segments.append(f"{field_name}:")
                    elif is_valid_date(value):
                        # Pure date, keep it
                        cleaned_segments.append(f"{field_name}: {value}")
                    else:
                        # Has text - only move to notes if it's not a time-only string
                        cleaned_segments.append(f"{field_name}:")
                        if not re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', value):
                            extra_notes.append(f"[Updated On - Invalid Entry] {value}")
                else:
                    # Empty, keep as is
                    cleaned_segments.append(f"{field_name}:")
            
            elif field_name == 'Note':
                # Collect existing note, but strip out any [field] time-only patterns
                if value:
                    # Split note by semicolons to process each sub-note
                    note_parts = [p.strip() for p in value.split(';') if p.strip()]
                    cleaned_note_parts = []
                    
                    for part in note_parts:
                        part_stripped = part.strip()
                        
                        # Skip notes that are [Field Name] followed by time-only string
                        if re.match(r'^\[.*?\]\s*\d{1,2}:\d{2}(:\d{2})?$', part_stripped):
                            continue
                        
                        # Skip standalone time-only strings
                        if re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', part_stripped):
                            continue
                        
                        # Skip any notes that start with [Updated On]
                        if not part_stripped.startswith('[Updated On]'):
                            cleaned_note_parts.append(part_stripped)
                    
                    if cleaned_note_parts:
                        extra_notes.insert(0, '; '.join(cleaned_note_parts))  # Put original note first
            else:
                # Non-date field, keep as is
                cleaned_segments.append(segment)
        
        # Rebuild the tag with cleaned data
        # Add Note at the end with all accumulated notes
        if extra_notes:
            note_text = "; ".join(extra_notes)
            cleaned_segments.append(f"Note: {note_text}")
        
        return "; ".join(cleaned_segments)
    
    # Apply cleaning to all PM Update Current values
    if 'PM Update Current' in df.columns:
        cleaned_count = 0
        for idx in df.index:
            original = df.at[idx, 'PM Update Current']
            if pd.notna(original) and str(original).strip():
                cleaned = clean_pm_update_current(original)
                if cleaned != original:
                    df.at[idx, 'PM Update Current'] = cleaned
                    cleaned_count += 1
        
        print(f"  [OK] Cleaned {cleaned_count:,} PM Update Current tags")

    # Function to parse dates from PM Update Previous tags
    def parse_tag_date(pm_update_text, tag_name):
        """Extract date from a tag like 'CPO ETA: 12/15/2025'"""
        if pd.isna(pm_update_text):
            return None
        
        text = str(pm_update_text)
        # Look for pattern: "tag_name: MM/DD/YYYY"
        pattern = rf'{re.escape(tag_name)}:\s*(\d{{1,2}}/\d{{1,2}}/\d{{4}})'
        match = re.search(pattern, text, re.IGNORECASE)
        
        if match:
            try:
                date_str = match.group(1)
                return pd.to_datetime(date_str, format='%m/%d/%Y').date()
            except:
                return None
        return None

    # Parse all date tags from PM Update Previous
    print("  -> Parsing date tags from previous updates...")
    
    # Find the actual Previous column name (could be dated)
    previous_col_name = None
    for col in df.columns:
        if col.startswith('PM Update Previous'):
            previous_col_name = col
            break
    
    # Only parse if the column exists
    if previous_col_name:
        df['CPO_ETA_Date'] = df[previous_col_name].apply(lambda x: parse_tag_date(x, 'CPO ETA'))
        df['CxC_Date'] = df[previous_col_name].apply(lambda x: parse_tag_date(x, 'CxC'))
        df['MS_Actualization_Date'] = df[previous_col_name].apply(lambda x: parse_tag_date(x, 'MS Actualization'))
        df['Final_Invoice_ETA_Date'] = df[previous_col_name].apply(lambda x: parse_tag_date(x, 'Final Invoice ETA'))
        df['Updated_Date'] = df[previous_col_name].apply(lambda x: parse_tag_date(x, 'Updated On'))
    else:
        # No Previous column exists, set all to None
        df['CPO_ETA_Date'] = None
        df['CxC_Date'] = None
        df['MS_Actualization_Date'] = None
        df['Final_Invoice_ETA_Date'] = None
        df['Updated_Date'] = None

    # Assign Category based on CR Status_Current
    def assign_category(cr_status):
        """Assign category for persistence logic"""
        if pd.isna(cr_status):
            return 'Other'
        
        status = str(cr_status)
        
        if 'CPO Pending' in status:
            return 'CPO Pending'
        elif 'TMO to modify' in status:
            return 'TMO to Modify'
        elif 'TMO cancelled' in status:
            return 'TMO Cancelled'
        elif 'Final' in status:
            return 'Final Invoice Pending'
        elif 'MS #' in status:
            return 'MS Pending'
        elif 'Review' in status or 'Rejected' in status:
            return 'Review/Rejected'
        else:
            return 'Other'

    df['Category'] = df['CR Status_Current'].apply(assign_category)

    # Calculate Update_Status based on persistence rules
    def calculate_update_status(row):
        """Determine if CR needs update or should be skipped"""
        category = row['Category']
        today = date.today()
        
        # Always need update
        if category in ['TMO to Modify', 'TMO Cancelled', 'Review/Rejected']:
            return 'Needs Update'
        
        # CPO Pending: Skip if CPO ETA or CxC date is more than 30 days in future
        if category == 'CPO Pending':
            cpo_eta = row['CPO_ETA_Date']
            cxc = row['CxC_Date']
            
            if cpo_eta and (cpo_eta - today).days > 30:
                return 'Skip (Fresh)'
            if cxc and (cxc - today).days > 30:
                return 'Skip (Fresh)'
            return 'Needs Update'
        
        # MS Pending: Skip if MS Actualization is within the past 30 days
        if category == 'MS Pending':
            ms_date = row['MS_Actualization_Date']
            
            if ms_date and (today - ms_date).days <= 30:
                return 'Skip (Fresh)'
            return 'Needs Update'
        
        # Final Invoice Pending: Skip if Final Invoice ETA is more than 60 days in future
        if category == 'Final Invoice Pending':
            final_eta = row['Final_Invoice_ETA_Date']
            
            if final_eta and (final_eta - today).days > 60:
                return 'Skip (Fresh)'
            return 'Needs Update'
        
        # Other: Skip if Updated tag is within 30 days
        if category == 'Other':
            updated = row['Updated_Date']
            
            if updated and (today - updated).days <= 30:
                return 'Skip (Fresh)'
            return 'Needs Update'
        
        return 'Needs Update'

    df['Update_Status'] = df.apply(calculate_update_status, axis=1)

    # Calculate Next_Check_Date
    def calculate_next_check_date(row):
        """Determine when CR should reappear for follow-up"""
        category = row['Category']
        
        if category == 'CPO Pending':
            # Use CPO ETA if available
            if pd.notna(row['CPO_ETA_Date']):
                return row['CPO_ETA_Date']
            return None
        
        elif category == 'Final Invoice Pending':
            # Use Final Invoice ETA if available
            if pd.notna(row['Final_Invoice_ETA_Date']):
                return row['Final_Invoice_ETA_Date']
            return None
        
        elif category == 'MS Pending':
            # MS Actualization + 30 days
            if pd.notna(row['MS_Actualization_Date']):
                return row['MS_Actualization_Date'] + timedelta(days=30)
            return None
        
        elif category == 'Other':
            # Updated + 30 days
            if pd.notna(row['Updated_Date']):
                return row['Updated_Date'] + timedelta(days=30)
            return None
        
        # TMO to Modify, TMO Cancelled, Review/Rejected have no next check date
        return None

    df['Next_Check_Date'] = df.apply(calculate_next_check_date, axis=1)

    # Add Last_Run_Date
    df['Last_Run_Date'] = datetime.now().date()

    # Format Last_Run_Date to MM/DD/YYYY to match other date columns
    df['Last_Run_Date'] = pd.to_datetime(df['Last_Run_Date'], errors='coerce').dt.strftime("%m/%d/%Y")

    # Clean up temporary date parsing columns
    df = df.drop(columns=['CPO_ETA_Date', 'CxC_Date', 'MS_Actualization_Date', 
                          'Final_Invoice_ETA_Date', 'Updated_Date'], errors='ignore')

    print(f"  [OK] PM tracking complete:")
    print(f"    - {(df['Update_Status'] == 'Needs Update').sum():,} CRs need updates")
    print(f"    - {(df['Update_Status'] == 'Skip (Fresh)').sum():,} CRs can be skipped")

    # ============================================================================
    # ============================================================================
    # NO DATE-BASED FILTERING
    # ============================================================================
    # NOTE: Cx Start date filtering has been DISABLED
    # Master report now includes ALL open CRs regardless of forecast dates
    # Only closed CRs (Problem Class 02 & 03) are filtered out
    
    print("\n[10.5/11] Date filtering: DISABLED (master includes all open CRs)")
    print(f"  [OK] Total open CRs (after closed CR filtering): {len(df):,}")

    # ============================================================================
    # CLEANUP AND EXPORT WITH FORMATTING
    # ============================================================================

    # Create pricing columns with fallback logic
    print("\n[10.9/11] Creating pricing columns...")
    
    # [Supplier Price]: Use Approved Cost, fallback to Quote Total
    df['Supplier Price'] = df.apply(
        lambda row: row['Approved Cost'] if pd.notna(row.get('Approved Cost')) and row.get('Approved Cost') != '' 
                    else row.get('Quote Total'),
        axis=1
    )
    
    # [Customer Price]: Use Sales Amount, fallback to Marked Up Price
    df['Customer Price'] = df.apply(
        lambda row: row['Sales Amount'] if pd.notna(row.get('Sales Amount')) and row.get('Sales Amount') != ''
                    else row.get('Marked Up Price'),
        axis=1
    )
    
    print(f"  [OK] Created Supplier Price and Customer Price columns with fallback logic")

    # RO Details: If Customer PO contains "RO", copy that value to RO Details
    df['RO Details'] = df.apply(
        lambda row: row.get('Customer PO') if pd.notna(row.get('Customer PO')) and 'RO' in str(row.get('Customer PO')).upper()
                    else None,
        axis=1
    )
    print(f"  [OK] Created RO Details column (populated from Customer PO if contains 'RO')")

    # Columns to exclude from final report
    columns_to_exclude = [
        'IA Pending (Number)', 'CA Pending (Number)', 'Item code for lift',
        'Crane lift type', 'Today\'s Date', 'Ref-1', 'Ref-2', 'Ref-3', 'Ref-4', 'Ref-5', 'Ref-6',
        'Marked Up Price', 'Pre-Marked Up Price',  # Calculation columns only, not in final output
        'Approved Cost', 'Sales Amount', 'Quote Total'  # Source columns for pricing - excluded from final output
    ]

    # Remove temporary columns
    temp_cols = ['Key_Market', 'Key_SubProject', 'Key_Phase', 'Key_Item', 'Mapped Phase Type', 'Resolved Phase Type']
    all_cols_to_remove = temp_cols + columns_to_exclude
    df = df.drop(columns=[col for col in all_cols_to_remove if col in df.columns], errors='ignore')

    # Normalize column names - remove trailing spaces
    df.columns = df.columns.str.strip()
    
    # Rename PM input columns to match workbook template
    pm_column_rename_map = {
        'PM CQT Approval Date Target': 'Current Update: PM Review ETA',
        'eQuote Submittal Date': 'Current Update: eQuote Submitted Date per PM',
        'CPO Target': 'Current Update: CPO Expected Date per PM',
        'Invoice/Receipt Target': 'Current Update: Invoice ETA per PM',
        'MS Actual Target': 'Current Update: Date of Latest MS to be actualized per PM'
    }
    df = df.rename(columns=pm_column_rename_map)
    print(f"  [OK] Renamed PM input columns to 'Current Update:' format")

    # ============================================================================
    # REORDER COLUMNS TO MATCH WORKBOOK TEMPLATE
    # ============================================================================
    print(f"  [REORDER] Reordering columns to match template...")
    
    # Define the exact column order from workbook template (positions 1-104)
    template_column_order = [
        # Positions 1-20: Base identification and metadata
        'Region', 'Market', 'Sub-Project', 'Customer Site Code', 'Quote ID Concatenated',
        'Quote ID', 'ICR ID', 'SMP ID', 'Phase Type', 'Quote Type',
        'Equote CQT Integration ID Or Quote ID', 'Director Assignment', 'CQT Supplier',
        'Item Code', 'Item Description', 'Quote Submitted Date', 'Rejected Date', 'Appealed Date', 'Equote No',
        'eQuote Last Requested', 'Initiating Org',
        
        # Positions 21-22: NEW PRICING COLUMNS
        'Supplier Price', 'Customer Price',
        
        # Positions 23-28: Purchase order and comments
        'Customer PO', 'Customer PO Received', 'CR Category', 'CPO # on Init Related CR',
        'Init CPO Value', 'COMMENT FIELD',
        
        # Positions 29-45: Milestone columns
        'MS1403', 'MS1504', 'MS1550', 'MS4750', 'MS15550', 'MS1551', 'MS1555', 'MS5175',
        'MS1899', 'MS1970', 'MS2400', 'MS1557', 'MS3710', 'MS2001', 'MS1559', 'MS5350', 'MS2066',
        
        # Positions 46-71: Magenta MS status columns
        'Magenta MS # 1403 Date', 'Magenta MS # 1403 Status', 'Magenta MS # 1504 Date',
        'Magenta MS # 1504 Status', 'Magenta MS # 1550 Date', 'Magenta MS # 1550 Status',
        'Magenta MS # 1551 Date', 'Magenta MS # 1551 Status', 'Magenta MS # 1553 Date',
        'Magenta MS # 1553 Status', 'Magenta MS # 1555 Date', 'Magenta MS # 1555 Status',
        'Magenta MS # 15550 Date', 'Magenta MS # 15550 Status', 'Magenta MS # 1557 Date',
        'Magenta MS # 1557 Status', 'Magenta MS # 1559 Date', 'Magenta MS # 1559 Status',
        'Magenta MS # 1970 Date', 'Magenta MS # 1970 Status', 'Magenta MS # 4750 Date',
        'Magenta MS # 4750 Status', 'Magenta MS # 5175 Date', 'Magenta MS # 5175 Status',
        'Magenta MS # 5350 Date', 'Magenta MS # 5350 Status',
        
        # Positions 72-84: Construction status and lead times
        'Cx Status', 'CX Complete as per Project', 'RO Details', 'RO applied date',
        'Details of CPO Line Cancellations', 'Cancelled CPO Line Amount',
        'CPO Cancellation Date', 'Rejection Notes', 'Change Management Remarks',
        'Action Owner', 'LT from CQT Submitted Date `til today',
        'LT from Cx Complete til today', 'LT from RO applied til today',
        
        # Positions 85-97: System integration and tracking
        '[S2Q]Submitted Date', '[S2Q]Final Status', '[SW]Contract Creation Date',
        '[SW]PR Status', '[SW]PO #', 'CxS Fcst', 'CxC Fcst', 'Note', 'Updated',
        'PM Assignment', "PM Updates from previous week's meeting",
        "Action Owner from previous week's meeting", 'CR Status_Current',
        
        # Positions 98-104: PM input columns (Current Update fields)
        'Current Update: PM Review ETA', 'Current Update: eQuote Submitted Date per PM',
        'Current Update: CPO Expected Date per PM', 'Current Update: Invoice ETA per PM',
        'Current Update: Date of Latest MS to be actualized per PM',
        'Updates from meeting held this week (current)',
        'Action Owner from meeting held this week (current)'
    ]
    
    # ============================================================================
    # CREATE PREVIOUS WEEK MEETING COLUMNS (empty, for bi-weekly merge to populate)
    # ============================================================================
    if "PM Updates from previous week's meeting" not in df.columns:
        df["PM Updates from previous week's meeting"] = None
        print(f"  [OK] Created 'PM Updates from previous week's meeting' column (empty)")
    
    if "Action Owner from previous week's meeting" not in df.columns:
        df["Action Owner from previous week's meeting"] = None
        print(f"  [OK] Created 'Action Owner from previous week's meeting' column (empty)")
    
    # Get list of extra columns that exist in df but not in template
    # These will be inserted in their original position within the sequence
    current_cols = df.columns.tolist()
    extra_cols = [col for col in current_cols if col not in template_column_order]
    
    # Build final column order: template columns + extra columns at end
    final_column_order = []
    for col in template_column_order:
        if col in current_cols:
            final_column_order.append(col)
    
    # Add extra columns at the end (preserving their relative order)
    for col in extra_cols:
        if col in current_cols:
            final_column_order.append(col)
    
    # Reorder the dataframe
    df = df[final_column_order]
    print(f"  [OK] Columns reordered: {len(template_column_order)} template columns + {len(extra_cols)} extra columns")
    if extra_cols:
        print(f"  [INFO] Extra columns appended: {', '.join(extra_cols[:10])}{' ...' if len(extra_cols) > 10 else ''}")

    print("\n[11/11] Exporting to Excel with formatting: {OUTPUT_FILE}...")

    # Export to Excel with formatting
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter

    # First, write the dataframe to Excel
    df.to_excel(OUTPUT_FILE, index=False, sheet_name='CR Status Report')

    # Now apply formatting
    print("  -> Applying formatting...")
    wb = load_workbook(OUTPUT_FILE)
    ws = wb.active

    # 1. Auto-fit column widths
    for col_idx, col in enumerate(df.columns, start=1):
        column_letter = get_column_letter(col_idx)
        
        # Calculate max width needed for this column
        max_length = len(str(col))  # Start with header length
        for row in ws.iter_rows(min_row=2, max_row=min(ws.max_row, 1000), min_col=col_idx, max_col=col_idx):
            for cell in row:
                try:
                    if cell.value:
                        max_length = max(max_length, len(str(cell.value)))
                except:
                    pass
        
        # Set width with some padding (max 50 to avoid super wide columns)
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width

    # 2. Add AutoFilter to all columns
    ws.auto_filter.ref = ws.dimensions

    # 3. Freeze top row (header)
    ws.freeze_panes = 'A2'

    # Save the formatted workbook
    wb.save(OUTPUT_FILE)

    print("  -> Formatting complete:")
    print("    [OK] AutoFilter enabled on all columns")
    print("    [OK] Column widths auto-fitted")
    print("    [OK] Top row frozen")

    # Calculate execution time
    script_end_time = datetime.now()
    execution_time = script_end_time - script_start_time
    minutes = execution_time.total_seconds() / 60

    print("\n" + "=" * 80)
    print(f"[OK] SUCCESS! Report saved to: {OUTPUT_FILE}")
    print(f"  Processed {len(df):,} records")
    print(f"  Columns: {len(df.columns)}")
    print(f"  Execution time: {minutes:.2f} minutes ({execution_time.total_seconds():.1f} seconds)")
    print("=" * 80)

# ============================================================================
# PM BULK UPDATE WORKFLOW
# ============================================================================

import sys
import argparse
import os
import shutil
from datetime import datetime
from openpyxl.styles import PatternFill

def generate_vba_code():
    """Generate final PM worksheet VBA for Sheet1."""
    vba_code = '''Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo ErrorHandler

    Dim ws As Worksheet
    Set ws = Me

    If Target.Rows.Count > 1 Or Target.Columns.Count > 1 Then Exit Sub
    If Target.Row = 1 Then Exit Sub

    Application.EnableEvents = False
    Application.ScreenUpdating = False

    Dim colCRStatus As Long, colEquoteNo As Long, colQuoteID As Long, colSMP As Long
    Dim colCPO As Long, colInvoice As Long, colMSActual As Long
    Dim colCxSFcst As Long, colCxCFcst As Long, colCQTApproval As Long
    Dim colNote As Long, colSubmitted As Long, colUpdated As Long

    colCRStatus = FindColumnByHeaderLike("CR Status_Current")
    colEquoteNo = FindColumnByHeaderLike("Equote No")
    colQuoteID = FindColumnByHeaderLike("Quote ID Concatenated")
    colSMP = FindColumnByHeaderLike("SMP ID")
    colCPO = FindColumnByHeaderLike("Current Update: CPO Expected Date per PM")
    colInvoice = FindColumnByHeaderLike("Current Update: Invoice ETA per PM")
    colMSActual = FindColumnByHeaderLike("Current Update: Date of Latest MS to be actualized per PM")
    colCxSFcst = FindColumnByHeaderLike("CxS Fcst")
    colCxCFcst = FindColumnByHeaderLike("CxC Fcst")
    colCQTApproval = FindColumnByHeaderLike("Current Update: PM Review ETA")
    colNote = FindColumnByHeaderLike("Note")
    colSubmitted = FindColumnByHeaderLike("Current Update: eQuote Submitted Date per PM")
    colUpdated = FindColumnByHeaderLike("Updated")

    If colCRStatus = 0 Or colEquoteNo = 0 Or colQuoteID = 0 Or colSMP = 0 _
       Or colCPO = 0 Or colInvoice = 0 Or colMSActual = 0 _
       Or colCxSFcst = 0 Or colCxCFcst = 0 Or colCQTApproval = 0 _
       Or colNote = 0 Or colSubmitted = 0 Or colUpdated = 0 Then GoTo ExitHandler

    Dim r As Long: r = Target.Row
    Dim crStatus As String: crStatus = Trim(ws.Cells(r, colCRStatus).Value)
    Dim newValue As Variant: newValue = Target.Value
    Dim lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, colCRStatus).End(xlUp).Row

    Dim equoteNo As Variant: equoteNo = ws.Cells(r, colEquoteNo).Value
    Dim quoteID  As Variant: quoteID = ws.Cells(r, colQuoteID).Value
    Dim smpID    As Variant: smpID = ws.Cells(r, colSMP).Value
    Dim i As Long

    Select Case Target.Column

        ' === MS Actual Target Updates (by SMP ID) ===
        Case colMSActual
            If InStr(1, crStatus, "MS #", vbTextCompare) > 0 Then
                For i = 2 To lastRow
                    If StrComp(Trim(ws.Cells(i, colSMP).Value), Trim(smpID), vbTextCompare) = 0 _
                       And InStr(1, ws.Cells(i, colCRStatus).Value, "MS #", vbTextCompare) > 0 Then
                        ws.Cells(i, colMSActual).Value = newValue

                        ' Conditional timestamp only if valid date
                        If IsDate(newValue) And Trim(newValue) <> "" Then
                            ws.Cells(i, colUpdated).Value = Date
                        ElseIf Trim(newValue) = "" Then
                            ws.Cells(i, colUpdated).ClearContents
                        End If
                    End If
                Next i
            End If

        ' === CxS Fcst Updates (by SMP ID) ===
        Case colCxSFcst
            For i = 2 To lastRow
                If StrComp(Trim(ws.Cells(i, colSMP).Value), Trim(smpID), vbTextCompare) = 0 Then
                    ws.Cells(i, colCxSFcst).Value = newValue

                    ' Conditional timestamp only if valid date
                    If IsDate(newValue) And Trim(newValue) <> "" Then
                        ws.Cells(i, colUpdated).Value = Date
                    ElseIf Trim(newValue) = "" Then
                        ws.Cells(i, colUpdated).ClearContents
                    End If
                End If
            Next i

        ' === CxC Fcst Updates (by SMP ID) ===
        Case colCxCFcst
            For i = 2 To lastRow
                If StrComp(Trim(ws.Cells(i, colSMP).Value), Trim(smpID), vbTextCompare) = 0 Then
                    ws.Cells(i, colCxCFcst).Value = newValue

                    ' Conditional timestamp only if valid date
                    If IsDate(newValue) And Trim(newValue) <> "" Then
                        ws.Cells(i, colUpdated).Value = Date
                    ElseIf Trim(newValue) = "" Then
                        ws.Cells(i, colUpdated).ClearContents
                    End If
                End If
            Next i

        ' === CPO / Invoice / Submitted / CQT Approval Updates (by Equote No + CR Status) ===
        Case colCPO, colInvoice, colSubmitted, colCQTApproval
            For i = 2 To lastRow
                If StrComp(Trim(ws.Cells(i, colEquoteNo).Value), Trim(equoteNo), vbTextCompare) = 0 _
                   And StrComp(Trim(ws.Cells(i, colCRStatus).Value), Trim(crStatus), vbTextCompare) = 0 Then
                    ws.Cells(i, Target.Column).Value = newValue

                    ' Conditional timestamp only if valid date
                    If IsDate(newValue) And Trim(newValue) <> "" Then
                        ws.Cells(i, colUpdated).Value = Date
                    ElseIf Trim(newValue) = "" Then
                        ws.Cells(i, colUpdated).ClearContents
                    End If
                End If
            Next i

        ' === Notes Updates (by Quote ID + CR Status) ===
        Case colNote
            For i = 2 To lastRow
                If StrComp(Trim(ws.Cells(i, colQuoteID).Value), Trim(quoteID), vbTextCompare) = 0 _
                   And StrComp(Trim(ws.Cells(i, colCRStatus).Value), Trim(crStatus), vbTextCompare) = 0 Then
                    ws.Cells(i, colNote).Value = newValue

                    ' Timestamp only if note isn't blank
                    If Trim(newValue) <> "" Then
                        ws.Cells(i, colUpdated).Value = Date
                    Else
                        ws.Cells(i, colUpdated).ClearContents
                    End If
                End If
            Next i
    End Select

ExitHandler:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    MsgBox "Error: " & Err.Description, vbExclamation
    Resume ExitHandler
End Sub


Private Sub Worksheet_Activate()
    ' Reapply validation when user activates the sheet
    Call ApplyDateValidation
End Sub


' ==========================================================
' Applies Date Validation to specific PM input columns
' ==========================================================
Private Sub ApplyDateValidation()
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = Me

    Dim colSubmitted As Long, colCPO As Long, colMS As Long, colInvoice As Long
    Dim colCxSFcst As Long, colCxCFcst As Long, colCQTApproval As Long
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    ' Identify column numbers dynamically by header text
    colSubmitted = FindColumnByHeaderLike("Current Update: eQuote Submitted Date per PM")
    colCPO = FindColumnByHeaderLike("Current Update: CPO Expected Date per PM")
    colMS = FindColumnByHeaderLike("Current Update: Date of Latest MS to be actualized per PM")
    colInvoice = FindColumnByHeaderLike("Current Update: Invoice ETA per PM")
    colCxSFcst = FindColumnByHeaderLike("CxS Fcst")
    colCxCFcst = FindColumnByHeaderLike("CxC Fcst")
    colCQTApproval = FindColumnByHeaderLike("Current Update: PM Review ETA")

    ' Exit early if nothing found
    If colSubmitted = 0 And colCPO = 0 And colMS = 0 And colInvoice = 0 _
       And colCxSFcst = 0 And colCxCFcst = 0 And colCQTApproval = 0 Then Exit Sub

    Dim col As Variant, rng As Range
    For Each col In Array(colSubmitted, colCPO, colMS, colInvoice, colCxSFcst, colCxCFcst, colCQTApproval)
        If col > 0 Then
            Set rng = ws.Range(ws.Cells(2, col), ws.Cells(lastRow, col))
            With rng.Validation
                .Delete
                .Add Type:=xlValidateDate, AlertStyle:=xlValidAlertStop, _
                     Operator:=xlBetween, Formula1:="1/1/2020", Formula2:="12/31/2035"
                .IgnoreBlank = True
                .InCellDropdown = False
                .InputTitle = "Date Entry"
                .InputMessage = "Enter date as MM/DD/YYYY."
                .ErrorTitle = "Invalid Date"
                .ErrorMessage = "Please enter a valid date (MM/DD/YYYY)."
            End With
        End If
    Next col
End Sub



' -------- Header lookup helper --------
Private Function FindColumnByHeaderLike(headerPart As String) As Long
    Dim ws As Worksheet: Set ws = Me
    Dim lastCol As Long: lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Dim i As Long
    For i = 1 To lastCol
        If InStr(1, CStr(ws.Cells(1, i).Value), headerPart, vbTextCompare) > 0 Then
            FindColumnByHeaderLike = i
            Exit Function
        End If
    Next i
    FindColumnByHeaderLike = 0
End Function
'''
    return vba_code


def _inject_vba_into_sheet(filepath, vba_text, sheet_tab_name="Updates"):
    """
    Inject VBA into the *worksheet code module* for the given tab (default 'Updates').
    Saves macro-enabled copy (.xlsm). Requires Excel: Trust access to the VBA project object model.
    Returns (saved_path, error_or_None).
    """
    import os
    try:
        import win32com.client
    except Exception as e:
        return filepath, f"pywin32 not available: {e}"

    excel = None
    try:
        excel = win32com.client.dynamic.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb = excel.Workbooks.Open(os.path.abspath(filepath))

        # --- Find worksheet by tab name ---
        ws = None
        for sh in wb.Worksheets:
            if str(sh.Name).strip().lower() == str(sheet_tab_name).strip().lower():
                ws = sh
                break
        if ws is None:
            ws = wb.Worksheets(1)  # fallback: first sheet

        code_name = str(ws.CodeName).strip()
        if not code_name:
            # Fallback: Sheet1 if CodeName is missing/blank
            code_name = "Sheet1"

        comps = wb.VBProject.VBComponents

        # Try to get VB component by CodeName, fallback to Sheet1 explicitly
        try:
            vb_comp = comps.Item(code_name)
        except Exception:
            try:
                vb_comp = comps.Item("Sheet1")
            except Exception:
                existing = [f"{c.Name} (Type {c.Type})" for c in comps]
                raise RuntimeError(
                    f"Worksheet code module not found. Existing components: {existing}"
                )

        # Replace all VBA lines
        code_mod = vb_comp.CodeModule
        lines = code_mod.CountOfLines
        if lines and lines > 0:
            code_mod.DeleteLines(1, lines)
        code_mod.AddFromString(vba_text)

        # Save macro-enabled workbook
        macro_path = filepath.replace(".xlsx", ".xlsm")
        wb.SaveAs(os.path.abspath(macro_path), FileFormat=52)
        wb.Close(SaveChanges=True)
        excel.Quit()

        # remove original .xlsx
        if os.path.exists(filepath):
            try:
                os.remove(filepath)
            except Exception:
                pass

        return macro_path, None

    except Exception as e:
        try:
            if excel:
                excel.Quit()
        except Exception:
            pass
        return filepath, e


def parse_smart_tag(smart_tag_str):
    """
    Parse existing smart tag into dictionary of date fields.
    Example: "Updated On: 12/01/2024; Submitted Date: 11/15/2024; CPO Target: 01/05/2025; ..."
    Returns: {'updated_on': '12/01/2024', 'submitted_date': '11/15/2024', ...}
    """
    if pd.isna(smart_tag_str) or str(smart_tag_str).strip() == '':
        return {}
    
    result = {}
    parts = str(smart_tag_str).split(';')
    for part in parts:
        if ':' in part:
            key, value = part.split(':', 1)
            key = key.strip().lower().replace(' ', '_')
            value = value.strip()
            result[key] = value if value else None
    
    return result


def merge_pm_bulk_updates(master_file, root_pm_dir=None):
    """Merge PM bulk updates back into master report"""
    if root_pm_dir is None:
        root_pm_dir = PM_REPORTS_BASE_DIR

    """Recursively merge all PM Update Reports into master report using Equote CQT Integration ID as primary key."""
    import os
    import shutil
    from datetime import datetime
    from openpyxl import load_workbook
    import pandas as pd

    print("\n" + "=" * 80)
    print("PM BULK UPDATE MERGE-BACK - AUTO SCAN MODE")
    print("=" * 80)

    # --- Load master report ---
    print(f"\n[1/4] Loading master report: {master_file}...")
    
    try:
        df_master = pd.read_excel(master_file)
        print(f"  [OK] Loaded {len(df_master):,} master rows")
        
        # Clean PM Update Current tags before processing
        print(f"  -> Cleaning PM Update Current tags...")
        df_master = clean_pm_update_current_tags(df_master)
        
    except Exception as e:
        # Check if it's a corrupted file error
        if "not a zip file" in str(e).lower() or "badzipfile" in str(e).lower():
            print(f"  [ERROR] Master file appears to be corrupted: {e}")
            
            # Look for a backup file in Backups subdirectory
            master_dir, base_name = os.path.split(master_file)
            backup_dir = os.path.join(master_dir, "Backups")
            backup_file = os.path.join(backup_dir, f"backup_{base_name}")
            
            if os.path.exists(backup_file):
                print(f"  [RECOVERY] Found backup file: {os.path.basename(backup_file)}")
                print(f"  [RECOVERY] Restoring from backup...")
                try:
                    # Test the backup first
                    df_master = pd.read_excel(backup_file)
                    print(f"  [OK] Backup is valid, loaded {len(df_master):,} rows")
                    
                    # Copy backup to replace corrupted file
                    shutil.copy2(backup_file, master_file)
                    print(f"  [OK] Corrupted file replaced with backup")
                except Exception as backup_error:
                    print(f"  [ERROR] Backup file is also corrupted: {backup_error}")
                    print(f"  [ERROR] Cannot proceed - please restore from a known good file")
                    return False
            else:
                print(f"  [ERROR] No backup file found at: {backup_file}")
                print(f"  [ERROR] Please restore the master report from a known good file")
                return False
        else:
            # Some other error
            print(f"  [ERROR] Error reading master file: {e}")
            return False

    # --- Recursively find PM workbooks ---
    print(f"\n[2/4] Scanning for PM update workbooks under:\n  {root_pm_dir}")
    pm_files = []
    for current_dir, _, files in os.walk(root_pm_dir):
        for f in files:
            if f.lower().endswith(".xlsm") and f.startswith("CR_PM_Update_Report_"):
                pm_files.append(os.path.join(current_dir, f))

    print(f"  [OK] Found {len(pm_files):,} PM update workbook(s)")

    if len(pm_files) == 0:
        print("  [WARNING] No PM workbooks found — nothing to merge")
        return

    # --- Process each workbook ---
    print(f"\n[3/4] Processing PM workbooks...")
    total_files_processed = 0
    total_rows_updated = 0
    total_rows_with_new_dates = 0
    total_rows_with_stale_dates = 0
    unmatched_ids = []
    total_rows_skipped_owner = 0
    pm_statistics = {}  # Track per-PM: {pm_name: {'new': 0, 'stale': 0, 'total': 0}}
    
    # Create backup BEFORE processing (with retry logic for file locking)
    master_dir, base_name = os.path.split(master_file)
    backup_dir = os.path.join(master_dir, "Backups")
    os.makedirs(backup_dir, exist_ok=True)
    backup_file = os.path.join(backup_dir, f"backup_{base_name}")
    
    import time
    max_retries = 3
    for attempt in range(max_retries):
        try:
            shutil.copy2(master_file, backup_file)
            print(f"  [OK] Backup created: {os.path.relpath(backup_file, master_dir)}")
            break
        except PermissionError as e:
            if attempt < max_retries - 1:
                print(f"  [WARNING] File locked (attempt {attempt + 1}/{max_retries}), retrying in 2 seconds...")
                time.sleep(2)
            else:
                print(f"  [ERROR] ERROR: Could not create backup after {max_retries} attempts")
                print(f"    Please close Excel and any other programs accessing: {master_file}")
                return False

    for file_path in pm_files:
        file_name = os.path.basename(file_path)
        
        # Extract PM name from file path for statistics
        # Path format: .../Sub-Project/Director/PM Name/CR_PM_Update_Report_PM_Name.xlsm
        pm_name = os.path.basename(os.path.dirname(file_path))
        if pm_name not in pm_statistics:
            pm_statistics[pm_name] = {'new': 0, 'stale': 0, 'total': 0}
        
        print(f"  -> Reading {file_name} ...")
        try:
            df_pm = pd.read_excel(file_path)

            # Required columns (core fields that must exist)
            required_fields = [
                'Current Update: eQuote Submitted Date per PM', 'Current Update: CPO Expected Date per PM', 
                'Current Update: Date of Latest MS to be actualized per PM',
                'Current Update: PM Review ETA', 'Current Update: Invoice ETA per PM',
                'Note', 'Updated'
            ]
            
            # Optional columns (new fields, may not exist in old workbooks)
            optional_fields = ['CxS Fcst', 'CxC Fcst']
            
            # All fields to check for input
            all_input_fields = required_fields + [col for col in optional_fields if col in df_pm.columns]

            if not all(col in df_pm.columns for col in required_fields):
                print(f"    [WARNING] Missing required helper columns — skipped")
                continue

            has_input = df_pm[all_input_fields].notna().any(axis=1)
            df_pm_filled = df_pm[has_input].copy()

            if len(df_pm_filled) == 0:
                print(f"    [WARNING] No filled rows — skipped")
                continue

            total_files_processed += 1
            print(f"    Found {len(df_pm_filled):,} filled record(s)")

            for _, row in df_pm_filled.iterrows():
                equote_id = row.get('Equote CQT Integration ID Or Quote ID')
                if pd.isna(equote_id):
                    continue

                # --- Find master row first to get actual dates and CR Status ---
                mask = df_master['Equote CQT Integration ID Or Quote ID'] == equote_id
                if not mask.any():
                    unmatched_ids.append(equote_id)
                    continue

                # Get master row data
                master_row = df_master[mask].iloc[0]
                cr_status = master_row.get('CR Status_Current')
                
                # ===================================================================
                # ACTION OWNER PAIRING - Validate PM is authorized for this CR
                # ===================================================================
                # Primary: Check "Action Owner from previous week's meeting" on master
                # Fallback: If Action Owner is empty, allow via "PM Assignment" match
                action_owner_raw = master_row.get("Action Owner from previous week's meeting", '')
                action_owner_str = str(action_owner_raw).strip() if pd.notna(action_owner_raw) else ''
                
                if action_owner_str and action_owner_str.lower() != 'nan':
                    # Action Owner exists on master - PM must be listed in it
                    if pm_name not in action_owner_str:
                        # Also check individual parts for combined PM names (e.g. "Alice/Bob")
                        pm_parts = [p.strip() for p in pm_name.split('/')]
                        if not any(part in action_owner_str for part in pm_parts):
                            total_rows_skipped_owner += 1
                            continue
                else:
                    # Action Owner is empty - fall back to PM Assignment
                    master_pm_raw = master_row.get('PM Assignment', '')
                    master_pm_str = str(master_pm_raw).strip() if pd.notna(master_pm_raw) else ''
                    if master_pm_str and master_pm_str.lower() != 'nan':
                        if pm_name not in master_pm_str:
                            pm_parts = [p.strip() for p in pm_name.split('/')]
                            if not any(part in master_pm_str for part in pm_parts):
                                total_rows_skipped_owner += 1
                                continue
                # ===================================================================
                
                # Get allowed tags for this CR Status
                allowed_tags = get_allowed_tags_for_status(cr_status)
                
                # ===================================================================
                # DETECT STATUS CHANGE - Clear Updated On date if status changed
                # ===================================================================
                # Parse previous smart tag to check if we had a previous status
                previous_tag_str = master_row.get('PM Update Current', '')
                previous_parsed = parse_smart_tag(previous_tag_str) if previous_tag_str else {}
                
                # Detect status change by checking if the allowed_tags structure changed
                # This is a proxy for "did the status change to a different category"
                status_changed = False
                if previous_tag_str and previous_tag_str.strip():
                    # Get what fields existed in the previous tag
                    previous_fields = set(previous_parsed.keys())
                    
                    # Get what fields are allowed now
                    current_allowed = set(allowed_tags)
                    
                    # Check for significant field changes that indicate status change
                    # Key indicators: CPO Target -> MS Actual, CPO Target -> Invoice, etc.
                    significant_fields = {'cpo_target', 'ms_actual_target', 'cqt_approval_date_target', 'invoice/receipt_target'}
                    
                    # If we had a significant field before but don't have it now (or vice versa),
                    # and we now have a different significant field, status changed
                    prev_significant = previous_fields.intersection(significant_fields)
                    current_significant = current_allowed.intersection({'cpo_target', 'ms_actual', 'cqt_approval', 'invoice_receipt'})
                    
                    # Status changed if we're tracking different milestone types
                    if prev_significant and current_significant and prev_significant != current_significant:
                        status_changed = True
                
                # ===================================================================


                # --- Build Smart Tag text (status-filtered) ---
                
                # Collect notes that should be moved from date fields
                extra_notes = []
                
                def validate_and_format_date(value, field_name):
                    """
                    Validates that value is a pure date. If it contains text/stories,
                    extracts the date and returns the text separately for Notes.
                    Returns: (formatted_date_string, extra_note_text)
                    """
                    import re  # Import at the top of function
                    
                    if pd.isna(value) or str(value).strip() == "":
                        return "", ""
                    
                    value_str = str(value).strip()
                    
                    # Reject time-only strings like "00:00:00" - just discard them entirely
                    if re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', value_str):
                        return "", ""
                    
                    # Try to parse as pure date first
                    try:
                        parsed_date = pd.to_datetime(value)
                        formatted = parsed_date.strftime("%m/%d/%Y")
                        # Check if original value was just a date (no extra text)
                        # If original has more than 15 chars, it's probably not just a date
                        if len(value_str) <= 15:
                            return formatted, ""
                    except:
                        pass
                    
                    # If we get here, it's not a pure date
                    # Try to extract any dates from the text using regex
                    date_patterns = [
                        r'\b(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})\b',  # MM/DD/YYYY or MM-DD-YYYY
                        r'\b(\d{4}[/-]\d{1,2}[/-]\d{1,2})\b',    # YYYY-MM-DD
                    ]
                    
                    found_date = ""
                    remaining_text = value_str
                    
                    for pattern in date_patterns:
                        match = re.search(pattern, value_str)
                        if match:
                            date_str = match.group(1)
                            try:
                                parsed = pd.to_datetime(date_str)
                                found_date = parsed.strftime("%m/%d/%Y")
                                # Remove the date from the text
                                remaining_text = value_str.replace(date_str, '').strip()
                                # Clean up extra punctuation
                                remaining_text = re.sub(r'^[,;:\s-]+|[,;:\s-]+$', '', remaining_text)
                                break
                            except:
                                continue
                    
                    # If no valid date found, treat entire value as note
                    if not found_date:
                        remaining_text = value_str
                    
                    # If there's remaining text, add it to notes with field context
                    # BUT skip if remaining text is just a time-only string like "00:00:00"
                    if remaining_text and remaining_text.lower() != 'nan':
                        # Check if remaining text is time-only garbage
                        if not re.match(r'^\d{1,2}:\d{2}(:\d{2})?$', remaining_text.strip()):
                            return found_date, f"[{field_name}] {remaining_text}"
                    
                    return found_date, ""

                # Validate all PM-enterable date fields (NOT Updated On - it's auto-generated)
                # Updated On should always be clean since it's system-generated
                updated_raw = row.get('Updated')
                if pd.isna(updated_raw) or str(updated_raw).strip() == "":
                    # Updated field is empty - check if PM entered any forecast dates
                    # If they did, auto-populate with today's date (macro wasn't active)
                    has_forecast_input = any([
                        pd.notna(row.get('eQuote Submittal Date')) and str(row.get('eQuote Submittal Date')).strip(),
                        pd.notna(row.get('CPO Target')) and str(row.get('CPO Target')).strip(),
                        pd.notna(row.get('MS Actual Target')) and str(row.get('MS Actual Target')).strip(),
                        pd.notna(row.get('PM CQT Approval Date Target')) and str(row.get('PM CQT Approval Date Target')).strip(),
                        pd.notna(row.get('Invoice/Receipt Target')) and str(row.get('Invoice/Receipt Target')).strip(),
                        pd.notna(row.get('Note')) and str(row.get('Note')).strip(),
                        ('CxS Fcst' in row.index and pd.notna(row.get('CxS Fcst')) and str(row.get('CxS Fcst')).strip()),
                        ('CxC Fcst' in row.index and pd.notna(row.get('CxC Fcst')) and str(row.get('CxC Fcst')).strip()),
                    ])
                    
                    if has_forecast_input:
                        # PM entered data but macro didn't populate Updated - use today's date
                        updated = datetime.now().strftime("%m/%d/%Y")
                    else:
                        updated = ""
                else:
                    try:
                        updated = pd.to_datetime(updated_raw).strftime("%m/%d/%Y")
                    except:
                        updated = str(updated_raw)  # Fallback if parse fails
                
                submitted, note_submitted = validate_and_format_date(row.get('Current Update: eQuote Submitted Date per PM'), 'Submitted Date')
                if note_submitted:
                    extra_notes.append(note_submitted)
                
                # For specific CR statuses, use S2Q Submitted Date or [SW]Contract Creation Date
                # if PM didn't provide a submitted date
                cr_status_str = str(cr_status)
                should_populate_submitted = (
                    'CPO Pending' in cr_status_str or
                    'TMO cancelled CPO line(s)' in cr_status_str or
                    'TMO to modify CPO line with the True down value' in cr_status_str
                )
                
                if should_populate_submitted and not submitted:
                    # Priority 1: S2Q Submitted Date from master
                    s2q_submitted = master_row.get('[S2Q]Submitted Date')  # From S2Q dataflow
                    if pd.notna(s2q_submitted):
                        submitted, _ = validate_and_format_date(s2q_submitted, 'Submitted Date')
                    
                    # Priority 2: [SW]Contract Creation Date from master
                    if not submitted:
                        sw_contract = master_row.get('[SW]Contract Creation Date')
                        if pd.notna(sw_contract):
                            submitted, _ = validate_and_format_date(sw_contract, 'Submitted Date')
                
                cpo, note_cpo = validate_and_format_date(row.get('Current Update: CPO Expected Date per PM'), 'CPO Target')
                if note_cpo:
                    extra_notes.append(note_cpo)
                
                ms_actual, note_ms = validate_and_format_date(row.get('Current Update: Date of Latest MS to be actualized per PM'), 'MS Actual Target')
                if note_ms:
                    extra_notes.append(note_ms)
                
                cqt_approval, note_cqt = validate_and_format_date(row.get('Current Update: PM Review ETA'), 'CQT Approval')
                if note_cqt:
                    extra_notes.append(note_cqt)
                
                invoice, note_invoice = validate_and_format_date(row.get('Current Update: Invoice ETA per PM'), 'Invoice/Receipt')
                if note_invoice:
                    extra_notes.append(note_invoice)
                
                # Optional Cx forecast columns (may not exist in older workbooks)
                if 'CxS Fcst' in row.index:
                    cxs_fcst, note_cxs = validate_and_format_date(row.get('CxS Fcst'), 'CxS Fcst')
                    if note_cxs:
                        extra_notes.append(note_cxs)
                else:
                    cxs_fcst = ""
                
                if 'CxC Fcst' in row.index:
                    cxc_fcst, note_cxc = validate_and_format_date(row.get('CxC Fcst'), 'CxC Fcst')
                    if note_cxc:
                        extra_notes.append(note_cxc)
                else:
                    cxc_fcst = ""
                
                # Get actual dates from master (these should already be clean)
                cx_start_actual, _ = validate_and_format_date(master_row.get('Cx Start Date'), 'CxS Actual')
                cx_complete_actual, _ = validate_and_format_date(master_row.get('CX Complete as per Project'), 'CxC Actual')
                
                # Combine original note with any extracted text from date fields
                note_text = str(row.get('Note')).strip() if pd.notna(row.get('Note')) else ""
                if extra_notes:
                    if note_text:
                        note_text = note_text + "; " + "; ".join(extra_notes)
                    else:
                        note_text = "; ".join(extra_notes)

                # ===================================================================
                # COMPARE WITH PREVIOUS DATES TO TRACK NEW vs STALE UPDATES
                # ===================================================================
                previous_tag_str = master_row.get('PM Update Current', '')
                previous_dates = parse_smart_tag(previous_tag_str)
                
                # Track how many fields have new/changed values
                new_field_count = 0
                
                # Compare each date field (only check fields PM actually entered)
                if submitted and submitted != previous_dates.get('submitted_date'):
                    new_field_count += 1
                
                if cpo and cpo != previous_dates.get('cpo_target'):
                    new_field_count += 1
                
                if ms_actual and ms_actual != previous_dates.get('ms_actual_target'):
                    new_field_count += 1
                
                if cqt_approval and cqt_approval != previous_dates.get('cqt_approval_date_target'):
                    new_field_count += 1
                
                if invoice and invoice != previous_dates.get('invoice/receipt_target'):
                    new_field_count += 1
                
                if cxs_fcst and cxs_fcst != previous_dates.get('cxs_f'):
                    new_field_count += 1
                
                if cxc_fcst and cxc_fcst != previous_dates.get('cxc_f'):
                    new_field_count += 1
                
                # Determine if this is a NEW update or just stale data
                is_new_update = (new_field_count > 0)
                
                # Update statistics
                if is_new_update:
                    total_rows_with_new_dates += 1
                    pm_statistics[pm_name]['new'] += 1
                else:
                    total_rows_with_stale_dates += 1
                    pm_statistics[pm_name]['stale'] += 1
                
                pm_statistics[pm_name]['total'] += 1
                # ===================================================================

                # ===================================================================
                # KEEP LATER DATE - Only apply PM date if >= master's existing date
                # ===================================================================
                def keep_later_date(new_date_str, prev_date_str):
                    """Compare two MM/DD/YYYY date strings, return the later one."""
                    if not new_date_str:
                        return prev_date_str or ""
                    if not prev_date_str:
                        return new_date_str
                    try:
                        new_dt = pd.to_datetime(new_date_str)
                        prev_dt = pd.to_datetime(prev_date_str)
                        return new_date_str if new_dt >= prev_dt else prev_date_str
                    except:
                        return new_date_str  # fallback to PM value if parse fails

                submitted = keep_later_date(submitted, previous_dates.get('submitted_date', ''))
                cpo = keep_later_date(cpo, previous_dates.get('cpo_target', ''))
                ms_actual = keep_later_date(ms_actual, previous_dates.get('ms_actual_target', ''))
                cqt_approval = keep_later_date(cqt_approval, previous_dates.get('cqt_approval_date_target', ''))
                invoice = keep_later_date(invoice, previous_dates.get('invoice/receipt_target', ''))
                cxs_fcst = keep_later_date(cxs_fcst, previous_dates.get('cxs_f', ''))
                cxc_fcst = keep_later_date(cxc_fcst, previous_dates.get('cxc_f', ''))
                updated = keep_later_date(updated, previous_dates.get('updated_on', ''))
                # ===================================================================

                # Build tag_parts based on allowed tags for this status
                tag_parts = []
                
                # Updated On - always included if in allowed_tags
                if 'updated_on' in allowed_tags:
                    # If status changed, clear the Updated On date (reset to empty)
                    if status_changed:
                        tag_parts.append("Updated On:")
                    else:
                        tag_parts.append(f"Updated On: {updated}" if updated else "Updated On:")
                
                # Submitted Date
                if 'submitted_date' in allowed_tags and submitted:
                    tag_parts.append(f"Submitted Date: {submitted}")
                
                # CPO Target
                if 'cpo_target' in allowed_tags and cpo:
                    tag_parts.append(f"CPO Target: {cpo}")
                
                # MS Actual Target
                if 'ms_actual' in allowed_tags and ms_actual:
                    tag_parts.append(f"MS Actual Target: {ms_actual}")
                
                # CQT Approval Date Target
                if 'cqt_approval' in allowed_tags and cqt_approval:
                    tag_parts.append(f"CQT Approval Date Target: {cqt_approval}")
                
                # Invoice/Receipt Target
                if 'invoice_receipt' in allowed_tags and invoice:
                    tag_parts.append(f"Invoice/Receipt Target: {invoice}")
                
                # CxS and CxC - Priority: Actuals over Forecasts (only if 'cxs' or 'cxc' in allowed_tags)
                if 'cxs' in allowed_tags:
                    if cx_start_actual:
                        tag_parts.append(f"CxS A: {cx_start_actual}")
                    elif cxs_fcst:
                        tag_parts.append(f"CxS F: {cxs_fcst}")
                
                if 'cxc' in allowed_tags:
                    if cx_complete_actual:
                        tag_parts.append(f"CxC A: {cx_complete_actual}")
                    elif cxc_fcst:
                        tag_parts.append(f"CxC F: {cxc_fcst}")
                
                # Note - always included if in allowed_tags
                if 'note' in allowed_tags:
                    tag_parts.append(f"Note: {note_text}")

                smart_tag = '; '.join(tag_parts)

                # --- Update master row with smart tag ---
                df_master.loc[mask, 'PM Update Current'] = smart_tag
                total_rows_updated += mask.sum()

            print(f"    [OK] Processed {len(df_pm_filled):,} update rows")

        except Exception as e:
            print(f"    [ERROR] Error processing {file_name}: {e}")

    # ============================================================================
    # SAVE MERGED MASTER REPORT
    # ============================================================================
    print(f"\n[4/4] Saving merged master report...")
    
    # ============================================================================
    # DEDUPLICATE MASTER BEFORE SAVING
    # ============================================================================
    if 'Equote CQT Integration ID Or Quote ID' in df_master.columns:
        rows_before_dedup = len(df_master)
        df_master = df_master.drop_duplicates(subset=['Equote CQT Integration ID Or Quote ID'], keep='last')
        rows_after_dedup = len(df_master)
        duplicates_removed = rows_before_dedup - rows_after_dedup
        if duplicates_removed > 0:
            print(f"  [WARNING] Removed {duplicates_removed:,} duplicate rows before saving")
        else:
            print(f"  [OK] No duplicates found")
    
    df_master.to_excel(master_file, index=False, sheet_name='CR Status Report')

    wb = load_workbook(master_file)
    ws = wb.active
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = 'A2'
    wb.save(master_file)

    print(f"  [OK] Master report updated and saved")
    print(f"\n" + "=" * 80)
    print(f"[OK] MERGE COMPLETE")
    print(f"=" * 80)
    print(f"  Total Summary:")
    print(f"    - {total_files_processed:,} PM workbook(s) processed")
    print(f"    - {total_rows_updated:,} row(s) updated in master")
    if total_rows_skipped_owner > 0:
        print(f"    - {total_rows_skipped_owner:,} row(s) skipped (PM not in Action Owner)")
    
    if total_rows_updated > 0:
        new_percentage = (total_rows_with_new_dates / total_rows_updated * 100)
        print(f"    - {total_rows_with_new_dates:,} row(s) with NEW dates ({new_percentage:.1f}% update rate)")
        print(f"    - {total_rows_with_stale_dates:,} row(s) with no changes (stale data)")
    
    # Per-PM breakdown
    if pm_statistics:
        print(f"\n  Per-PM Update Summary:")
        
        # Sort PMs - show those with no new updates first (warnings), then others alphabetically
        pms_with_no_new = []
        pms_with_updates = []
        
        for pm_name, stats in pm_statistics.items():
            if stats['total'] > 0:
                if stats['new'] == 0:
                    pms_with_no_new.append((pm_name, stats))
                else:
                    pms_with_updates.append((pm_name, stats))
        
        # Show warnings first
        for pm_name, stats in sorted(pms_with_no_new):
            print(f"    [WARNING] {pm_name}: {stats['total']} updates (0 NEW, {stats['stale']} stale) - NO NEW DATA!")
        
        # Then show active PMs
        for pm_name, stats in sorted(pms_with_updates):
            print(f"    [OK] {pm_name}: {stats['total']} updates ({stats['new']} NEW, {stats['stale']} stale)")
        
        # Action summary
        if pms_with_no_new:
            print(f"\n  Action Required:")
            print(f"    - Follow up with {len(pms_with_no_new)} PM(s) who submitted no new updates")

    # --- Optional: log unmatched IDs ---
    if unmatched_ids:
        unmatched_log = "unmatched_pm_ids.csv"
        pd.DataFrame({'Unmatched_Equote_IDs': unmatched_ids}).to_csv(unmatched_log, index=False)
        print(f"    - {len(unmatched_ids):,} unmatched Equote IDs logged to {unmatched_log}")



# ============================================================================
# UPDATE ALL PM REPORTS
# ============================================================================

# Add this at the top of the file with other configurations (around line 100)
PROJECT_QUERY_MAPPING = {
    'Small Cell': ['Small Cell Hub', 'Small Cell Node'],
    'NTM_General': ['NTM', 'General']
}

def generate_pm_m_query(pm_name: str, sub_project: str, workspace_id: str, dataflow_id: str, template_formula: str = None, all_pm_names: list = None) -> str:
    """Generate Power Query M code for a specific PM and Sub-Project combination.
    
    If template_formula is provided, the column selection/reorder/type steps are 
    extracted from the template rather than hardcoded, so the template is the single 
    source of truth for column structure.
    
    If all_pm_names is provided, the fallback to PM Assignment only triggers when
    the Action Owner doesn't match ANY known PM (not just this PM). This prevents
    duplication when a different PM is the Action Owner.
    """
    
    # Split PM name on "/" to handle combined PMs (e.g., "Anthony Malhotra/Johnny Hill")
    individual_pms = [pm.strip() for pm in pm_name.split('/')]
    
    # Helper: build Action Owner condition for a single PM name
    # Checks each name part individually so "Tim" matches within "Timothy"
    action_owner_col = '[#"Action Owner from previous week\'s meeting"]'
    
    def build_action_owner_check(single_pm_name):
        """Build M condition that checks each word of PM name against Action Owner.
        e.g. 'Tim Bloomquist' -> Text.Contains(..., 'Tim') and Text.Contains(..., 'Bloomquist')
        This handles nickname variations (Tim/Timothy, Mike/Michael, etc.)"""
        name_parts = single_pm_name.split()
        if len(name_parts) > 1:
            part_checks = " and ".join([f'Text.Contains({action_owner_col}, "{part}")' for part in name_parts])
            return f"({part_checks})"
        else:
            return f'Text.Contains({action_owner_col}, "{single_pm_name}")'
    
    # Build "any known PM owns this" check using last names from all PMs
    # When Action Owner contains a recognized PM's last name, fallback to PM Assignment is blocked
    any_known_pm_check = None
    if all_pm_names:
        # Extract unique last names from all PM names (split "/" combos first)
        all_last_names = set()
        for pm in all_pm_names:
            for individual in pm.split('/'):
                parts = individual.strip().split()
                if parts:
                    all_last_names.add(parts[-1])

        if all_last_names:
            last_name_checks = " or ".join([f'Text.Contains({action_owner_col}, "{ln}")' for ln in sorted(all_last_names)])
            any_known_pm_check = f"({last_name_checks})"

    # Build "other known PMs" check - last names belonging to PMs NOT in this workbook's pair.
    # Used in PRIMARY to prevent stealing rows where a different PM is also named as action owner.
    # e.g. Action Owner "Shronda McDaniel/Ajay Singh" should NOT appear in Molly/Ajay workbook
    # even though it contains "Ajay Singh".
    other_pm_check = None
    if all_pm_names:
        current_last_names = {p.strip().split()[-1] for p in individual_pms if p.strip().split()}
        other_last_names = set()
        for pm in all_pm_names:
            for individual in pm.split('/'):
                parts = individual.strip().split()
                if parts:
                    last_name = parts[-1]
                    if last_name not in current_last_names:
                        other_last_names.add(last_name)
        if other_last_names:
            other_checks = " or ".join([f'Text.Contains({action_owner_col}, "{ln}")' for ln in sorted(other_last_names)])
            other_pm_check = f"({other_checks})"
    
    # Build PM filter conditions for the smart filtering logic
    # This handles both "Action Owner from previous week's meeting" (primary) 
    # and "PM Assignment" (fallback) columns
    if len(individual_pms) > 1:
        # Multiple PMs: Build OR conditions for both Action Owner and PM Assignment
        action_owner_conditions = " or ".join([build_action_owner_check(pm) for pm in individual_pms])
        # Match the full combined name first (e.g. "Alice/Bob"), then individual names as fallback
        pm_assignment_conditions = " or ".join(
            [f'[PM Assignment] = "{pm_name}"'] +
            [f'[PM Assignment] = "{pm}"' for pm in individual_pms]
        )
        
        # Build the primary exclusion clause if we know other PMs' last names
        primary_exclusion = f" and not {other_pm_check}" if other_pm_check else ""

        if any_known_pm_check:
            # Fallback only when Action Owner is null/empty OR doesn't match ANY known PM
            pm_filter_step = f"""#"Filtered by PM" = Table.SelectRows(CR_Status_Report_PM_, each
        // PRIMARY: Action Owner contains any of the PM names (word-by-word match for nickname support)
        // and does NOT contain a name belonging to a different known PM
        (
            {action_owner_col} <> null and
            {action_owner_col} <> "" and
            ({action_owner_conditions}){primary_exclusion}
        )
        or
        // FALLBACK: PM Assignment matches AND Action Owner is empty or not a recognized PM
        (
            ({pm_assignment_conditions})
            and (
                {action_owner_col} = null or
                {action_owner_col} = "" or
                not {any_known_pm_check}
            )
        )
    )"""
        else:
            # No PM list available - fall back to null/empty check only
            pm_filter_step = f"""#"Filtered by PM" = Table.SelectRows(CR_Status_Report_PM_, each
        // PRIMARY: Action Owner contains any of the PM names (word-by-word match for nickname support)
        (
            {action_owner_col} <> null and
            {action_owner_col} <> "" and
            ({action_owner_conditions})
        )
        or
        // FALLBACK: Action Owner is empty/null -> use PM Assignment
        (
            ({action_owner_col} = null or {action_owner_col} = "")
            and ({pm_assignment_conditions})
        )
    )"""
    else:
        # Single PM: Standard filter with Action Owner priority, PM Assignment fallback
        action_owner_check = build_action_owner_check(pm_name)
        
        # Build the primary exclusion clause if we know other PMs' last names
        primary_exclusion = f" and not {other_pm_check}" if other_pm_check else ""

        if any_known_pm_check:
            pm_filter_step = f"""#"Filtered by PM" = Table.SelectRows(CR_Status_Report_PM_, each
        // PRIMARY: Action Owner contains the PM name (word-by-word match for nickname support)
        // and does NOT contain a name belonging to a different known PM
        (
            {action_owner_col} <> null and
            {action_owner_col} <> "" and
            {action_owner_check}{primary_exclusion}
        )
        or
        // FALLBACK: PM Assignment matches AND Action Owner is empty or not a recognized PM
        (
            [PM Assignment] = "{pm_name}"
            and (
                {action_owner_col} = null or
                {action_owner_col} = "" or
                not {any_known_pm_check}
            )
        )
    )"""
        else:
            pm_filter_step = f"""#"Filtered by PM" = Table.SelectRows(CR_Status_Report_PM_, each
        // PRIMARY: Action Owner contains the PM name (word-by-word match for nickname support)
        (
            {action_owner_col} <> null and
            {action_owner_col} <> "" and
            {action_owner_check}
        )
        or
        // FALLBACK: Action Owner is empty/null -> use PM Assignment
        (
            ({action_owner_col} = null or {action_owner_col} = "")
            and [PM Assignment] = "{pm_name}"
        )
    )"""
    
    # Extract post-filter steps (column selection, reorder, types) from template
    import re
    post_filter_steps = None
    if template_formula:
        # Find everything from #"Removed unwanted columns" to end of query
        marker = '#"Removed unwanted columns"'
        idx = template_formula.find(marker)
        if idx != -1:
            post_filter_steps = template_formula[idx:]
            # Find what step the Table.SelectColumns references (e.g., #"Filtered Rows")
            # so we can replace it with our sub-project filter step
            ref_match = re.search(r'Table\.SelectColumns\(\s*([^,]+?)\s*,', post_filter_steps)
            if ref_match:
                template_filter_ref = ref_match.group(1).strip()
            else:
                post_filter_steps = None  # Can't determine reference, skip
    
    # Determine last filter step name based on project type
    if sub_project in PROJECT_QUERY_MAPPING:
        actual_projects = PROJECT_QUERY_MAPPING[sub_project]
        project_conditions = " or ".join([f'[#"Sub-Project"] = "{proj}"' for proj in actual_projects])
        last_filter_step = '#"Filtered by Projects"'
        sub_project_line = f'#"Filtered by Projects" = Table.SelectRows(#"Filtered by PM", each ({project_conditions}))'
    else:
        last_filter_step = '#"Filtered by Sub-Project"'
        sub_project_line = f'#"Filtered by Sub-Project" = Table.SelectRows(#"Filtered by PM", each ([#"Sub-Project"] = "{sub_project}"))'
    
    if post_filter_steps:
        # Replace the template's filter reference with our last filter step
        adjusted_steps = post_filter_steps.replace(template_filter_ref, last_filter_step)
        
        return f"""let
    Source = PowerPlatform.Dataflows(null),
    Workspaces = Source{{[Id="Workspaces"]}}[Data],
    #"{workspace_id}" = Workspaces{{[workspaceId="{workspace_id}"]}}[Data],
    #"{dataflow_id}" = #"{workspace_id}"{{[dataflowId="{dataflow_id}"]}}[Data],
    CR_Status_Report_PM_ = #"{dataflow_id}"{{[entity="CR_Status_Report_PM",version=""]}}[Data],
    {pm_filter_step},
    {sub_project_line},
    {adjusted_steps}"""
    else:
        # Fallback: no column restriction (template not available or couldn't parse)
        print(f"  [WARNING] Could not extract column steps from template - query will have all columns")
        return f"""let
    Source = PowerPlatform.Dataflows(null),
    Workspaces = Source{{[Id="Workspaces"]}}[Data],
    #"{workspace_id}" = Workspaces{{[workspaceId="{workspace_id}"]}}[Data],
    #"{dataflow_id}" = #"{workspace_id}"{{[dataflowId="{dataflow_id}"]}}[Data],
    CR_Status_Report_PM_ = #"{dataflow_id}"{{[entity="CR_Status_Report_PM",version=""]}}[Data],
    {pm_filter_step},
    {sub_project_line}
in
    {last_filter_step}
"""


def initialize_excel_com():
    """
    Initialize Excel COM connection with proper error handling and cleanup.
    Returns Excel.Application object or None on failure.
    """
    import pythoncom
    import win32com.client as win32
    
    try:
        # Initialize COM
        pythoncom.CoInitialize()
        
        # Use dynamic dispatch to avoid gen_py cache issues
        # This is more robust after cache clearing
        excel = win32.dynamic.Dispatch('Excel.Application')
        excel.Visible = False
        excel.DisplayAlerts = False
        
        return excel
        
    except Exception as e:
        print(f"  [ERROR] Failed to initialize Excel: {e}")
        # Clean up COM on error
        try:
            pythoncom.CoUninitialize()
        except:
            pass
        return None


def read_template_query_formula(excel):
    """
    Read the CR_Status_Report query formula from the PM workbook template.
    Opens the template via the provided Excel COM instance, reads the formula, 
    and closes without saving. Returns the formula string or None.
    """
    import time
    
    if not PM_REPORT_TEMPLATE or not os.path.exists(PM_REPORT_TEMPLATE):
        print(f"  [WARNING] PM report template not found: {PM_REPORT_TEMPLATE}")
        return None
    
    max_retries = 3
    for attempt in range(max_retries):
        try:
            # Give Excel COM time to be fully ready
            time.sleep(3)
            
            wb = excel.Workbooks.Open(os.path.abspath(PM_REPORT_TEMPLATE))
            if wb is None:
                print(f"  [WARNING] Could not open template: {PM_REPORT_TEMPLATE}")
                return None
            
            formula = None
            for q in wb.Queries:
                if q.Name == "CR_Status_Report":
                    formula = q.Formula
                    break
            
            wb.Close(SaveChanges=False)
            
            if formula:
                print(f"  [OK] Read query formula from template")
            else:
                print(f"  [WARNING] CR_Status_Report query not found in template")
            
            return formula
        except Exception as e:
            try:
                wb.Close(SaveChanges=False)
            except:
                pass
            
            if attempt < max_retries - 1:
                print(f"  [WARNING] Template read attempt {attempt + 1}/{max_retries} failed: {e}")
                print(f"  -> Retrying in 5 seconds...")
                time.sleep(5)
            else:
                print(f"  [WARNING] Could not read template query after {max_retries} attempts: {e}")
                return None


def create_missing_pm_reports(master_file=None):
    """Create PM reports for all PM+Sub-Project combinations missing reports"""
    import time
    import glob
    import shutil
    
    print("\n" + "=" * 80)
    print("CREATE MISSING PM REPORTS (BY PM + SUB-PROJECT)")
    print("=" * 80)
    
    # Read Market Contacts mapping
    print(f"\n[1/4] Reading PM mapping from Market Contacts file...")
    try:
        df_mapping = parse_market_contacts_to_pm_mapping()
    except Exception as e:
        print(f"\n[ERROR] ERROR: Could not read Market Contacts file")
        print(f"  {e}")
        return False
    
    total_combinations = len(df_mapping)
    print(f"  [OK] Found {total_combinations:,} unique PM+Sub-Project combination(s)")
    
    # Find existing PM report files
    print(f"\n[2/4] Scanning for existing PM reports...")
    search_pattern = os.path.join(PM_REPORTS_BASE_DIR, "*", "*", "*", "CR_PM_Update_Report_*.xlsm")
    existing_report_files = glob.glob(search_pattern)
    
    # Build set of existing (PM, Sub-Project) combinations from filenames
    existing_combinations = set()
    for file_path in existing_report_files:
        pm_name = os.path.basename(os.path.dirname(file_path))
        
        # Extract sub-project from path (grandparent directory of PM folder)
        sub_project = os.path.basename(os.path.dirname(os.path.dirname(os.path.dirname(file_path))))
        
        existing_combinations.add((pm_name, sub_project))
    
    print(f"  [OK] Found {len(existing_combinations):,} existing PM+Sub-Project report(s)")
    
    # Determine missing combinations
    missing_combinations = []
    for _, row in df_mapping.iterrows():
        pm = row['PM']
        sub_project = row['Sub-Project']
        pm_safe = sanitize_pm_name_for_path(pm)
        
        if (pm_safe, sub_project) not in existing_combinations:
            missing_combinations.append(row)
    
    if not missing_combinations:
        print(f"\n[OK] All PM+Sub-Project combinations have reports!")
        return True
    
    print(f"\n[3/4] Identified {len(missing_combinations):,} missing combination(s)")
    
    # Check master for CR counts
    master_file_exists = False
    df_master = None
    if master_file is None:
        master_file = find_most_recent_cr_report()
        if not master_file:
            master_file = OUTPUT_FILE
    
    if os.path.exists(master_file):
        try:
            df_master = pd.read_excel(master_file)
            if 'PM Assignment' in df_master.columns and 'Sub-Project' in df_master.columns:
                master_file_exists = True
        except Exception as e:
            # Check if it's a corrupted file
            if "not a zip file" in str(e).lower() or "badzipfile" in str(e).lower():
                print(f"\n[WARNING] Master file appears corrupted: {os.path.basename(master_file)}")
                print(f"  -> CR counts will not be shown (reports will still be created)")
            else:
                print(f"\n[WARNING] Could not read master file: {e}")
                print(f"  -> CR counts will not be shown (reports will still be created)")
            df_master = None
            master_file_exists = False
    
    # Initialize Excel
    print(f"\n[4/4] Creating missing PM reports...")
    
    if not os.path.exists(PM_REPORT_TEMPLATE):
        print(f"\n[ERROR] ERROR: PM report template not found: {PM_REPORT_TEMPLATE}")
        return False
    
    excel = initialize_excel_com()
    if not excel:
        print(f"\n[ERROR] ERROR: Failed to initialize Excel COM connection")
        print(f"  This is required to create and configure PM report workbooks")
        print(f"  Possible causes:")
        print(f"    - Excel is not installed")
        print(f"    - Excel is running with insufficient permissions")
        print(f"    - Windows COM security settings blocking automation")
        return False
    
    template_formula = read_template_query_formula(excel)
    all_pm_names = df_mapping['PM'].unique().tolist()
    
    success_count = 0
    error_count = 0
    
    for row in missing_combinations:
        pm_name = row['PM']
        sub_project = row['Sub-Project']
        director = row['PDs']
        
        pm_name_safe = sanitize_pm_name_for_path(pm_name)
        
        # Build folder structure: Sub-Project -> [Chris Anderson for AHLOB] -> Director -> PM
        project_folder = os.path.join(PM_REPORTS_BASE_DIR, sub_project)

        # Special hierarchy for AHLOB: Add Chris Anderson level
        if sub_project == "AHLOB Moderization":
            chris_anderson_folder = os.path.join(project_folder, "Chris Anderson")
            director_folder = os.path.join(chris_anderson_folder, director)
        else:
            director_folder = os.path.join(project_folder, director)

        pm_folder = os.path.join(director_folder, pm_name_safe)
        os.makedirs(pm_folder, exist_ok=True)
        
        # Determine if PM has multiple projects
        pm_project_count = len(df_mapping[df_mapping['PM'] == pm_name])
        if pm_project_count > 1:
            filename = f"CR_PM_Update_Report_{pm_name_safe.replace(' ', '_')}_{sub_project}.xlsm"
        else:
            filename = f"CR_PM_Update_Report_{pm_name_safe.replace(' ', '_')}.xlsm"
        
        pm_workbook = os.path.join(pm_folder, filename)
        
        # Copy template
        try:
            shutil.copy(PM_REPORT_TEMPLATE, pm_workbook)
        except Exception as e:
            print(f"  [ERROR] {pm_name} - {sub_project}: Failed to copy template - {e}")
            error_count += 1
            continue
        
        # Configure workbook
        max_retries = 3
        for attempt in range(max_retries):
            try:
                wb = excel.Workbooks.Open(os.path.abspath(pm_workbook))
                if wb is None:
                    raise Exception(f"Workbooks.Open() returned None - file may be locked or path invalid: {pm_workbook}")
                
                # Update query with PM AND Sub-Project filter
                for q in wb.Queries:
                    if q.Name == "CR_Status_Report":
                        q.Formula = generate_pm_m_query(
                            pm_name,
                            sub_project,
                            POWERBI_WORKSPACE_ID,
                            POWERBI_DATAFLOW_ID,
                            template_formula,
                            all_pm_names
                        )
                
                wb.RefreshAll()
                excel.CalculateUntilAsyncQueriesDone()
                wb.Save()
                wb.Close(SaveChanges=True)
                
                success_count += 1
                if master_file_exists:
                    cr_count = len(df_master[
                        (df_master['PM Assignment'] == pm_name) & 
                        (df_master['Sub-Project'] == sub_project)
                    ])
                    print(f"  [OK] {pm_name} - {sub_project} ({cr_count:,} CRs)")
                else:
                    print(f"  [OK] {pm_name} - {sub_project}")
                break
                
            except Exception as e:
                try:
                    wb.Close(SaveChanges=False)
                except:
                    pass
                
                if attempt < max_retries - 1:
                    time.sleep(8)
                    excel = initialize_excel_com()
                    if not excel:
                        error_count += 1
                        break
                else:
                    error_count += 1
                    print(f"  [ERROR] {pm_name} - {sub_project}: {e}")
                    break
        
        time.sleep(2)
    
    excel.Quit()
    
    print(f"\n[OK] CREATE MISSING REPORTS COMPLETE:")
    print(f"    - {success_count:,} report(s) created")
    if error_count > 0:
        print(f"    - {error_count:,} report(s) failed")
    
    return True


def update_all_pm_reports():
    """Generate/update individual PM reports for all PM+Sub-Project combinations"""
    import time
    import shutil
    
    print("\n" + "=" * 80)
    print("UPDATE ALL PM REPORTS (BY PM + SUB-PROJECT)")
    print("=" * 80)
    
    # Check if template exists
    if not os.path.exists(PM_REPORT_TEMPLATE):
        print(f"\n[ERROR] ERROR: PM report template not found: {PM_REPORT_TEMPLATE}")
        return False
    
    # Read mapping from Market Contacts file
    print(f"\n[1/3] Reading PM mapping from Market Contacts file...")
    try:
        df = parse_market_contacts_to_pm_mapping()
    except Exception as e:
        print(f"\n[ERROR] ERROR: Could not read Market Contacts file")
        print(f"  {e}")
        return False
    
    # Get unique (PM, Sub-Project, Director) combinations
    total_combinations = len(df)
    print(f"  [OK] Found {total_combinations:,} unique PM+Sub-Project combination(s)")
    
    # Show breakdown by PM
    pm_counts = df.groupby('PM').size()
    multi_project_pms = pm_counts[pm_counts > 1]
    if len(multi_project_pms) > 0:
        print(f"  -> {len(multi_project_pms)} PM(s) assigned to multiple projects:")
        for pm, count in multi_project_pms.items():
            projects = df[df['PM'] == pm]['Sub-Project'].unique()
            print(f"      {pm}: {list(projects)}")
    
    # Initialize Excel
    print(f"\n[2/3] Initializing Excel COM connection...")
    excel = initialize_excel_com()
    if not excel:
        return False
    print(f"  [OK] Excel initialized")
    
    template_formula = read_template_query_formula(excel)
    all_pm_names = df['PM'].unique().tolist()
    
    # Generate reports
    print(f"\n[3/3] Generating PM reports...")
    success_count = 0
    error_count = 0
    
    for idx, (_, row) in enumerate(df.iterrows()):
        sub_project = row["Sub-Project"].strip()
        director = row["PDs"].strip()
        pm_name = row["PM"].strip()
        
        # Sanitize PM name for Windows file paths
        pm_name_safe = sanitize_pm_name_for_path(pm_name)
        
        # Build folders: Sub-Project -> [Chris Anderson for AHLOB] -> Director -> PM
        project_folder = os.path.join(PM_REPORTS_BASE_DIR, sub_project)

        # Special hierarchy for AHLOB: Add Chris Anderson level
        if sub_project == "AHLOB Moderization":
            chris_anderson_folder = os.path.join(project_folder, "Chris Anderson")
            director_folder = os.path.join(chris_anderson_folder, director)
        else:
            director_folder = os.path.join(project_folder, director)

        pm_folder = os.path.join(director_folder, pm_name_safe)
        os.makedirs(pm_folder, exist_ok=True)
        
        # NEW: Include sub-project in filename for PMs with multiple projects
        pm_project_count = len(df[df['PM'] == pm_name])
        if pm_project_count > 1:
            # This PM has multiple projects - include project in filename
            filename = f"CR_PM_Update_Report_{pm_name_safe.replace(' ', '_')}_{sub_project}.xlsm"
        else:
            # Single project - original filename format
            filename = f"CR_PM_Update_Report_{pm_name_safe.replace(' ', '_')}.xlsm"
        
        pm_workbook = os.path.join(pm_folder, filename)
        
        # Copy template
        shutil.copy(PM_REPORT_TEMPLATE, pm_workbook)
        
        # Retry logic for COM errors
        max_retries = 3
        retry_delay = 5
        
        for attempt in range(max_retries):
            try:
                wb = excel.Workbooks.Open(os.path.abspath(pm_workbook))
                if wb is None:
                    raise Exception(f"Workbooks.Open() returned None - file may be locked or path invalid: {pm_workbook}")
                
                # Update query formula with BOTH pm_name AND sub_project
                for q in wb.Queries:
                    if q.Name == "CR_Status_Report":
                        q.Formula = generate_pm_m_query(
                            pm_name, 
                            sub_project,
                            POWERBI_WORKSPACE_ID, 
                            POWERBI_DATAFLOW_ID,
                            template_formula,
                            all_pm_names
                        )
                        break
                
                # Refresh and save
                wb.RefreshAll()
                excel.CalculateUntilAsyncQueriesDone()
                
                # Rename PM Update Previous column (if needed)
                try:
                    master_file = find_most_recent_cr_report()
                    if master_file and os.path.exists(master_file):
                        df_master_check = pd.read_excel(master_file, nrows=0)
                        previous_col_in_master = None
                        for col in df_master_check.columns:
                            if col.startswith('PM Update Previous'):
                                previous_col_in_master = col
                                break
                        
                        if previous_col_in_master and previous_col_in_master != 'PM Update Previous':
                            ws = wb.Sheets(1)
                            for col_idx in range(1, ws.UsedRange.Columns.Count + 1):
                                header_value = ws.Cells(1, col_idx).Value
                                if header_value == 'PM Update Previous':
                                    header_cell = ws.Cells(1, col_idx)
                                    
                                    # Store formatting
                                    font_name = header_cell.Font.Name
                                    font_size = header_cell.Font.Size
                                    font_bold = header_cell.Font.Bold
                                    font_italic = header_cell.Font.Italic
                                    font_color = header_cell.Font.Color
                                    bg_color = header_cell.Interior.Color
                                    h_align = header_cell.HorizontalAlignment
                                    v_align = header_cell.VerticalAlignment
                                    
                                    # Change value
                                    header_cell.Value = previous_col_in_master
                                    
                                    # Restore formatting
                                    header_cell.Font.Name = font_name
                                    header_cell.Font.Size = font_size
                                    header_cell.Font.Bold = font_bold
                                    header_cell.Font.Italic = font_italic
                                    header_cell.Font.Color = font_color
                                    header_cell.Interior.Color = bg_color
                                    header_cell.HorizontalAlignment = h_align
                                    header_cell.VerticalAlignment = v_align
                                    break
                except Exception as rename_err:
                    pass
                
                wb.Save()
                wb.Close(SaveChanges=True)
                
                success_count += 1
                if pm_project_count > 1:
                    print(f"  [OK] {pm_name} - {sub_project}")
                else:
                    print(f"  [OK] {pm_name}")
                
                break
                
            except Exception as e:
                try:
                    wb.Close(SaveChanges=False)
                except:
                    pass
                
                error_code = getattr(e, 'args', [None])[0] if hasattr(e, 'args') else None
                error_str = str(e)
                is_com_error = error_code in [-2146777998, -2146827864, -2147417848, -2147352567]
                is_queries_error = 'Queries.py' in error_str and '.temp' in error_str
                is_file_not_found = isinstance(e, FileNotFoundError) or (hasattr(e, 'errno') and e.errno == 2)
                
                if (is_queries_error or is_file_not_found) and attempt < max_retries - 1:
                    print(f"  [WARNING] {pm_name} - {sub_project}: COM cache corruption, reinitializing...")
                    
                    try:
                        excel.Quit()
                    except:
                        pass
                    
                    import subprocess
                    try:
                        subprocess.run(['taskkill', '/F', '/IM', 'EXCEL.EXE'], 
                                     capture_output=True, timeout=5)
                    except:
                        pass
                    
                    try:
                        import shutil
                        import win32com.client as win32
                        cache_paths = [
                            os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Temp', 'gen_py'),
                            os.path.join(os.environ.get('TEMP', ''), 'gen_py')
                        ]
                        for cache_path in cache_paths:
                            if os.path.exists(cache_path):
                                shutil.rmtree(cache_path, ignore_errors=True)
                    except:
                        pass
                    
                    time.sleep(8)
                    excel = initialize_excel_com()
                    if not excel:
                        error_count += 1
                        print(f"  [ERROR] {pm_name} - {sub_project}: Failed to reinitialize Excel")
                        break
                    
                    print(f"  ⟳ Retrying... (attempt {attempt + 2}/{max_retries})")
                
                elif is_com_error and attempt < max_retries - 1:
                    print(f"  [WARNING] {pm_name} - {sub_project}: COM error, retrying in {retry_delay}s...")
                    time.sleep(retry_delay)
                    retry_delay *= 2
                    
                    if attempt == max_retries - 2:
                        try:
                            excel.Quit()
                            time.sleep(1)
                            excel = initialize_excel_com()
                        except:
                            pass
                else:
                    error_count += 1
                    print(f"  [ERROR] {pm_name} - {sub_project}: {e}")
                    break
        
        if idx < len(df) - 1:
            time.sleep(2)
    
    excel.Quit()
    
    print(f"\n[OK] PM Reports Update Complete:")
    print(f"    - {success_count:,} report(s) generated successfully")
    if error_count > 0:
        print(f"    - {error_count:,} report(s) failed")
    
    return True


# ============================================================================
# REFRESH ALL EXISTING PM REPORTS (WITHOUT RE-CREATING)
# ============================================================================

def refresh_all_pm_reports():
    """
    Refresh all existing PM reports without re-creating them.
    This opens each PM's existing report file and triggers a data refresh.
    Use this after updating the master report to sync all PM reports.
    """
    import time
    import glob
    
    print("\n" + "=" * 80)
    print("REFRESH ALL EXISTING PM REPORTS")
    print("=" * 80)
    
    # Find all PM report files
    print(f"\n[1/3] Scanning for PM reports in: {PM_REPORTS_BASE_DIR}")
    
    # Pattern: Sub-Project/Director/PM Name/CR_PM_Update_Report_*.xlsm
    search_pattern = os.path.join(PM_REPORTS_BASE_DIR, "*", "*", "*", "CR_PM_Update_Report_*.xlsm")
    pm_report_files = glob.glob(search_pattern)
    
    if not pm_report_files:
        print(f"  [WARNING] No PM report files found matching pattern: {search_pattern}")
        print(f"  Please ensure PM reports have been generated first using --update-pm-reports")
        return False
    
    print(f"  [OK] Found {len(pm_report_files):,} PM report(s)")
    
    # Build lookup from sanitized folder names to actual PM names
    # Needed because folder names have "/" replaced with "_" but queries need the original name
    pm_name_lookup = {}
    try:
        df_mapping = parse_market_contacts_to_pm_mapping()
        for _, row in df_mapping.iterrows():
            pm_actual = row['PM']
            sub_proj = row['Sub-Project']
            pm_sanitized = sanitize_pm_name_for_path(pm_actual)
            pm_name_lookup[(pm_sanitized, sub_proj)] = pm_actual
        print(f"  [OK] Built PM name lookup ({len(pm_name_lookup):,} entries)")
        all_pm_names = df_mapping['PM'].unique().tolist()
    except Exception as e:
        print(f"  [WARNING] Could not load PM mapping: {e}")
        print(f"  -> Queries will NOT be updated, only refreshed")
        all_pm_names = None
    
    # Initialize Excel
    print(f"\n[2/3] Initializing Excel COM connection...")
    excel = initialize_excel_com()
    if not excel:
        return False
    print(f"  [OK] Excel initialized")
    
    template_formula = read_template_query_formula(excel)
    
    # Refresh each report
    print(f"\n[3/3] Refreshing PM reports...")
    success_count = 0
    error_count = 0
    skipped_count = 0
    
    for report_path in pm_report_files:
        # Extract PM name and Sub-Project from path structure:
        # PM_REPORTS_BASE_DIR / Sub-Project / Director / PM_Name / file.xlsm
        rel_path = os.path.relpath(report_path, PM_REPORTS_BASE_DIR)
        path_parts = rel_path.split(os.sep)
        sub_project = path_parts[0]  # First level = Sub-Project folder
        pm_folder_name = path_parts[-2]  # Parent of file = PM folder (sanitized name)
        
        # Look up actual PM name (with "/" etc.) from sanitized folder name
        pm_name = pm_name_lookup.get((pm_folder_name, sub_project), pm_folder_name)
        
        # Check if file exists and is not locked
        if not os.path.exists(report_path):
            skipped_count += 1
            print(f"  ⊘ {pm_name}: File not found")
            continue
        
        # Try to refresh this specific report with retry logic
        max_retries = 3
        retry_count = 0
        success = False
        
        while retry_count < max_retries and not success:
            try:
                # Open workbook (will use existing excel connection)
                wb = excel.Workbooks.Open(os.path.abspath(report_path))
                if wb is None:
                    raise Exception(f"Workbooks.Open() returned None - file may be locked or path invalid: {report_path}")
                
                # Update query formula to point to correct PM + Sub-Project
                if pm_name_lookup:
                    for q in wb.Queries:
                        if q.Name == "CR_Status_Report":
                            q.Formula = generate_pm_m_query(
                                pm_name,
                                sub_project,
                                POWERBI_WORKSPACE_ID,
                                POWERBI_DATAFLOW_ID,
                                template_formula,
                                all_pm_names
                            )
                            break
                
                # Refresh all data connections
                wb.RefreshAll()
                
                # Wait for queries to complete (with timeout protection)
                try:
                    excel.CalculateUntilAsyncQueriesDone()
                except:
                    # Some versions of Excel don't support this, use sleep instead
                    time.sleep(5)
                
                # Save and close
                wb.Save()
                wb.Close(SaveChanges=True)
                
                success_count += 1
                success = True
                print(f"  [OK] {pm_name} - {sub_project}")
                
                # Delay between reports to prevent Excel overload
                time.sleep(2)
                
            except Exception as e:
                retry_count += 1
                
                error_str = str(e)
                is_queries_error = 'Queries.py' in error_str and '.temp' in error_str
                is_file_not_found = isinstance(e, FileNotFoundError) or (hasattr(e, 'errno') and e.errno == 2)
                
                # Try to close workbook if it's open
                try:
                    wb.Close(SaveChanges=False)
                except:
                    pass
                
                # On error, decide retry strategy
                if retry_count < max_retries:
                    if retry_count == 1:
                        # First retry: just wait - don't kill Excel, it may recover
                        time.sleep(5)
                        print(f"  ⟳ {pm_name}: Retry {retry_count}/{max_retries} (waiting for Excel)")
                    else:
                        # Second retry: full reinit with taskkill
                        # If it's a Queries.py error, clear COM cache
                        if is_queries_error or is_file_not_found:
                            print(f"  [WARNING] {pm_name}: COM cache corruption detected, clearing...")
                            try:
                                import shutil
                                import win32com.client as win32
                                cache_paths = [
                                    os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Temp', 'gen_py'),
                                    os.path.join(os.environ.get('TEMP', ''), 'gen_py')
                                ]
                                for cache_path in cache_paths:
                                    if os.path.exists(cache_path):
                                        shutil.rmtree(cache_path, ignore_errors=True)
                            except:
                                pass
                        
                        # Connection might be corrupted, reinitialize Excel
                        try:
                            excel.Quit()
                        except:
                            pass
                        
                        # Kill any zombie Excel processes
                        import subprocess
                        try:
                            subprocess.run(['taskkill', '/F', '/IM', 'EXCEL.EXE'], 
                                         capture_output=True, timeout=5)
                        except:
                            pass
                        
                        # Wait for Excel to fully release after taskkill
                        time.sleep(8)
                        
                        # Reinitialize
                        excel = initialize_excel_com()
                        if not excel:
                            print(f"  [ERROR] {pm_name}: Failed to reinitialize Excel after error")
                            error_count += 1
                            break
                        
                        # Give fresh Excel instance time to stabilize
                        time.sleep(3)
                        
                        print(f"  ⟳ {pm_name}: Retry {retry_count}/{max_retries} (reinit Excel)")
                else:
                    # Final failure
                    error_count += 1
                    print(f"  [ERROR] {pm_name}: {e}")
    
    # Cleanup
    try:
        excel.Quit()
    except:
        pass
    
    # Summary
    print(f"\n" + "=" * 80)
    print(f"[OK] PM REPORTS REFRESH COMPLETE")
    print(f"=" * 80)
    print(f"  Total reports found: {len(pm_report_files):,}")
    print(f"  Successfully refreshed: {success_count:,}")
    if error_count > 0:
        print(f"  Failed: {error_count:,}")
    if skipped_count > 0:
        print(f"  Skipped: {skipped_count:,}")
    
    return True


# ============================================================================
# GENERATE BI-WEEKLY MEETING REPORT
# ============================================================================

def generate_biweekly_m_query(entity_name: str, workspace_id: str, dataflow_id: str) -> str:
    """
    Generate Power Query M code for a specific entity
    
    DEPRECATED: This function is no longer used. Queries are managed directly in the 
    bi-weekly template file and are not programmatically modified during report generation.
    """
    return f"""let
    Source = PowerPlatform.Dataflows(null),
    Workspaces = Source{{[Id="Workspaces"]}}[Data],
    #"{workspace_id}" = Workspaces{{[workspaceId="{workspace_id}"]}}[Data],
    #"{dataflow_id}" = #"{workspace_id}"{{[dataflowId="{dataflow_id}"]}}[Data],
    CR_Status_Report_ = #"{dataflow_id}"{{[entity="{entity_name}",version=""]}}[Data]
in
    CR_Status_Report_
"""


def generate_biweekly_report():
    """Generate Bi-Weekly Meeting Report with 4 sheets in Bi-Weekly Reports folder"""
    import time
    import shutil
    
    print("\n" + "=" * 80)
    print("GENERATE BI-WEEKLY MEETING REPORT")
    print("=" * 80)
    
    # Validate configuration
    if not BI_WEEKLY_TEMPLATE:
        print(f"\n✗ ERROR: Bi-Weekly template path not configured")
        print(f"  → Please configure the template path in the GUI:")
        print(f"     Settings → Paths → Bi-Weekly Meeting Template (.xlsm)")
        return False
    
    if not BI_WEEKLY_REPORTS_DIR:
        print(f"\n✗ ERROR: PM Reports base directory not configured")
        print(f"  → Please configure in the GUI:")
        print(f"     Settings → Paths → PM Reports Base Directory")
        return False
    
    # Check if template file exists
    if not os.path.exists(BI_WEEKLY_TEMPLATE):
        print(f"\n✗ ERROR: Bi-Weekly template file not found: {BI_WEEKLY_TEMPLATE}")
        print(f"  → Please verify the template file exists at the configured path")
        print(f"  → Or update the path in GUI Settings → Paths")
        return False
        print(f"     Sheet 3 (PD): Query 'CR_Status_Report_PD'")
        print(f"     Sheet 4 (RF): Query 'CR_Status_Report_RF'")
        return False
    
    # Ensure Bi-Weekly Reports folder exists
    os.makedirs(BI_WEEKLY_REPORTS_DIR, exist_ok=True)
    
    # Delete existing output file if it exists (ensures fresh copy from template)
    if os.path.exists(BI_WEEKLY_OUTPUT):
        try:
            os.remove(BI_WEEKLY_OUTPUT)
            print(f"  -> Removed existing file: {os.path.basename(BI_WEEKLY_OUTPUT)}")
        except Exception as e:
            print(f"  [WARNING] Could not remove existing file: {e}")
    
    # CRITICAL: Copy template file DIRECTLY using shutil (preserves everything including queries)
    print(f"\n[1/3] Copying template file...")
    print(f"  -> Source: {BI_WEEKLY_TEMPLATE}")
    print(f"  -> Destination: {BI_WEEKLY_OUTPUT}")
    
    try:
        import shutil
        shutil.copy2(BI_WEEKLY_TEMPLATE, BI_WEEKLY_OUTPUT)
        print(f"  [OK] Template copied successfully")
    except Exception as e:
        print(f"  [ERROR] Failed to copy template: {e}")
        return False
    
    # Initialize Excel COM connection (using dynamic dispatch - no cache issues)
    print(f"\n[2/3] Initializing Excel COM connection...")
    
    excel = initialize_excel_com()
    if not excel:
        return False
    print(f"  [OK] Excel initialized")
    
    # Open the COPY and refresh it (queries are already in the copy from template)
    print(f"\n[3/3] Opening copied file and refreshing data...")
    
    try:
        # Open the copy we just made
        print(f"  -> Opening: {BI_WEEKLY_OUTPUT}")
        wb = excel.Workbooks.Open(os.path.abspath(BI_WEEKLY_OUTPUT))
        
        # Validate that queries were copied from template
        if not hasattr(wb, 'Queries') or wb.Queries is None or wb.Queries.Count == 0:
            print(f"  [ERROR] Copy does not have queries - template may be corrupt")
            print(f"  -> Check that template file has Power Queries: {BI_WEEKLY_TEMPLATE}")
            wb.Close(SaveChanges=False)
            excel.Quit()
            return False
        
        # List queries found (should be from template)
        print(f"  -> Found {wb.Queries.Count} queries from template:")
        for q in wb.Queries:
            print(f"     - {q.Name}")
        
        print(f"  [OK] Queries preserved from template")
        
    except Exception as e:
        print(f"  [ERROR] Failed to open copied file: {e}")
        try:
            excel.Quit()
        except:
            pass
        return False
    
    # Refresh data using template queries (DO NOT MODIFY QUERIES)
    try:
        # Just refresh the queries - don't modify them
        # The template already has the correct queries configured
        print(f"  -> Refreshing all queries...")
        wb.RefreshAll()
        excel.CalculateUntilAsyncQueriesDone()

        # Optionally disconnect all Power Query connections so data is static
        if args.disconnect_queries:
            print(f"  -> Disconnecting Power Query connections (static snapshot)...")
            try:
                # Delete connections in reverse order (index-based deletion requires reverse)
                conn_count = wb.Connections.Count
                for i in range(conn_count, 0, -1):
                    wb.Connections.Item(i).Delete()
                # Delete the query definitions
                query_count = wb.Queries.Count
                for i in range(query_count, 0, -1):
                    wb.Queries.Item(i).Delete()
                print(f"  [OK] Disconnected {conn_count} connection(s) and {query_count} query definition(s)")
            except Exception as disc_err:
                print(f"  [WARNING] Could not fully disconnect queries: {disc_err}")
                print(f"  -> Report data is still refreshed; manual disconnection may be needed")

        # Find and rename PM Update Previous column to match master's dated column
        try:
            # Read master to get the actual Previous column name
            master_file = find_most_recent_cr_report()
            if master_file and os.path.exists(master_file):
                df_master_check = pd.read_excel(master_file, nrows=0)  # Just read headers
                previous_col_in_master = None
                for col in df_master_check.columns:
                    if col.startswith('PM Update Previous'):
                        previous_col_in_master = col
                        break
                
                # If master has a dated column, rename it in all sheets of bi-weekly report
                if previous_col_in_master and previous_col_in_master != 'PM Update Previous':
                    for sheet_idx in range(1, wb.Sheets.Count + 1):
                        ws = wb.Sheets(sheet_idx)
                        # Find the column header in each sheet
                        for col_idx in range(1, ws.UsedRange.Columns.Count + 1):
                            header_value = ws.Cells(1, col_idx).Value
                            if header_value == 'PM Update Previous':
                                # Get the current cell
                                header_cell = ws.Cells(1, col_idx)
                                
                                # Store the formatting properties before changing value
                                font_name = header_cell.Font.Name
                                font_size = header_cell.Font.Size
                                font_bold = header_cell.Font.Bold
                                font_italic = header_cell.Font.Italic
                                font_color = header_cell.Font.Color
                                bg_color = header_cell.Interior.Color
                                h_align = header_cell.HorizontalAlignment
                                v_align = header_cell.VerticalAlignment
                                
                                # Change the value
                                header_cell.Value = previous_col_in_master
                                
                                # Restore the formatting
                                header_cell.Font.Name = font_name
                                header_cell.Font.Size = font_size
                                header_cell.Font.Bold = font_bold
                                header_cell.Font.Italic = font_italic
                                header_cell.Font.Color = font_color
                                header_cell.Interior.Color = bg_color
                                header_cell.HorizontalAlignment = h_align
                                header_cell.VerticalAlignment = v_align
                                break
        except Exception as rename_err:
            # If renaming fails, continue anyway - not critical
            pass
        
        # ================================================================
        # INJECT FORMULA COLUMNS 100-101 AFTER REFRESH
        # ================================================================
        # Column 100 (CV): "Updates from meeting held this week (current)" - IFS formula
        # Column 101 (CW): "Action Owner from meeting held this week (current)" - blank for manual entry
        print(f"\n  -> Injecting formula columns 100-101...")
        
        UPDATES_FORMULA = (
            '=IFS('
            'OR($CP2="CPO Pending",ISNUMBER(SEARCH("Cancelled",$CP2)),ISNUMBER(SEARCH("TMO to modify CPO line with the True down value",$CP2))),'
            'TRIM(IF($CR2<>"","eQuote Submittal "&TEXT($CR2,"m/d/yyyy"),"")&IF(AND($CR2<>"",$CS2<>""),"; ","")&IF($CS2<>"","CPO ETA "&TEXT($CS2,"m/d/yyyy"),"")),'
            'ISNUMBER(SEARCH("MS",$CP2)),IF($CU2<>"","MS ETA "&TEXT($CU2,"m/d/yyyy"),""),'
            'ISNUMBER(SEARCH("Final",$CP2)),IF($CT2<>"","Invoice ETA "&TEXT($CT2,"m/d/yyyy"),""),'
            'AND($CP2="CR in PM Review",$J2="Non-Sellable"),IF($CQ2<>"","Target to close "&TEXT($CQ2,"m/d/yyyy"),""),'
            '$CP2="CR in PM Review",TRIM(IF($CQ2<>"","PM to review "&TEXT($CQ2,"m/d/yyyy")&". ","")&IF($CR2<>"","eQuote submittal to TMO "&TEXT($CR2,"m/d/yyyy")&". ","")&IF($CS2<>"","CPO target "&TEXT($CS2,"m/d/yyyy"),"")),'
            'AND($CP2="CR in Rejected Status",$J2="Non-Sellable"),IF($CQ2<>"","Target to close "&TEXT($CQ2,"m/d/yyyy"),""),'
            '$CP2="CR in Rejected Status",TRIM(IF($CQ2<>"","PM to review "&TEXT($CQ2,"m/d/yyyy")&". ","")&IF($CR2<>"","eQuote submittal to TMO "&TEXT($CR2,"m/d/yyyy")&". ","")&IF($CS2<>"","CPO target "&TEXT($CS2,"m/d/yyyy"),"")),'
            'AND($CP2="CR in PD Review",$J2="Non-Sellable"),IF($CQ2<>"","Target to close "&TEXT($CQ2,"m/d/yyyy"),""),'
            '$CP2="CR in PD Review",TRIM(IF($CQ2<>"","PM to review "&TEXT($CQ2,"m/d/yyyy")&". ","")&IF($CR2<>"","eQuote submittal to TMO "&TEXT($CR2,"m/d/yyyy")&". ","")&IF($CS2<>"","CPO target "&TEXT($CS2,"m/d/yyyy"),"")),'
            'TRUE,""'
            ')'
        )
        
        try:
            for sheet_idx in range(1, wb.Sheets.Count + 1):
                ws = wb.Sheets(sheet_idx)
                
                if ws.Name != "PM Update":
                    continue
                
                last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row  # xlUp = -4162
                
                if last_row < 2:
                    print(f"     Sheet '{ws.Name}': No data rows - skipping")
                    break
                
                # Column 100 (CV) - Header
                ws.Cells(1, 100).Value = "Updates from meeting held this week (current)"
                
                # Column 100 (CV) - Set formula in row 2 then FillDown
                ws.Cells(2, 100).Formula = UPDATES_FORMULA
                if last_row > 2:
                    ws.Range(ws.Cells(2, 100), ws.Cells(last_row, 100)).FillDown()
                
                # Column 101 (CW) - Header only (blank for manual entry)
                ws.Cells(1, 101).Value = "Action Owner from meeting held this week (current)"
                
                print(f"     Sheet '{ws.Name}': Injected formula rows 2-{last_row}, col 100-101")
                break
            
            print(f"  [OK] Formula columns injected successfully")
        except Exception as formula_err:
            print(f"  [WARNING] Failed to inject formula columns: {formula_err}")
            print(f"  -> Report will still be usable but columns 103-104 will be missing")
        
        wb.Save()
        wb.Close(SaveChanges=True)
        
        print(f"\n[OK] Bi-Weekly Report Generated:")
        print(f"    - Queries from template preserved")
        print(f"    - Data refreshed successfully")
        print(f"    - Report saved: {BI_WEEKLY_OUTPUT}")
        
    except Exception as e:
        print(f"  [ERROR] ERROR: {e}")
        excel.Quit()
        return False
    
    excel.Quit()
    return True


# ============================================================================
# MERGE BI-WEEKLY UPDATES BACK TO MASTER
# ============================================================================

def merge_biweekly_updates(master_file):
    """Merge Bi-Weekly Meeting updates back into master - creates dated column and updates Current"""
    import shutil
    
    print("\n" + "=" * 80)
    print("MERGE BI-WEEKLY MEETING UPDATES")
    print("=" * 80)
    
    # Find most recent bi-weekly report
    print(f"\n[1/5] Searching for most recent bi-weekly report...")
    
    if not os.path.exists(BI_WEEKLY_REPORTS_DIR):
        print(f"  [ERROR] ERROR: Bi-Weekly Reports folder not found: {BI_WEEKLY_REPORTS_DIR}")
        return False
    
    biweekly_files = [
        f for f in os.listdir(BI_WEEKLY_REPORTS_DIR)
        if f.startswith("Open CRs for PM call_Data from") and f.endswith(".xlsm")
    ]
    
    if not biweekly_files:
        print(f"  ✗ ERROR: No bi-weekly reports found in: {BI_WEEKLY_REPORTS_DIR}")
        return False
    
    # Sort by actual file modification time (most recent first)
    biweekly_files_with_time = [
        (f, os.path.getmtime(os.path.join(BI_WEEKLY_REPORTS_DIR, f)))
        for f in biweekly_files
    ]
    biweekly_files_with_time.sort(key=lambda x: x[1], reverse=True)
    latest_biweekly = os.path.join(BI_WEEKLY_REPORTS_DIR, biweekly_files_with_time[0][0])
    
    print(f"  ✓ Found: {biweekly_files_with_time[0][0]}")
    
    # Read master file
    print(f"\n[2/5] Reading master file: {master_file}")
    df_master = pd.read_excel(master_file, sheet_name='CR Status Report')
    print(f"  [OK] Loaded {len(df_master):,} rows from master")
    
    # Ensure previous week meeting columns exist on master before merge
    if 'PM Updates from previous week\'s meeting' not in df_master.columns:
        df_master['PM Updates from previous week\'s meeting'] = None
    if 'Action Owner from previous week\'s meeting' not in df_master.columns:
        df_master['Action Owner from previous week\'s meeting'] = None
    
    # Create merge key
    df_master['_merge_key'] = df_master['Equote CQT Integration ID Or Quote ID'].astype(str).str.strip().str.upper()
    
    # Read all sheets from bi-weekly report
    print(f"\n[3/5] Reading bi-weekly meeting updates...")
    
    sheet_names = ['PM Update']  # Only remaining sheet in bi-weekly report
    all_biweekly_updates = []

    for sheet in sheet_names:
        try:
            df_sheet = pd.read_excel(latest_biweekly, sheet_name=sheet)
            all_biweekly_updates.append(df_sheet)
            print(f"  [OK] Loaded sheet '{sheet}': {len(df_sheet):,} rows")
        except Exception as e:
            print(f"  [WARNING] Could not load sheet '{sheet}': {e}")

    if not all_biweekly_updates:
        print(f"  [ERROR] ERROR: No data loaded from bi-weekly report")
        return False

    # Combine all sheets
    df_biweekly = pd.concat(all_biweekly_updates, ignore_index=True)
    df_biweekly['_merge_key'] = df_biweekly['Equote CQT Integration ID Or Quote ID'].astype(str).str.strip().str.upper()

    print(f"  [OK] Loaded {len(df_biweekly):,} total rows from bi-weekly report")

    # ---- DIAGNOSTIC: show sample keys from both sides ----
    master_keys_sample = df_master['_merge_key'].dropna().head(5).tolist()
    bw_keys_sample = df_biweekly['_merge_key'].dropna().head(5).tolist()
    print(f"  [DIAG] Master merge keys (first 5): {master_keys_sample}")
    print(f"  [DIAG] Bi-weekly merge keys (first 5): {bw_keys_sample}")
    overlap = set(df_master['_merge_key']).intersection(set(df_biweekly['_merge_key']))
    print(f"  [DIAG] Overlapping keys: {len(overlap):,} of {len(df_biweekly):,} bi-weekly rows will match master")

    # ---- DIAGNOSTIC: show which Current Update columns are present & populated ----
    cu_cols = [c for c in df_biweekly.columns if c.startswith('Current Update')]
    for col in cu_cols:
        populated = df_biweekly[col].notna().sum()
        print(f"  [DIAG] '{col}': {populated:,} non-empty values of {len(df_biweekly):,}")

    # ============================================================================
    # PRESERVE CURRENT WEEK DATA AS PREVIOUS WEEK DATA
    # ============================================================================
    # The (current) columns live in the bi-weekly file (col 103 formula, col 104 manual).
    # They are always empty placeholders on the master.  We match by merge key and
    # copy the bi-weekly values into the master's "previous week" columns.
    print(f"\n[3.5/5] Preserving current week meeting data as previous week...")
    
    bw_updates_col = 'Updates from meeting held this week (current)'
    bw_owner_col   = 'Action Owner from meeting held this week (current)'
    
    # --- Updates ---
    if bw_updates_col in df_biweekly.columns:
        bw_updates = df_biweekly[['_merge_key', bw_updates_col]].dropna(subset=[bw_updates_col])
        bw_updates = bw_updates[bw_updates[bw_updates_col].astype(str).str.strip() != '']
        bw_updates = bw_updates.drop_duplicates(subset='_merge_key', keep='first')
        
        update_map = dict(zip(bw_updates['_merge_key'], bw_updates[bw_updates_col].astype(str)))
        
        preserved_updates = 0
        for mk, val in update_map.items():
            mask = df_master['_merge_key'] == mk
            if mask.any():
                df_master.loc[mask, 'PM Updates from previous week\'s meeting'] = val
                preserved_updates += mask.sum()
        
        print(f"  [OK] Preserved {preserved_updates:,} meeting updates to 'PM Updates from previous week's meeting'")
    else:
        print(f"  [WARNING] '{bw_updates_col}' column not found in bi-weekly report")
    
    # --- Action Owner ---
    if bw_owner_col in df_biweekly.columns:
        bw_owners = df_biweekly[['_merge_key', bw_owner_col]].dropna(subset=[bw_owner_col])
        bw_owners = bw_owners[bw_owners[bw_owner_col].astype(str).str.strip() != '']
        bw_owners = bw_owners.drop_duplicates(subset='_merge_key', keep='first')
        
        owner_map = dict(zip(bw_owners['_merge_key'], bw_owners[bw_owner_col].astype(str)))
        
        preserved_owners = 0
        for mk, val in owner_map.items():
            mask = df_master['_merge_key'] == mk
            if mask.any():
                df_master.loc[mask, 'Action Owner from previous week\'s meeting'] = val
                preserved_owners += mask.sum()
        
        print(f"  [OK] Preserved {preserved_owners:,} action owners to 'Action Owner from previous week's meeting'")
    else:
        print(f"  [WARNING] '{bw_owner_col}' column not found in bi-weekly report")

    # --- Snapshot CR Status at time of meeting ---
    if 'CR Status_Current' in df_master.columns:
        if 'CR Status at Last Meeting' not in df_master.columns:
            df_master['CR Status at Last Meeting'] = None
        for mk in owner_map.keys() if bw_owner_col in df_biweekly.columns else []:
            mask = df_master['_merge_key'] == mk
            if mask.any():
                df_master.loc[mask, 'CR Status at Last Meeting'] = df_master.loc[mask, 'CR Status_Current'].values
        print(f"  [OK] Snapshotted CR Status_Current to 'CR Status at Last Meeting' for meeting rows")
    
    # ============================================================================
    # BUILD PM UPDATE CURRENT / PREVIOUS USING df_biweekly (YOUR REAL VARIABLE)
    # ============================================================================

    print(f"\n[4/5] Building PM Update tags from bi-weekly data")

    # Safety check — use YOUR real variable
    if df_biweekly is None or df_biweekly.empty:
        print("  [ERROR] ERROR: No bi-weekly meeting data loaded.")
        return False

    # Make sure PM Update columns exist in master
    if 'PM Update Current' not in df_master.columns:
        df_master['PM Update Current'] = None
    
    # Check if ANY PM Update Previous column exists (base name or dated)
    previous_col_exists = any(col.startswith('PM Update Previous') for col in df_master.columns)
    if not previous_col_exists:
        df_master['PM Update Previous'] = None
    
    # ============================================================================
    # RENAME PM UPDATE PREVIOUS COLUMN WITH TODAY'S DATE
    # ============================================================================
    # This preserves the meeting date in the column header until next bi-weekly merge
    merge_date = datetime.now().strftime('%m-%d-%Y')
    new_previous_col_name = f'PM Update Previous ({merge_date})'
    
    # Find any existing Previous column (base or dated)
    existing_previous_col = None
    for col in df_master.columns:
        if col.startswith('PM Update Previous'):
            existing_previous_col = col
            break
    
    # Rename the existing Previous column to the new dated name
    if existing_previous_col:
        df_master = df_master.rename(columns={existing_previous_col: new_previous_col_name})
        if existing_previous_col != 'PM Update Previous':
            print(f"  -> Renamed '{existing_previous_col}' to: {new_previous_col_name}")
        else:
            print(f"  -> Renamed column to: {new_previous_col_name}")
    else:
        # No Previous column exists, create it
        df_master[new_previous_col_name] = None
        print(f"  -> Created new column: {new_previous_col_name}")

    def fmt_val(val, is_date):
        if pd.isna(val) or str(val).strip() == "":
            return ""
        if is_date:
            try:
                return pd.to_datetime(val).strftime("%m/%d/%Y")
            except:
                return str(val)
        return str(val).strip()

    update_count = 0

    for _, bw_row in df_biweekly.iterrows():

        mk = bw_row.get('_merge_key')
        if pd.isna(mk):
            continue

        mask = df_master['_merge_key'] == mk
        if not mask.any():
            continue

        # Get CR Status from master for this row
        master_row = df_master[mask].iloc[0]
        cr_status = master_row.get('CR Status_Current')
        
        # Get allowed tags for this CR Status
        allowed_tags = get_allowed_tags_for_status(cr_status)
        
        # ===================================================================
        # DETECT STATUS CHANGE - Clear Updated On date if status changed
        # ===================================================================
        # Parse previous smart tag to check if we had a previous status
        previous_tag_str = master_row.get('PM Update Current', '')
        previous_parsed = parse_smart_tag(previous_tag_str) if previous_tag_str else {}
        
        # Detect status change by checking if the allowed_tags structure changed
        status_changed = False
        if previous_tag_str and previous_tag_str.strip():
            # Get what fields existed in the previous tag
            previous_fields = set(previous_parsed.keys())
            
            # Get what fields are allowed now
            current_allowed = set(allowed_tags)
            
            # Check for significant field changes that indicate status change
            # Key indicators: CPO Target -> MS Actual, CPO Target -> Invoice, etc.
            significant_fields = {'cpo_target', 'ms_actual_target', 'cqt_approval_date_target', 'invoice/receipt_target'}
            
            # If we had a significant field before but don't have it now (or vice versa),
            # and we now have a different significant field, status changed
            prev_significant = previous_fields.intersection(significant_fields)
            current_significant = current_allowed.intersection({'cpo_target', 'ms_actual', 'cqt_approval', 'invoice_receipt'})
            
            # Status changed if we're tracking different milestone types
            if prev_significant and current_significant and prev_significant != current_significant:
                status_changed = True
        
        # ===================================================================

        # Collect all possible tag values from bi-weekly
        updated = fmt_val(bw_row.get('Updated'), True)
        submitted = fmt_val(bw_row.get('Current Update: eQuote Submitted Date per PM'), True)
        
        # For specific CR statuses, use S2Q Submitted Date or [SW]Contract Creation Date
        # if bi-weekly didn't provide a submitted date
        cr_status_str = str(cr_status)
        should_populate_submitted = (
            'CPO Pending' in cr_status_str or
            'TMO cancelled CPO line(s)' in cr_status_str or
            'TMO to modify CPO line with the True down value' in cr_status_str
        )
        
        if should_populate_submitted and not submitted:
            # Priority 1: S2Q Submitted Date from master
            s2q_submitted = master_row.get('[S2Q]Submitted Date')  # From S2Q dataflow
            if pd.notna(s2q_submitted):
                submitted = fmt_val(s2q_submitted, True)
            
            # Priority 2: [SW]Contract Creation Date from master
            if not submitted:
                sw_contract = master_row.get('[SW]Contract Creation Date')
                if pd.notna(sw_contract):
                    submitted = fmt_val(sw_contract, True)
        
        cpo = fmt_val(bw_row.get('Current Update: CPO Expected Date per PM'), True)
        ms_actual = fmt_val(bw_row.get('Current Update: Date of Latest MS to be actualized per PM'), True)
        cqt_approval = fmt_val(bw_row.get('Current Update: PM Review ETA'), True)
        invoice = fmt_val(bw_row.get('Current Update: Invoice ETA per PM'), True)
        cxs_fcst = fmt_val(bw_row.get('CxS Fcst'), True)
        cxc_fcst = fmt_val(bw_row.get('CxC Fcst'), True)
        note = fmt_val(bw_row.get('Note'), False)
        
        # Get actual dates from master (not from bi-weekly)
        cx_start_actual = fmt_val(master_row.get('Cx Start Date'), True)
        cx_complete_actual = fmt_val(master_row.get('CX Complete as per Project'), True)

        # Build tag_parts based on allowed tags for this status
        tag_parts = []
        
        # Updated On - always included if in allowed_tags
        if 'updated_on' in allowed_tags:
            # If status changed, clear the Updated On date (reset to empty)
            if status_changed:
                tag_parts.append("Updated On:")
            else:
                tag_parts.append(f"Updated On: {updated}" if updated else "Updated On:")
        
        # Submitted Date
        if 'submitted_date' in allowed_tags and submitted:
            tag_parts.append(f"Submitted Date: {submitted}")
        
        # CPO Target
        if 'cpo_target' in allowed_tags and cpo:
            tag_parts.append(f"CPO Target: {cpo}")
        
        # MS Actual Target
        if 'ms_actual' in allowed_tags and ms_actual:
            tag_parts.append(f"MS Actual Target: {ms_actual}")
        
        # CQT Approval Date Target
        if 'cqt_approval' in allowed_tags and cqt_approval:
            tag_parts.append(f"CQT Approval Date Target: {cqt_approval}")
        
        # Invoice/Receipt Target
        if 'invoice_receipt' in allowed_tags and invoice:
            tag_parts.append(f"Invoice/Receipt Target: {invoice}")
        
        # CxS and CxC - Priority: Actuals over Forecasts
        if 'cxs' in allowed_tags:
            if cx_start_actual:
                tag_parts.append(f"CxS: {cx_start_actual}")
            elif cxs_fcst:
                tag_parts.append(f"CxS: {cxs_fcst}")
        
        if 'cxc' in allowed_tags:
            if cx_complete_actual:
                tag_parts.append(f"CxC: {cx_complete_actual}")
            elif cxc_fcst:
                tag_parts.append(f"CxC: {cxc_fcst}")
        
        # Note - always included if in allowed_tags
        if 'note' in allowed_tags:
            tag_parts.append(f"Note: {note}")

        new_tag = "; ".join(tag_parts)

        # Write bi-weekly smart tags to BOTH Previous (dated) and Current columns
        df_master.loc[mask, new_previous_col_name] = new_tag
        df_master.loc[mask, 'PM Update Current'] = new_tag

        update_count += mask.sum()

    print(f"  [OK] Applied PM Update tags to both Previous ({new_previous_col_name}) and Current columns for {update_count:,} rows")

    # ---- DIAGNOSTIC: show a sample of what was written ----
    sample_written = df_master[df_master[new_previous_col_name].notna() & (df_master[new_previous_col_name] != '')][new_previous_col_name].head(3).tolist()
    print(f"  [DIAG] Sample tags written to '{new_previous_col_name}': {sample_written}")


    # Remove merge key
    df_master = df_master.drop(columns=['_merge_key'])
    
    # Create backup
    master_dir = os.path.dirname(master_file)
    backup_dir = os.path.join(master_dir, "Backups")
    os.makedirs(backup_dir, exist_ok=True)
    backup_filename = os.path.basename(master_file).replace('.xlsx', '_backup_biweekly.xlsx')
    backup_file = os.path.join(backup_dir, backup_filename)
    shutil.copy(master_file, backup_file)
    print(f"  -> Created backup: {os.path.relpath(backup_file, master_dir)}")
    
    # ------------------------------------------------------------
    # FINAL DEDUPLICATION BEFORE SAVING MASTER
    # ------------------------------------------------------------
    if 'Equote CQT Integration ID Or Quote ID' in df_master.columns:
        before = len(df_master)
        df_master = df_master.drop_duplicates(subset=['Equote CQT Integration ID Or Quote ID'])
        after = len(df_master)
        print(f"  [OK] Deduplicated master: removed {before - after:,} duplicate rows")
    else:
        print("  [WARNING] Could not dedupe — key column missing")

    
    # Save updated master
    df_master.to_excel(master_file, index=False, sheet_name='CR Status Report')
    
    print(f"\n[OK] Bi-Weekly Merge Complete:")
    print(f"    - {update_count:,} record(s) updated")
    print(f"    - Updated file: {master_file}")
    
    return True


# ============================================================================
# WORKFLOW DISPATCHER
# ============================================================================

# Command 7: Merge Bi-Weekly Updates into Master
if args.merge_biweekly:
    print("\n" + "=" * 80)
    print("COMMAND 7: MERGE BI-WEEKLY UPDATES INTO MASTER")
    print("=" * 80)
    print("\nMerges bi-weekly meeting updates back into master report.")
    print("Updates both 'PM Update Current' and 'PM Update Previous' (dated) columns.")
    print("")
    
    if os.path.exists(OUTPUT_FILE):
        merge_biweekly_updates(OUTPUT_FILE)
    else:
        print(f"\n[ERROR] ERROR: Master report not found: {OUTPUT_FILE}")
        print("-> Run [1] Generate Master first")
        sys.exit(1)

# Command 6: Merge PM Bulk Updates into Master
elif args.merge_pm_bulk:
    print("\n" + "=" * 80)
    print("COMMAND 6: MERGE PM BULK UPDATES INTO MASTER")
    print("=" * 80)
    print("\nConsolidates PM bulk updates back into the master report.")
    print("PM-entered data takes precedence over auto-populated values.")
    print("")
    
    if os.path.exists(OUTPUT_FILE):
        merge_pm_bulk_updates(OUTPUT_FILE)
    else:
        print(f"\n[ERROR] ERROR: Master report not found: {OUTPUT_FILE}")
        print("-> Run [1] Generate Master first")
        sys.exit(1)

# Command 5: Refresh All PM Reports
elif args.refresh_pm_reports:
    print("\n" + "=" * 80)
    print("COMMAND 5: REFRESH ALL PM REPORTS")
    print("=" * 80)
    print("\n[WARNING] IMPORTANT: WORKFLOW ORDER REQUIRED")
    print("=" * 80)
    print("Before running this command, you must:")
    print("  1. Run [6] Merge PM Bulk Updates into Master")
    print("  2. Refresh the Power BI Dataflow:")
    print("     * Option A: Wait until 12:00 PM CST (automatic refresh)")
    print("     * Option B: Manually refresh dataflow in Power BI web app")
    print("  3. Then run this command to refresh all PM reports")
    print("")
    
    if not args.yes:
        response = input("Have you completed steps 1-2 above? (y/n): ").strip().lower()
        if response != 'y':
            sys.exit(0)
    # If --yes flag is present, skip confirmation (already confirmed in GUI)    
    
    print("\n" + "=" * 80)
    refresh_all_pm_reports()

# Command 4: Create Missing PM Reports
elif args.create_missing_pm_reports:
    print("\n" + "=" * 80)
    print("COMMAND 4: CREATE MISSING PM REPORTS")
    print("=" * 80)
    print("\nCreates PM reports only for PMs with assigned CRs but no existing report file.")
    print("Does NOT overwrite existing reports.")
    print("")
    
    create_missing_pm_reports()

# Command 3: Generate Bi-Weekly Report
elif args.generate_biweekly:
    print("\n" + "=" * 80)
    print("COMMAND 3: GENERATE BI-WEEKLY REPORT")
    print("=" * 80)
    print("\nGenerates the bi-weekly meeting status report.")
    print("This report is used for management status updates.")
    print("")
    
    generate_biweekly_report()

# Command 2: Generate Full Unfiltered Master
elif args.generate_unfiltered:
    print("\n" + "=" * 80)
    print("COMMAND 2: GENERATE FULL UNFILTERED MASTER CR STATUS REPORT")
    print("=" * 80)
    print("\nGenerating comprehensive unfiltered report...")
    print("Includes ALL outstanding items (no Cx Start or construction status filters)")
    print("")
    
    # Master report already generated by main script logic
    # This flag changes filtering behavior in the main processing
    pass

# Command 1: Generate Standard Master (default - handled by main script)
elif args.generate_master or not any([args.generate_unfiltered, args.generate_biweekly, 
                                       args.create_missing_pm_reports, args.refresh_pm_reports,
                                       args.merge_pm_bulk, args.merge_biweekly]):
    print("\n" + "=" * 80)
    print("COMMAND 1: GENERATE STANDARD MASTER CR STATUS REPORT")
    print("=" * 80)
    print("\nGenerating standard filtered master report...")
    print("Includes Cx Start date filtering and construction status filters")
    print("")
    
    # Master report already generated by main script logic
    # This is the default behavior when no other flags are specified
    pass

# If not in a special mode, we generated the master report
if not SKIP_MASTER_GENERATION:
    print("\n[OK] Master CR Status Report generated successfully.")
    print(f"   Output: {OUTPUT_FILE}")

print("\n" + "=" * 80)
print("WORKFLOW COMPLETE")
print("=" * 80)