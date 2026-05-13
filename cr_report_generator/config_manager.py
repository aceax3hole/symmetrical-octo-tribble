"""
Configuration Manager for CR Status Report Generator
Handles loading/saving user-configured paths for GUI application
"""

import json
import os
from pathlib import Path

# Default config file location (same directory as executable)
CONFIG_FILE = "cr_report_config.json"


def _find_latest_market_contacts(directory):
    """
    Find the most recently modified file in directory matching
    perm_Market Contacts_Group*.xlsx (allows optional suffix before .xlsx).
    Returns the full path, or None if no match found.
    """
    if not directory or not os.path.isdir(directory):
        return None
    import glob
    pattern = os.path.join(directory, "perm_Market Contacts_Group*.xlsx")
    matches = glob.glob(pattern)
    if not matches:
        return None
    return max(matches, key=os.path.getmtime)

def get_default_config():
    """
    Returns the default configuration structure.
    All paths are empty - user must configure via GUI.
    """
    return {
        "version": "1.0",
        "last_updated": None,
        "paths": {
            # SharePoint synced folders
            "custom_data_dir": "",
            "pm_contacts_dir": "",
            "all_years_dir": "",
            "pm_reports_base_dir": "",
            "unfiltered_output_dir": "",
            
            # Template files
            "pm_workbook_template": "",
            "biweekly_template": "",
            
            # Optional output directory (defaults to script directory if empty)
            "default_output_dir": ""
        },
        "settings": {
            "auto_refresh_on_open": False,
            "show_console_output": True,
            "create_backups": True
        }
    }

def load_config():
    """
    Load configuration from JSON file.
    Returns default config if file doesn't exist.
    """
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, 'r') as f:
                config = json.load(f)
            print(f"[OK] Loaded configuration from {CONFIG_FILE}")
            return config
        except Exception as e:
            print(f"[WARNING] Error loading config file: {e}")
            print(f"  -> Using default configuration")
            return get_default_config()
    else:
        print(f"[INFO] No configuration file found - first time setup required")
        return get_default_config()

def save_config(config):
    """
    Save configuration to JSON file.
    """
    from datetime import datetime
    
    try:
        # Auto-populate template and output paths before saving
        config = auto_populate_pm_paths(config)
        
        config["last_updated"] = datetime.now().isoformat()
        with open(CONFIG_FILE, 'w') as f:
            json.dump(config, f, indent=4)
        print(f"[OK] Configuration saved to {CONFIG_FILE}")
        return True
    except Exception as e:
        print(f"[ERROR] Error saving configuration: {e}")
        return False

def auto_populate_pm_paths(config):
    """
    Auto-populate template and output paths based on PM Reports Base directory.
    
    Structure:
    PM Update Reports/
    ├── Data/
    │   ├── Templates/
    │   │   ├── PM_Workbook_Template.xlsm
    │   │   └── Bi_Weekly_Meeting_Template.xlsm
    │   ├── Master/
    │   └── Master Backups/
    """
    paths = config.get("paths", {})
    pm_reports_base = paths.get("pm_reports_base_dir", "")
    
    if pm_reports_base and os.path.exists(pm_reports_base):
        # Auto-set template paths
        paths["pm_workbook_template"] = os.path.join(pm_reports_base, "Data", "Templates", "PM_Workbook_Template.xlsm")
        paths["biweekly_template"] = os.path.join(pm_reports_base, "Data", "Templates", "Bi_Weekly_Meeting_Template.xlsm")
        
        # Auto-set output directory
        paths["default_output_dir"] = os.path.join(pm_reports_base, "Data", "Master")
        
        config["paths"] = paths
    
    return config

def validate_config(config):
    """
    Validate that all required paths exist.
    Returns (is_valid, list_of_errors)
    """
    errors = []
    
    # Auto-populate paths before validation
    config = auto_populate_pm_paths(config)
    paths = config.get("paths", {})
    
    # Required directories
    required_dirs = [
        ("custom_data_dir", "Custom Data Directory"),
        ("pm_contacts_dir", "PM Contacts Directory"),
        ("all_years_dir", "All Years Archive Directory"),
        ("pm_reports_base_dir", "PM Reports Base Directory")
    ]
    
    for key, name in required_dirs:
        path = paths.get(key, "")
        if not path:
            errors.append(f"{name}: Not configured")
        elif not os.path.exists(path):
            errors.append(f"{name}: Path does not exist - {path}")
    
    # Validate auto-generated template files (only if PM Reports Base is set)
    if paths.get("pm_reports_base_dir"):
        pm_workbook_template = paths.get("pm_workbook_template")
        biweekly_template = paths.get("biweekly_template")
        
        if pm_workbook_template and not os.path.isfile(pm_workbook_template):
            errors.append(f"PM Workbook Template not found: {pm_workbook_template}")
        
        if biweekly_template and not os.path.isfile(biweekly_template):
            errors.append(f"Bi-Weekly Meeting Template not found: {biweekly_template}")
    
    # Check for required files in directories
    if paths.get("all_years_dir"):
        main_file = os.path.join(paths["all_years_dir"], "All Years CR Report.xlsm")
        if not os.path.exists(main_file):
            errors.append(f"All Years CR Report.xlsm not found in {paths['all_years_dir']}")
    
    if paths.get("pm_contacts_dir"):
        contacts_file = _find_latest_market_contacts(paths["pm_contacts_dir"])
        if not contacts_file:
            errors.append(f"No perm_Market Contacts_Group*.xlsx found in {paths['pm_contacts_dir']}")
    
    return (len(errors) == 0, errors)

def get_file_paths_from_config(config):
    """
    Convert config structure to the FILES dictionary format used by pm_bulk.py
    """
    paths = config.get("paths", {})
    
    # Auto-generate template and output paths from PM Reports Base
    pm_reports_base = paths.get("pm_reports_base_dir", "")
    
    if pm_reports_base:
        # Auto-populate template paths
        if not paths.get("pm_workbook_template"):
            paths["pm_workbook_template"] = os.path.join(pm_reports_base, "Data", "Templates", "PM_Workbook_Template.xlsm")
        
        if not paths.get("biweekly_template"):
            paths["biweekly_template"] = os.path.join(pm_reports_base, "Data", "Templates", "Bi_Weekly_Meeting_Template.xlsm")
        
        if not paths.get("default_output_dir"):
            paths["default_output_dir"] = os.path.join(pm_reports_base, "Data", "Master")
    
    FILES = {
        'main': {
            'path': os.path.join(paths.get("all_years_dir", ""), "All Years CR Report.xlsm"),
            'sheet': None
        },
        'cpo_cancelled': {
            'path': os.path.join(paths.get("custom_data_dir", ""), "CPO Line cancelled.xlsx"),
            'sheet': 'Sheet1'
        },
        'tmo_lines': {
            'path': os.path.join(paths.get("custom_data_dir", ""), "TMO to modify CPO line with the True down value.xlsx"),
            'sheet': 'Sheet1'
        },
        'end_remarks': {
            'path': os.path.join(paths.get("custom_data_dir", ""), "End Remarks Custom updates.xlsx"),
            'sheet': 'End REmarks Custom'
        },
        'supplier_hold': {
            'path': os.path.join(paths.get("custom_data_dir", ""), "On Hold Supplier.xlsx"),
            'sheet': 'Supplier on Hold'
        },
        'market_contacts': {
            'path': _find_latest_market_contacts(paths.get("pm_contacts_dir", "")) or "",
            'sheet': 'Sheet1'
        }
    }
    
    return FILES

def print_config_summary(config):
    """
    Print a readable summary of the current configuration
    """
    print("\n" + "=" * 80)
    print("CURRENT CONFIGURATION")
    print("=" * 80)
    
    paths = config.get("paths", {})
    
    print("\nSharePoint Folders:")
    print(f"  Custom Data:        {paths.get('custom_data_dir', 'NOT SET')}")
    print(f"  PM Contacts:        {paths.get('pm_contacts_dir', 'NOT SET')}")
    print(f"  All Years Archive:  {paths.get('all_years_dir', 'NOT SET')}")
    print(f"  PM Reports Base:    {paths.get('pm_reports_base_dir', 'NOT SET')}")
    
    print("\nTemplate Files:")
    print(f"  PM Workbook:        {paths.get('pm_workbook_template', 'NOT SET')}")
    print(f"  Bi-Weekly Meeting:  {paths.get('biweekly_template', 'NOT SET')}")
    
    print("\nOutput Settings:")
    print(f"  Default Output Dir: {paths.get('default_output_dir', 'Script Directory')}")
    print(f"  Unfiltered Reports: {paths.get('unfiltered_output_dir', 'NOT SET')}")
    
    settings = config.get("settings", {})
    print("\nSettings:")
    print(f"  Auto-refresh:       {settings.get('auto_refresh_on_open', False)}")
    print(f"  Show Console:       {settings.get('show_console_output', True)}")
    print(f"  Create Backups:     {settings.get('create_backups', True)}")
    
    print("=" * 80)

if __name__ == "__main__":
    # Test the configuration manager
    print("Configuration Manager Test")
    print("-" * 80)
    
    # Load or create config
    config = load_config()
    
    # Print summary
    print_config_summary(config)
    
    # Validate
    is_valid, errors = validate_config(config)
    if is_valid:
        print("\n[OK] Configuration is valid")
    else:
        print("\n[ERROR] Configuration has errors:")
        for error in errors:
            print(f"  - {error}")