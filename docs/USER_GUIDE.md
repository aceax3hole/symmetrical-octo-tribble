# CR Report Generator - User Guide

## Quick Start

### 1. First Time Setup
1. Extract the ZIP file to your desired location (e.g., Desktop or Documents folder)
2. You should see:
   - `CR_Report_Generator.exe`
   - `pm_bulk.py`

3. Double-click `CR_Report_Generator.exe` to launch

4. Click the **Browse...** button and select `pm_bulk.py` from the same folder
   - This only needs to be done once - the path will be saved

### 2. Running Reports

#### Select a Workflow:
Choose from the available workflows based on what you need:

**Main Workflows** (Left side):
- **Generate Master Report** - Creates the main CR Status Report
- **Full Workflow (All Steps)** - Runs everything: Master + PM Reports + Bi-Weekly
- **Full Unfiltered Report** - Creates complete report with all items

**PM & Bi-Weekly Operations** (Right side):
- **Update PM Reports** - Refreshes all individual PM reports
- **Create Missing PM Reports** - Creates reports only for new PMs
- **Refresh PM Reports** - Refreshes existing PM reports
- **Split PM Bulk Updates** - Prepares workbooks for PM bulk updates
- **Merge PM Bulk Updates** - Brings PM updates back into master
- **Generate Bi-Weekly Report** - Creates bi-weekly meeting report
- **Merge Bi-Weekly Updates** - Merges bi-weekly data to master

#### Run the Workflow:
1. Select your desired workflow by clicking the radio button
2. Click **▶ Run Workflow**
3. Monitor progress in the output window
4. Wait for "Workflow completed successfully!" message

#### Stop a Running Workflow:
- Click **⏹ Stop** button
- Confirm when prompted
- Note: Stopping may leave files incomplete

### 3. Understanding the Output

The black output window shows:
- Real-time progress of the script
- File locations being processed
- Number of records processed
- Any errors or warnings
- Completion status

### 4. Where Are My Files?

Generated reports are saved to the locations defined in the original script:

- **Master Report**: Current working directory as `CR_Status_Report_YYYYMMDD.xlsx`
- **PM Reports**: `C:\Users\[your-username]\Nokia\National TMO Program - PM Update Reports\`
- **Bi-Weekly Reports**: Within the PM Reports structure
- **Unfiltered Report**: `C:\Users\[your-username]\Nokia\National TMO Program - PM Update Reports\Combined National CR Tracker\`

### 5. Common Workflows

#### Daily Master Report:
1. Select "Generate Master Report"
2. Click Run
3. Done!

#### Weekly Full Update:
1. Select "Full Workflow (All Steps)"
2. Click Run
3. This will:
   - Generate master report
   - Update all PM reports
   - Create bi-weekly report

#### Updating After PM Changes:
1. First: Select "Split PM Bulk Updates" → Run
2. PMs make their updates in Excel
3. Then: Select "Merge PM Bulk Updates" → Run

#### Bi-Weekly Meeting Preparation:
1. Select "Generate Bi-Weekly Report" → Run
2. After meeting: Select "Merge Bi-Weekly Updates" → Run

### 6. Troubleshooting

#### "Script not found" Error:
- Click Browse and select pm_bulk.py
- Make sure pm_bulk.py is in the same folder as the .exe

#### Excel Errors:
- Close all Excel windows
- Try running as Administrator (right-click .exe → "Run as administrator")
- Ensure Microsoft Excel is installed

#### SharePoint Access Denied:
- Check that SharePoint is synced to your computer
- Verify folder paths in File Explorer:
  - `C:\Users\[your-username]\Nokia\National TMO Program - Custom data for reporting purposes`
  - `C:\Users\[your-username]\Nokia\National TMO Program - PM Contacts List`
  - `C:\Users\[your-username]\OneDrive - Nokia\All Years Archive`
- Contact IT if folders are not syncing

#### Workflow Fails:
- Read the error message in the output window
- Check that all source files exist and are accessible
- Ensure you have write permissions to output folders
- Try running the workflow again

#### Process Takes Too Long:
- Large reports may take 5-15 minutes
- Watch the output window for progress
- Don't close the window - it's still working
- Look for "✓" checkmarks indicating completed steps

### 7. Tips for Success

✅ **DO:**
- Keep the EXE and pm_bulk.py in the same folder
- Close Excel before running workflows
- Monitor the output window for progress
- Wait for "Workflow completed successfully!" message
- Check the output folder for generated files

❌ **DON'T:**
- Close the program while a workflow is running
- Modify files while they're being processed
- Run multiple workflows simultaneously
- Delete pm_bulk.py (it's required!)

### 8. Keyboard Shortcuts

- **Alt + R** - Run Workflow (when run button is active)
- **Alt + S** - Stop Workflow (when stop button is active)
- **Ctrl + A** - Select all text in output window
- **Ctrl + C** - Copy selected text from output window

### 9. Getting Help

If you encounter issues:

1. **Check the output window** - It usually contains helpful error messages
2. **Look in the Troubleshooting section** above
3. **Try the workflow again** - Sometimes temporary glitches resolve themselves
4. **Contact your IT support** with:
   - Screenshot of the error message
   - Which workflow you were running
   - Copy of the output window text

### 10. System Requirements

- **Operating System**: Windows 10 or later
- **Excel**: Microsoft Excel must be installed
- **SharePoint**: SharePoint Desktop App synced
- **Disk Space**: ~100 MB free space
- **Permissions**: Access to Nokia SharePoint folders

---

## Frequently Asked Questions

**Q: Do I need Python installed?**
A: No! The .exe includes everything needed.

**Q: Can I run this on a Mac or Linux?**
A: No, this is Windows-only due to Excel automation requirements.

**Q: How do I update to a new version?**
A: Simply replace the old .exe with the new one. Your settings are preserved.

**Q: Can I move this to a different folder?**
A: Yes! Just move both the .exe and pm_bulk.py together.

**Q: What if I get a virus warning?**
A: This is a false positive. The .exe is safe. Contact IT to whitelist it.

**Q: Can multiple people use this at once?**
A: Yes, but they shouldn't process the same files simultaneously.

**Q: Where is my configuration saved?**
A: In `cr_report_config.json` next to the .exe. This stores your script path.

---

## Version History

**Version 1.0** (Initial Release)
- GUI wrapper for pm_bulk.py
- All workflow options supported
- Real-time output display
- Configuration persistence
- Progress indication

---

*Last Updated: February 2026*
