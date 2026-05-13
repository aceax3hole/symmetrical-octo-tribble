# Distribution Checklist

## For Developers/IT Teams

### Pre-Build Checklist
- [ ] Python 3.8+ installed on build machine
- [ ] All required files in build directory:
  - [ ] pm_bulk_gui.py
  - [ ] pm_bulk.py (original script)
  - [ ] requirements.txt
  - [ ] cr_report_generator.spec
  - [ ] build_exe.bat
- [ ] No spaces in folder path (recommended)

### Build Process
- [ ] Run: `build_exe.bat` (or manual PyInstaller commands)
- [ ] Wait for build to complete (2-5 minutes)
- [ ] Verify `dist/CR_Report_Generator.exe` exists
- [ ] Check file size (~40-80 MB is normal)

### Testing Before Distribution
- [ ] Run `CR_Report_Generator.exe`
- [ ] Set path to pm_bulk.py
- [ ] Test "Generate Master Report" workflow
- [ ] Verify output file is created
- [ ] Test at least 2 other workflows
- [ ] Check that errors display properly
- [ ] Verify stop button works
- [ ] Close and reopen - confirm path is saved

### Package for Distribution
- [ ] Create new folder: `CR_Report_Generator_v1.0`
- [ ] Copy from `dist/`:
  - [ ] CR_Report_Generator.exe
- [ ] Copy from source:
  - [ ] pm_bulk.py
- [ ] Copy documentation:
  - [ ] USER_GUIDE.md (or PDF version)
  - [ ] README.md (optional)
- [ ] Create ZIP file
- [ ] Test ZIP extraction and .exe launch
- [ ] Scan ZIP with antivirus

### Distribution
- [ ] Upload to SharePoint/network share
- [ ] Send email to users with:
  - [ ] Link to download
  - [ ] Brief instructions
  - [ ] Support contact info
- [ ] Update documentation wiki/portal
- [ ] Train key users if needed

---

## For End Users

### First-Time Setup
- [ ] Download and extract ZIP file
- [ ] Verify both files present:
  - [ ] CR_Report_Generator.exe
  - [ ] pm_bulk.py
- [ ] Double-click CR_Report_Generator.exe
- [ ] Click "Browse" button
- [ ] Navigate to and select pm_bulk.py
- [ ] Path should now be saved

### Before Each Use
- [ ] Ensure SharePoint folders are synced
- [ ] Close all Excel windows
- [ ] Have write permissions to output folders

### Running a Workflow
- [ ] Select desired workflow (radio button)
- [ ] Click "▶ Run Workflow"
- [ ] Monitor output window
- [ ] Wait for completion message
- [ ] Check output folder for files

### If Problems Occur
- [ ] Read error in output window
- [ ] Check USER_GUIDE.md troubleshooting section
- [ ] Close Excel and try again
- [ ] Run as Administrator
- [ ] Contact IT support with:
  - [ ] Screenshot of error
  - [ ] Workflow you selected
  - [ ] Copy of output text

---

## Support Team Checklist

### User Reports Issue
- [ ] Ask which workflow failed
- [ ] Request screenshot of error
- [ ] Verify user has SharePoint access
- [ ] Check user's SharePoint sync status
- [ ] Confirm Excel is installed
- [ ] Try workflow yourself with user's permissions
- [ ] Check if issue is script-related or GUI-related

### Script Update Released
- [ ] Obtain new pm_bulk.py from development
- [ ] Test with existing .exe
- [ ] If compatible, distribute new pm_bulk.py only
- [ ] If not compatible, rebuild GUI and distribute both
- [ ] Update version number in documentation
- [ ] Notify users of update

### GUI Update Released
- [ ] Rebuild .exe with new pm_bulk_gui.py
- [ ] Full testing suite
- [ ] Package with current pm_bulk.py
- [ ] Update version in title bar
- [ ] Full distribution process
- [ ] Announce to users

---

## Monthly Maintenance

### Developer Tasks
- [ ] Review build process - still working?
- [ ] Check for Python/library updates
- [ ] Test on fresh Windows install
- [ ] Update documentation if needed
- [ ] Review user feedback

### Support Tasks  
- [ ] Compile common issues
- [ ] Update USER_GUIDE.md FAQ
- [ ] Check antivirus whitelist status
- [ ] Verify download links work
- [ ] Confirm support channel monitored

---

## Quarterly Review

- [ ] Survey users for satisfaction
- [ ] Collect feature requests
- [ ] Review error logs/reports
- [ ] Evaluate performance
- [ ] Plan improvements
- [ ] Update dependencies if needed
- [ ] Rebuild and redistribute

---

## Emergency Rollback Plan

If critical issue found:

- [ ] Notify users immediately - stop using current version
- [ ] Identify last working version
- [ ] Re-distribute previous version
- [ ] Document the issue
- [ ] Fix and test thoroughly
- [ ] Controlled re-release

---

## File Locations Reference

**Build Machine:**
```
C:\BuildFolder\
├── pm_bulk_gui.py
├── pm_bulk.py
├── requirements.txt
├── cr_report_generator.spec
├── build_exe.bat
├── build\ (created during build)
└── dist\
    └── CR_Report_Generator.exe
```

**Distribution Package:**
```
CR_Report_Generator_v1.0\
├── CR_Report_Generator.exe
├── pm_bulk.py
└── USER_GUIDE.md (or .pdf)
```

**User's Machine:**
```
[Any folder user chooses]\
├── CR_Report_Generator.exe
├── pm_bulk.py
└── cr_report_config.json (auto-created)
```

---

## Version Control

| Version | Date | Changes | Distributed To |
|---------|------|---------|----------------|
| 1.0 | 2026-02-16 | Initial release | All users |
| | | | |
| | | | |

---

## Contact Information

**Technical Support:**
[Your IT Support Contact]

**Developer:**
[Your Name/Team]

**Documentation:**
[SharePoint/Wiki Link]

---

*Keep this checklist updated as processes evolve*
