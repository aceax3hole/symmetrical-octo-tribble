# Quick Start - Build Your Application in 3 Steps

## 📦 What You're Building

A professional Windows application with:
- **Small EXE** (~15-25 MB) - Just the GUI
- **External Scripts** - pm_bulk.py and config_manager.py stay as .py files
- **Easy Updates** - Change Python files without rebuilding EXE
- **First-Run Wizard** - Guided setup for users
- **Settings Dialog** - Easy configuration management

---

## 🚀 Build Steps

### Step 1: Install Python Dependencies

Open Command Prompt in your folder and run:

```bash
py -m pip install -r requirements.txt
```

This installs:
- PyInstaller (to build the EXE)
- pandas, numpy, openpyxl, etc. (for pm_bulk.py to run)

Wait ~2-3 minutes for completion.

---

### Step 2: Build the Executable

Run this command:

```bash
py -m PyInstaller cr_report_generator.spec
```

**Or** just double-click `build_exe.bat` for automated build!

Build time: ~2-5 minutes

---

### Step 3: Package for Distribution

After building, create your distribution package:

```
CR_Report_Generator/
├── CR_Report_Generator.exe    ← From dist/ folder
├── pm_bulk.py                  ← Your updated script
└── config_manager.py           ← Configuration handler
```

Zip this folder and distribute!

---

## ✅ Quick Test

1. Go to the `dist` folder
2. Copy `pm_bulk.py` and `config_manager.py` there
3. Run `CR_Report_Generator.exe`
4. Complete the setup wizard with test paths
5. Try a workflow!

---

## 📂 What Each File Does

| File | Purpose | Size | In EXE? |
|------|---------|------|---------|
| **CR_Report_Generator.exe** | GUI Application | ~15-25 MB | N/A |
| **pm_bulk.py** | Data processing script | ~200 KB | ❌ No |
| **config_manager.py** | Path configuration | ~7 KB | ❌ No |
| **cr_report_config.json** | User settings | ~1 KB | Auto-created |

---

## 🎯 Why This Architecture?

**Lean EXE Benefits:**
✅ Smaller download size
✅ Faster builds
✅ Update scripts without rebuilding
✅ Users can customize config_manager.py

**User Experience:**
✅ First-run setup wizard
✅ Settings dialog for easy edits
✅ Configuration validation
✅ Clear error messages

---

## 🔧 Troubleshooting

### "py is not recognized"
Try using the full Python path:
```bash
C:\Python312\python.exe -m pip install -r requirements.txt
```

### "Permission denied" errors
Run Command Prompt as Administrator

### Build succeeds but EXE won't run
- Check antivirus (may quarantine new .exe files)
- Ensure config_manager.py is with the .exe

### "config_manager.py not found" when running
Copy config_manager.py to the same folder as the .exe!

---

## 📦 Complete Command Sequence

```bash
# Install everything
py -m pip install -r requirements.txt

# Build the EXE
py -m PyInstaller cr_report_generator.spec

# Test it
cd dist
# Copy pm_bulk.py and config_manager.py here first!
CR_Report_Generator.exe
```

---

**That's it! You're ready to build and distribute!** 🎉
