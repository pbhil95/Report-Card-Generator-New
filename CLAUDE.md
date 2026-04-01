# JNV Report Card Generator Suite — CLAUDE.md

## Project Overview

A desktop application suite for generating CBSE report cards for Jawahar Navodaya Vidyalaya (JNV) schools. Supports three class ranges with separate GUIs and data pipelines. Outputs individual HTML report cards and a collective dashboard from Excel data input.

**Version:** 4.0
**Target OS:** Windows 10/11 64-bit
**Distribution:** Standalone `.exe` installer (no Python required for end users)

---

## Architecture

Three nearly-identical format-specific code paths live side by side:

| Directory | Covers | Main GUI |
|-----------|--------|----------|
| `ReportCard VI-VIII/` | Classes 6–8 | `gui_report_card.py` |
| `ReportCard IX/` | Class 9 | `gui_report_card_ix.py` |
| `ReportCard XI/` | Classes 11–12 | `ReportCardGUI.py` |

Shared utilities live in `shared/` and are reused across all three formats.

### Data Pipeline (per format)

```
Excel Input (.xlsx)
  → Tkinter GUI (file/photo selection)
    → Create Template (Excel generation)
      → Create Complete Data (data validation & enrichment)
        → Generate Report Card (Jinja2 HTML rendering)
          → Output HTML Reports + Dashboard
```

### Excel Sheet Schema

Each input workbook uses these standardized sheets:
- `SCHOOL INFO`, `STUDENT INFO`, `Subject_Master`, `Subject_Combination`
- Marks sheets: `PWT-1/2/3/4`, `Half Yearly`, `Annual`, etc.
- `Co-Scholastic`, `Discipline`, `Attendance`, `Achievements`

### Mark Sentinels

- `NA` / `N/A` — subject doesn't apply; excluded from totals and percentages
- `AB` / `ABSENT` — student absent; counts as 0, subject still included

---

## Key Files

```
build_all.py                 # Master build orchestrator (794 lines)
install_requirements.py      # Dependency installer
test_suite.py                # Full QA test suite (3,038 lines)
ReportCard_All.iss           # Inno Setup installer script
shared/utils.py              # Common utility functions
shared/logger.py             # Thread-safe rotating file logger
```

Per-format structure (example for XI):
```
ReportCard XI/python/
  ReportCardGUI.py           # Main Tkinter GUI (4,779 lines)
  data_loader.py             # Excel sheet caching
  validator.py               # Data validation
  marks_processor.py         # Mark calculations
  student_builder.py         # Student data assembly
  report_generator.py        # Orchestrates HTML generation
  generate_report_card.py    # Jinja2 rendering
  create_complete_data.py    # Data enrichment
  test_utils.py              # Unit tests
```

---

## Commands

### Install Dependencies
```bash
python install_requirements.py
```
Installs: `pandas`, `numpy`, `openpyxl`, `jinja2`, `pyinstaller`

### Run Tests
```bash
python test_suite.py
```

### Build

```bash
# Build a single format
python build_all.py vi      # Class VI-VIII
python build_all.py ix      # Class IX
python build_all.py xi      # Class XI

# Build all three formats + unified installer
python build_all.py
# → Installer_Output/JNV_ReportCards_All_v4.0.exe
```

### Run a format directly (development)
```bash
python "ReportCard VI-VIII/python/gui_report_card.py"
python "ReportCard IX/python/gui_report_card_ix.py"
python "ReportCard XI/python/ReportCardGUI.py"
```

---

## Build System

`build_all.py` dynamically generates PyInstaller `.spec` files per format. Key PyInstaller strategy:
- Aggressively excludes unused packages (`matplotlib`, `scipy`, `jupyter`, etc.)
- Bundles `shared/`, templates, and required libs with each format
- The Inno Setup installer deduplicates `_internal/` across the three formats

Logs are written to format-specific paths:
- `ReportCard XI/logs/reportcard_xi.log`
- `ReportCard IX/logs/reportcard_ix.log`
- `ReportCard VI-VIII/logs/reportcard_vi_viii.log`

---

## Photos

Student photos are stored outside the `_internal` bundle:
- Location: `ReportCard <format>/photos/`
- Named by roll number: `1.jpg`, `25.png`
- Formats: JPG or PNG
- Missing photos are handled gracefully

---

## Configuration

| File | Purpose |
|------|---------|
| `ReportCard_All.iss` | Inno Setup script — installs to `{userdocs}\JNV Report Cards\` |
| `ReportCard IX/python/subjects_config.json` | Class IX subject definitions |
| `.claude/settings.local.json` | Bash command permission whitelist for Claude Code |

---

## Code Conventions

- GUI files are large monoliths (2,800–4,800 lines) by design — don't refactor into smaller files without a clear reason.
- Each format directory is intentionally self-contained. Cross-format changes often need to be applied in all three places.
- `shared/logger.py` must remain thread-safe — the XI format uses progress bars with threading.
- Jinja2 templates live in `<format>/templates/`. The XI format's `base_report.html` is ~39 KB and contains embedded CSS.
- No git repository — use file backups before destructive changes.
