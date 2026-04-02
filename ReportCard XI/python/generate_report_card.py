"""
generate_report_card.py  -  Main orchestration script.

Usage:
    python generate_report_card.py            # normal run
    python generate_report_card.py --dry-run  # validate data only; no HTML written

Responsibilities (delegated to sub-modules):
  data_loader       -> load every Excel sheet into memory-safe dicts
  validator         -> pre-flight checks; writes validation_report.txt
  marks_processor   -> rank / grade / percentage calculations
  student_builder   -> assemble per-student Jinja2 context dicts
  report_generator  -> render and write HTML files
"""

import sys
import argparse
from pathlib import Path

# -- Shared logger (must be imported before any sub-modules) -----------------
_LOGGER_READY = False
try:
    _shared_pkg = Path(__file__).resolve().parents[2] / 'shared'
    if str(_shared_pkg) not in sys.path:
        sys.path.insert(0, str(_shared_pkg.parent))
    from shared.logger import get_logger
    _LOGGER_READY = True
except Exception:
    pass

# -- Path setup (handles both script and frozen-exe execution) ----------------
if getattr(sys, 'frozen', False):
    BASE_DIR     = Path(sys.executable).parent
    INTERNAL_DIR = BASE_DIR / '_internal'
else:
    SCRIPT_DIR   = Path(__file__).resolve().parent
    BASE_DIR     = SCRIPT_DIR.parent if SCRIPT_DIR.name in ('src', 'python') else SCRIPT_DIR
    INTERNAL_DIR = BASE_DIR

# -- Directory resolution -----------------------------------------------------
def _find_dir(candidates):
    for c in candidates:
        if c.exists():
            return c
    return candidates[0]

TEMPLATES_DIR = _find_dir([
    BASE_DIR     / 'templates',
    INTERNAL_DIR / 'templates',
])

DATA_DIR = _find_dir([
    BASE_DIR     / '_data',
    INTERNAL_DIR / '_data',
])

OUTPUT_DIR   = BASE_DIR / 'output_reports'
ASSETS_DIR   = BASE_DIR
PHOTOS_DIR   = BASE_DIR / 'photos'
EXCEL_FILE   = DATA_DIR / 'complete_data.xlsx'

# -- Make src importable when run directly -----------------------------------
SRC_DIR = Path(__file__).resolve().parent
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from data_loader       import load_all
from marks_processor   import build_summary
from student_builder   import build_student
from report_generator  import ReportGenerator
from validator         import validate, write_report


# -----------------------------------------------------------------------------

def main(dry_run: bool = False, exclude_skill_subject: bool = False, roll_filter=None) -> None:
    if _LOGGER_READY:
        logger = get_logger('XI', BASE_DIR)
    else:
        import logging
        logger = logging.getLogger('reportcard.XI')
        if not logger.handlers:
            logging.basicConfig(level=logging.DEBUG)

    logger.info("🚀 Starting Report Card Generation...")
    if dry_run:
        logger.info("🔍 DRY-RUN MODE -- no HTML files will be written.")

    # -- 1. Load data -------------------------------------------------
    logger.info(f"📂 Loading data from: {EXCEL_FILE}")
    bundle = load_all(EXCEL_FILE)
    logger.info(f"✅ Loaded {len(bundle.students_df)} students, {len(bundle.subjects)} subjects.")
    if bundle.warnings:
        for w in bundle.warnings:
            logger.warning(f"⚠️  {w}")

    # -- 2. Validate --------------------------------------------------
    logger.info("🔎 Running pre-flight validation...")
    issues = validate(bundle)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    write_report(issues, OUTPUT_DIR / 'validation_report.txt')

    errors = [i for i in issues if i.severity == 'ERROR']
    if errors:
        logger.error(f"❌ {len(errors)} validation ERROR(s) found. Check validation_report.txt before printing.")
    elif issues:
        logger.warning(f"⚠️  {len(issues)} issue(s) noted. Review validation_report.txt.")
    else:
        logger.info("✅ Validation passed -- no issues found.")

    if dry_run:
        logger.info("✅ Dry-run complete. No HTML was written.")
        return

    # -- 3. Calculate summaries ---------------------------------------
    logger.info("🧮 Calculating ranks and percentages...")
    summary_map = build_summary(bundle, exclude_skill_subject=exclude_skill_subject)

    # -- 4. Set up renderer -------------------------------------------
    renderer = ReportGenerator(TEMPLATES_DIR, OUTPUT_DIR, ASSETS_DIR)
    school_logo  = renderer.copy_asset('logo')
    watermark    = renderer.copy_asset('watermark')
    school       = bundle.school

    # -- 5. Build + render per student --------------------------------
    # Apply roll filter if provided (Selected Students mode)
    if roll_filter:
        import pandas as pd
        bundle.students_df['Roll'] = pd.to_numeric(bundle.students_df['Roll'], errors='coerce')
        bundle.students_df = bundle.students_df[bundle.students_df['Roll'].isin(roll_filter)]
        logger.info(f"Roll filter applied: {sorted(roll_filter)} → {len(bundle.students_df)} student(s) selected.")

    all_students = []
    logger.info(f"📄 Generating {len(bundle.students_df)} individual reports...")

    for _, row in bundle.students_df.iterrows():
        roll = int(row['Roll'])
        summary = summary_map.get(roll, {
            'total_marks': 0, 'percentage': 0, 'grade': '',
            'result': '', 'rank': '', 'opted_subjects': bundle.subjects
        })

        student = build_student(row, summary, bundle, PHOTOS_DIR, exclude_skill_subject=exclude_skill_subject)
        all_students.append(student)

        try:
            renderer.render_individual(student, school, school_logo, watermark)
            logger.info(f"✅ Rendered: {student['report_filename']}")
        except Exception as e:
            logger.error(f"❌ Error rendering {student['name']} (Roll {roll}): {e}", exc_info=True)

    # -- 6. Combined report + dashboard -------------------------------
    logger.info("📊 Generating dashboard and combined report...")
    try:
        renderer.render_all_students(all_students, school, school_logo, watermark)
        renderer.render_dashboard(all_students, school)
        logger.info(f"✅ Dashboard  : {OUTPUT_DIR / 'index.html'}")
        logger.info(f"✅ All-in-one : {OUTPUT_DIR / 'all_students_report.html'}")
    except Exception as e:
        logger.error(f"❌ Error generating combined report: {e}", exc_info=True)

    logger.info(f"🎉 Done! {len(all_students)} report(s) in: {OUTPUT_DIR}")

    # -- 7. Safe cleanup: rename, don't delete ------------------------
    _archive_data_file()


def _archive_data_file() -> None:
    """Rename the processed data file instead of deleting it (audit trail)."""
    if not EXCEL_FILE.exists():
        return
    from datetime import datetime
    logger = get_logger('XI', BASE_DIR) if _LOGGER_READY else None
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    archive_name = DATA_DIR / f"complete_data_used_{stamp}.xlsx"
    try:
        EXCEL_FILE.rename(archive_name)
        if logger:
            logger.info(f"🗂️  Data archived as: {archive_name.name}")
        else:
            print(f"🗂️  Data archived as: {archive_name.name}")
    except Exception as e:
        if logger:
            logger.warning(f"⚠️  Could not archive data file (still locked?): {e}")
        else:
            print(f"⚠️  Could not archive data file (still locked?): {e}")


# -----------------------------------------------------------------------------

if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='JNV Report Card Generator')
    parser.add_argument(
        '--dry-run', action='store_true',
        help='Validate data and write validation_report.txt without generating HTML'
    )
    args = parser.parse_args()
    main(dry_run=args.dry_run)
