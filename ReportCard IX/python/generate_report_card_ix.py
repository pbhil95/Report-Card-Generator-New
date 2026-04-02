import pandas as pd
from jinja2 import Environment, FileSystemLoader
import shutil
from datetime import date
from pathlib import Path
import sys
import os as _os
import logging


def _fmt_date(val) -> str:
    """Convert a date value (datetime, date, or string) to dd-mm-yyyy."""
    if not val and val != 0:
        return date.today().strftime('%d-%m-%Y')
    if hasattr(val, 'strftime'):
        return val.strftime('%d-%m-%Y')
    s = str(val).strip()
    if len(s) == 10 and s[2] == '-' and s[5] == '-':
        return s
    if len(s) >= 10 and s[4] == '-' and s[7] == '-':
        return s[8:10] + '-' + s[5:7] + '-' + s[0:4]
    return s

if getattr(sys, 'frozen', False):
    BASE_DIR = Path(sys.executable).parent
else:
    SCRIPT_DIR = Path(__file__).resolve().parent
    BASE_DIR = SCRIPT_DIR.parent

# -- Shared logger (optional, graceful fallback) --------------------------------
_log = logging.getLogger('reportcard.IX')
try:
    _shared_root = SCRIPT_DIR.parents[1] if not getattr(sys, 'frozen', False) else Path(sys.executable).parents[1]
    if str(_shared_root) not in sys.path:
        sys.path.insert(0, str(_shared_root))
    from shared.logger import get_logger as _get_logger
    _log = _get_logger('IX', BASE_DIR)
except Exception:
    pass

# -- Shared utilities (from shared/utils.py) -----------------------------------
# In frozen .exe, PyInstaller bundles shared/ via pathex -- no path manipulation needed.
if not getattr(sys, 'frozen', False):
    sys.path.insert(0, _os.path.join(str(SCRIPT_DIR), '..', '..', 'shared'))
from utils import (
    to_proper_case, format_int, format_apar_id,
    is_na_mark, is_ab_mark, get_next_class,
)

# -- IX-specific config --------------------------------------------------------
from utils_ix import load_subjects

# -- Template / output names ---------------------------------------------------
INDIVIDUAL_TEMPLATE = 'student_template_ix.html'
COMBINED_TEMPLATE   = 'all_students_template_ix.html'
DASHBOARD_TEMPLATE  = 'dashboard_template.html'   # resolved from shared/templates/


# -- Path helpers --------------------------------------------------------------

def _derive_paths(base_dir: Path) -> dict:
    data_dir = base_dir / '_appdata'
    output_dir = base_dir / 'output_reports'
    return {
        'DATA_DIR':        data_dir,
        'EXCEL_FILE':      data_dir / 'complete_school_data.xlsx',
        'TEMPLATES_DIR':   base_dir / 'templates',
        'OUTPUT_DIR':      output_dir,
        'ASSETS_DIR':      base_dir,
        'PHOTOS_SOURCE':   base_dir / 'photos',
        'CONFIG_FILE':     base_dir / 'subjects_config.json',
        'COMBINED_OUTPUT': output_dir / 'all_students_report.html',
        'DASHBOARD_OUTPUT':output_dir / 'index.html',
    }


# -- Asset / file helpers ------------------------------------------------------

def ensure_output_structure(paths: dict):
    paths['OUTPUT_DIR'].mkdir(parents=True, exist_ok=True)
    fonts_src  = paths['TEMPLATES_DIR'] / 'fonts'
    fonts_dest = paths['OUTPUT_DIR'] / 'fonts'
    if fonts_src.exists() and not fonts_dest.exists():
        shutil.copytree(fonts_src, fonts_dest)


def handle_asset(filename_base: str, paths: dict) -> str:
    for ext in ['.png', '.jpg', '.jpeg', '.PNG', '.JPG']:
        src = paths['ASSETS_DIR'] / f"{filename_base}{ext}"
        if src.exists():
            dest = paths['OUTPUT_DIR'] / f"{filename_base}{ext}"
            shutil.copy2(src, dest)
            _log.info(f"Copied asset: {src.name}")
            return src.name
    _log.warning(f"Could not find asset '{filename_base}'")
    return ''


def get_student_photo(roll_no, paths: dict) -> str:
    for ext in ['.jpg', '.jpeg', '.png', '.JPG', '.JPEG', '.PNG']:
        photo = paths['PHOTOS_SOURCE'] / f"{roll_no}{ext}"
        if photo.exists():
            return f"../photos/{photo.name}"
    return ''


# -- Sheet pre-loading ---------------------------------------------------------

MARK_SHEETS = [
    'Marks in PWT-1', 'Marks in PWT-2', 'Best PWT12 Weightage',
    'T1 Multiple Assessment', 'T1 Portfolio Weightage', 'T1 Sub Enrichment',
    'Half Yearly Exam', 'T1 Total Marks',
    'Marks in PWT-3', 'Marks in PWT-4', 'Best PWT34 Weightage',
    'T2 Multiple Assessment', 'T2 Portfolio Weightage', 'T2 Sub Enrichment',
    'Annual Exam', 'T2 Total Marks',
    '40% of Term 1', '60% of Term 2', 'Overall Marks', 'Overall Grade',
]

def preload_mark_sheets(xls: pd.ExcelFile) -> dict:
    """
    Load ALL mark sheets ONCE into a nested dict before any student/subject loop.
    Shape: {sheet_name: {roll_no: {subject: value, ...}, ...}}

    CRITICAL: keep_default_na=False prevents pandas from converting the
    sentinel strings 'NA' / 'AB' into float NaN on read.  Without this,
    every NA cell would silently become NaN and lose its special meaning.

    Performance: pre-loading gives O(1) per-lookup instead of re-reading
    the file thousands of times (7 subjects × 16 sheets × N students).
    """
    cache = {}
    for sheet in MARK_SHEETS:
        try:
            # keep_default_na=False is the critical NA/AB preservation flag
            df = pd.read_excel(xls, sheet, keep_default_na=False)
            df.columns = df.columns.str.strip()
            df['Roll'] = pd.to_numeric(df['Roll'], errors='coerce')
            df = df.dropna(subset=['Roll'])
            df['Roll'] = df['Roll'].astype(int)
            cache[sheet] = df.set_index('Roll').to_dict('index')
        except Exception as e:
            _log.warning(f"Sheet load warning [{sheet}]: {e}")
            cache[sheet] = {}
    return cache


def get_mark_cached(cache: dict, sheet: str, roll, subj: str) -> str:
    """
    O(1) lookup into the pre-loaded mark cache.

    Returns:
      'NA'  -- if the cell holds a Not Applicable sentinel
      'AB'  -- if the cell holds an Absent sentinel
      '35'  -- rounded integer string for numeric values
      ''    -- if missing / blank
    """
    try:
        v = cache[sheet].get(roll, {}).get(subj, '')
        if v is None or v == '':
            return ''
        if isinstance(v, float) and pd.isna(v):
            return ''
        # Sentinel detection -- works because keep_default_na=False preserved strings
        if is_na_mark(v):
            return 'NA'
        if is_ab_mark(v):
            return 'AB'
        return format_int(v)
    except Exception:
        return ''


# -- Main ----------------------------------------------------------------------

def main(base_dir=None, progress_callback=None, exclude_skill_subject=False, roll_filter=None):
    """
    Accepts an optional base_dir so the GUI can pass its working directory
    without os.chdir().

    progress_callback(current: int, total: int) is called after each student
    so the GUI can show real per-student progress.

    roll_filter: optional set/list of roll numbers; when provided only those
    students are processed.
    """
    global BASE_DIR
    if base_dir:
        BASE_DIR = Path(base_dir)

    paths = _derive_paths(BASE_DIR)

    # Reload subjects fresh -- not frozen at import time
    subjects = load_subjects(paths['CONFIG_FILE'])
    _log.info(f"Using subjects: {', '.join(subjects)}")
    _log.info("Starting Report Card Generation...")

    ensure_output_structure(paths)

    shared_templates = BASE_DIR.parent / 'shared' / 'templates'
    # Shared templates come FIRST so dashboard_template.html and _macros.html
    # resolve to the shared versions; format-specific templates (student_template,
    # report_card_component, etc.) fall through to TEMPLATES_DIR as fallback.
    env = Environment(loader=FileSystemLoader(
        [str(shared_templates), str(paths['TEMPLATES_DIR'])]
    ))
    env.filters['replace']     = lambda s, old, new: s.replace(old, new)
    env.filters['proper_case'] = to_proper_case
    tmpl_individual = env.get_template(INDIVIDUAL_TEMPLATE)
    tmpl_combined   = env.get_template(COMBINED_TEMPLATE)
    tmpl_dashboard  = env.get_template(DASHBOARD_TEMPLATE)

    if not paths['EXCEL_FILE'].exists():
        _log.error(f"❌ {paths['EXCEL_FILE']} not found.")
        return

    xls = pd.ExcelFile(str(paths['EXCEL_FILE']))
    try:
        _generate(xls, paths, subjects, tmpl_individual, tmpl_combined,
                  tmpl_dashboard, progress_callback, exclude_skill_subject, roll_filter)
    finally:
        xls.close()


def _generate(xls, paths, subjects, tmpl_individual, tmpl_combined,
              tmpl_dashboard, progress_callback, exclude_skill_subject=False, roll_filter=None):
    """Inner worker -- runs with xls guaranteed to be closed by caller."""

    # -- School info -----------------------------------------------------------
    try:
        df_school = pd.read_excel(xls, 'SCHOOL INFO')
        df_school.columns = df_school.columns.str.strip()
        raw = df_school.iloc[0].to_dict()
        school_context = {
            'name':        to_proper_case(raw.get('SchoolName')),
            'address':     raw.get('Address'),
            'affiliation': raw.get('Affiliation'),
            'contact':     raw.get('Contact'),
            'session':     raw.get('Session'),
            'class':       str(raw.get('Class', '')).upper(),
            'section':     str(raw.get('Section', '')).upper(),
            'report_date': _fmt_date(raw.get('ReportDate')),
            **raw,
        }
        _log.info("Loaded School Info")
    except Exception as e:
        _log.warning(f"School info load warning: {e}")
        school_context = {'name': 'PM Shri JNV', 'session': '2024-25',
                          'class': 'IX', 'section': 'A'}

    # -- Students --------------------------------------------------------------
    df_students = pd.read_excel(xls, 'STUDENT INFO', keep_default_na=False)
    df_students.columns = df_students.columns.str.strip()
    df_students = df_students[
        df_students['Name'].notna() &
        (df_students['Name'].astype(str).str.strip() != '')
    ]
    df_students = df_students[df_students['Roll'].notna()]

    if 'Name' not in df_students.columns and 'Student Name' in df_students.columns:
        df_students.rename(columns={'Student Name': 'Name'}, inplace=True)

    # -- Roll filter (Selected Students mode) ----------------------------------
    if roll_filter:
        df_students['Roll'] = pd.to_numeric(df_students['Roll'], errors='coerce')
        df_students = df_students[df_students['Roll'].isin(roll_filter)]
        _log.info(f"Roll filter applied: {sorted(roll_filter)} → {len(df_students)} student(s) selected.")

    _log.info(f"Generating reports for {len(df_students)} students with valid names...")

    if len(df_students) == 0:
        _log.error("❌ No valid students found!")
        return

    # -- Other (non-mark) sheets -----------------------------------------------
    # keep_default_na=False so 'NA' grades in co-scholastic etc. survive as strings
    side_sheets = ['Co-Scholastic', 'Discipline', 'Skill Subject',
                   'Bagless Days', 'Attendance', 'Achievements',
                   'Overall Grade', 'Overall Marks']
    sheets = {}
    for name in side_sheets:
        try:
            df = pd.read_excel(xls, name, keep_default_na=False)
            df.columns = df.columns.str.strip()
            df['Roll'] = pd.to_numeric(df['Roll'], errors='coerce')
            df = df.dropna(subset=['Roll'])
            df['Roll'] = df['Roll'].astype(int)
            sheets[name] = df.set_index('Roll').to_dict('index')
        except Exception as e:
            _log.warning(f"Side sheet '{name}': {e}")
            sheets[name] = {}

    # -- Pre-load ALL mark sheets ONCE (performance + NA/AB correctness) -------
    _log.info("Pre-loading mark sheets into cache...")
    marks_cache = preload_mark_sheets(xls)

    # -- Summary merge ---------------------------------------------------------
    df_summary = pd.read_excel(xls, 'STUDENT SUMMARY', keep_default_na=False)
    df_summary.columns = df_summary.columns.str.strip()
    valid_cols = [c for c in ['Roll', 'TotalMarks', 'Percentage', 'Grade', 'Rank', 'Result', 'MaxMarks']
                  if c in df_summary.columns]
    df_merged = pd.merge(df_students, df_summary[valid_cols], on='Roll', how='left')

    # -- Assets ----------------------------------------------------------------
    logo_path      = handle_asset('logo', paths)
    watermark_path = handle_asset('watermark', paths)

    # -- Per-student loop ------------------------------------------------------
    all_students = []
    total = len(df_merged)

    for idx, (_, row) in enumerate(df_merged.iterrows()):
        roll = int(row['Roll'])
        name = to_proper_case(row['Name'])

        if not name or str(name).strip() == '':
            _log.warning(f"Skipping roll {roll} - empty name")
            continue

        father_name = to_proper_case(row.get('FatherName', ''))
        mother_name = to_proper_case(row.get('MotherName', ''))

        def get_data(sheet_name, col, default=''):
            try:
                val = sheets.get(sheet_name, {}).get(roll, {}).get(col, default)
                if val is None:
                    return default
                if isinstance(val, float) and pd.isna(val):
                    return default
                return val
            except Exception:
                return default

        skill_name_raw = get_data('Skill Subject', 'Skill Subject Name', 'Skill Subject')
        skill_name     = to_proper_case(skill_name_raw)

        # Skill status: NA-aware.
        # If Overall Marks for Skill Subject is 'NA', the subject does not
        # apply -- show 'N/A' status instead of pass/fail.
        skill_overall_val = sheets.get('Overall Marks', {}).get(roll, {}).get('Skill Subject', 0)
        if is_na_mark(skill_overall_val):
            skill_status = 'N/A'
            skill_marks  = 0
        elif is_ab_mark(skill_overall_val):
            skill_marks  = 0
            skill_status = "Not Qualified"   # absent = 0 < 33
        else:
            try:
                skill_marks = float(skill_overall_val or 0)
            except (ValueError, TypeError):
                skill_marks = 0
            skill_status = "Qualified" if skill_marks >= 33 else "Not Qualified"

        safe_name       = str(name).replace(" ", "_")
        report_filename = f"Report_{roll}_{safe_name}.html"
        class_section   = f"{school_context.get('class', 'IX')}-{school_context.get('section', 'A')}"
        next_class      = get_next_class(class_section)

        att_t1_p = get_data('Attendance', 'Term 1 Present', 0)
        att_t1_t = get_data('Attendance', 'Term 1 Total', 1)
        att_t2_p = get_data('Attendance', 'Term 2 Present', 0)
        att_t2_t = get_data('Attendance', 'Term 2 Total', 1)

        try:
            att_t1_p = float(att_t1_p or 0)
            att_t1_t = float(att_t1_t or 1)
            att_t2_p = float(att_t2_p or 0)
            att_t2_t = float(att_t2_t or 1)
        except (ValueError, TypeError):
            att_t1_p = att_t2_p = 0.0
            att_t1_t = att_t2_t = 1.0

        student_obj = {
            'name': name, 'roll': roll, 'roll_no': roll,
            'father': father_name, 'father_name': father_name,
            'mother_name': mother_name,
            'dob': row.get('DOB', ''),
            'apar_id': format_apar_id(row.get('AparId', ''))[0],
            'class_section': class_section,
            'session': school_context.get('session', '2025-26'),
            'date_of_issue': school_context.get('report_date', '31-03-2026'),
            'promotion_text': (f"🎓 Promoted to {next_class}"
                               if next_class != "Graduated" else "Graduated"),
            'marks': format_int(row.get('TotalMarks', 0)),
            'overall_total': format_int(row.get('TotalMarks', 0)),
            'overall_display': '{}/{}'.format(format_int(row.get('TotalMarks', 0)), int(row.get('MaxMarks', 600 if exclude_skill_subject else 700))),
            'exclude_skill_subject': exclude_skill_subject,
            'percentage': row.get('Percentage', 0),
            'grade': row.get('Grade', ''),
            'rank': row.get('Rank', ''),
            'result': row.get('Result', ''),
            'photo_path': get_student_photo(roll, paths),
            'report_filename': report_filename,
            'skill_name': skill_name,
            'skill_status': skill_status,
            'bagless_vac': get_data('Bagless Days', 'During Vacation'),
            'bagless_sch': get_data('Bagless Days', 'During School'),
            'sewa_t1':  get_data('Co-Scholastic', 'SEWA T1'),
            'sewa_t2':  get_data('Co-Scholastic', 'SEWA T2'),
            'phy_t1':   get_data('Co-Scholastic', 'Phy Ed T1'),
            'phy_t2':   get_data('Co-Scholastic', 'Phy Ed T2'),
            'art_t1':   get_data('Co-Scholastic', 'Art Ed T1'),
            'art_t2':   get_data('Co-Scholastic', 'Art Ed T2'),
            'music_t1': get_data('Co-Scholastic', 'Music T1'),
            'music_t2': get_data('Co-Scholastic', 'Music T2'),
            'comp_t1':  get_data('Co-Scholastic', 'Comp T1'),
            'comp_t2':  get_data('Co-Scholastic', 'Comp T2'),
            'disc_t1':  get_data('Discipline', 'Discipline T1'),
            'disc_t2':  get_data('Discipline', 'Discipline T2'),
            'att_t1_p': int(att_t1_p), 'att_t1_t': int(att_t1_t),
            'att_t1_pct': round(att_t1_p / max(att_t1_t, 1) * 100, 1),
            'att_t2_p': int(att_t2_p), 'att_t2_t': int(att_t2_t),
            'att_t2_pct': round(att_t2_p / max(att_t2_t, 1) * 100, 1),
            'att_overall_pct': round(
                (att_t1_p + att_t2_p) / max(att_t1_t + att_t2_t, 1) * 100, 1
            ),
            'achievement': get_data('Achievements', 'Achievement or Remarks', 'Nil'),
        }

        # -- Subject marks -- NA/AB-aware via cache -----------------------------
        subjects_data = []
        for subj in subjects:
            def cm(sheet, s=subj):
                return get_mark_cached(marks_cache, sheet, roll, s)

            display_name = skill_name if subj == 'Skill Subject' else subj
            subjects_data.append({
                'name': display_name,
                't1': {
                    'pwt1':      cm('Marks in PWT-1'),
                    'pwt2':      cm('Marks in PWT-2'),
                    'weightage': cm('Best PWT12 Weightage'),
                    'ma':        cm('T1 Multiple Assessment'),
                    'portfolio': cm('T1 Portfolio Weightage'),
                    'sea':       cm('T1 Sub Enrichment'),
                    'hy_exam':   cm('Half Yearly Exam'),
                    'total':     cm('T1 Total Marks'),
                },
                't2': {
                    'pwt3':      cm('Marks in PWT-3'),
                    'pwt4':      cm('Marks in PWT-4'),
                    'weightage': cm('Best PWT34 Weightage'),
                    'ma':        cm('T2 Multiple Assessment'),
                    'portfolio': cm('T2 Portfolio Weightage'),
                    'sea':       cm('T2 Sub Enrichment'),
                    'ann_exam':  cm('Annual Exam'),
                    'total':     cm('T2 Total Marks'),
                },
                'overall': {
                    'term1_40': cm('40% of Term 1'),
                    'term2_60': cm('60% of Term 2'),
                    'final':    cm('Overall Marks'),
                    'grade':    cm('Overall Grade'),
                },
            })

        student_obj['subjects'] = subjects_data
        all_students.append(student_obj)

        with open(paths['OUTPUT_DIR'] / report_filename, 'w', encoding='utf-8') as f:
            f.write(tmpl_individual.render({
                'student':         student_obj,
                'school_logo':     logo_path,
                'watermark_image': watermark_path,
                'school':          school_context,
                'fonts_path':      'fonts/',
            }))
        _log.info(f"✅ Rendered: {report_filename}")

        if progress_callback:
            progress_callback(idx + 1, total)

    # -- Combined report -------------------------------------------------------
    with open(paths['COMBINED_OUTPUT'], 'w', encoding='utf-8') as f:
        f.write(tmpl_combined.render({
            'students':        all_students,
            'school_logo':     logo_path,
            'watermark_image': watermark_path,
            'school':          school_context,
            'fonts_path':      'fonts/',
        }))

    # -- Dashboard -------------------------------------------------------------
    pass_count = sum(1 for s in all_students if s['result'] == 'Pass')
    try:
        avg_pct = round(
            sum(float(s['percentage']) for s in all_students) / max(len(all_students), 1), 1
        )
        top_pct = max((float(s['percentage']) for s in all_students), default=0)
    except (ValueError, TypeError):
        avg_pct = top_pct = 0

    with open(paths['DASHBOARD_OUTPUT'], 'w', encoding='utf-8') as f:
        f.write(tmpl_dashboard.render({
            'total_students':  len(all_students),
            'generation_date': date.today().strftime("%d-%m-%Y"),
            'students':        all_students,
            'school':          school_context,
            'school_logo':     logo_path,
            'fonts_path':      'fonts/',
            'pass_count':      pass_count,
            'fail_count':      len(all_students) - pass_count,
            'avg_percentage':  avg_pct,
            'top_percentage':  top_pct,
        }))

    _log.info(f"🎉 Success! Generated {len(all_students)} reports in: {paths['OUTPUT_DIR']}")


if __name__ == "__main__":
    main()
