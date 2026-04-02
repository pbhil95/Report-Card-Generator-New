"""
data_loader.py  -  Loads and caches every sheet from complete_data.xlsx.

Key design decisions:
  1. The ExcelFile handle is opened once, every sheet read into memory, then
     the handle is explicitly closed before any processing begins.
  2. All per-student lookups use plain dict access (O(1)) instead of
     DataFrame.loc() calls inside a loop (previously very slow).
  3. Returns a structured DataBundle dataclass so callers never touch pandas.
"""

from __future__ import annotations
import logging
import pandas as pd
from datetime import date
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from utils import to_proper_case

log = logging.getLogger('reportcard.XI')


def _fmt_date(val) -> str:
    """Convert a date value (datetime, date, or string) to dd-mm-yyyy."""
    if not val and val != 0:
        return date.today().strftime('%d-%m-%Y')
    if hasattr(val, 'strftime'):
        return val.strftime('%d-%m-%Y')
    s = str(val).strip()
    # If already in dd-mm-yyyy format, return as-is
    if len(s) == 10 and s[2] == '-' and s[5] == '-':
        return s
    # Handle yyyy-mm-dd (ISO format from pandas)
    if len(s) >= 10 and s[4] == '-' and s[7] == '-':
        return s[8:10] + '-' + s[5:7] + '-' + s[0:4]
    return s


# ---------------------------------------------------------
#  Return type
# ---------------------------------------------------------

@dataclass
class DataBundle:
    school:          dict
    subjects:        list[str]            # ordered subject names
    students_df:     pd.DataFrame         # raw STUDENT INFO frame
    combo_cache:     dict                 # {roll: {subj: '✓'/'✗'}}
    marks_cache:     dict                 # {sheet_key: {roll: {subj: value}}}
    other_cache:     dict                 # {sheet_name: {roll: {col: value}}}
    gs_cache:        dict                 # {roll: {col: value}}
    warnings:        list[str] = field(default_factory=list)


# ---------------------------------------------------------
#  Internal helpers
# ---------------------------------------------------------

def _df_to_roll_dict(df: pd.DataFrame) -> dict[int, dict[str, Any]]:
    """Convert a Roll-indexed DataFrame to {roll_int: {col: value}} dict."""
    if df.empty:
        return {}
    result = {}
    for roll, row in df.iterrows():
        try:
            result[int(roll)] = row.to_dict()
        except (ValueError, TypeError):
            pass
    return result


# ---------------------------------------------------------
#  Public API
# ---------------------------------------------------------

MARKS_SHEET_NAMES: dict[str, str] = {
    'pwt1':              'Marks in PWT-1',
    'pwt2':              'Marks in PWT-2',
    'pwt3':              'Marks in PWT-3',
    'pwt4':              'Marks in PWT-4',
    't1_prac':           'T1 Practical-IA Marks',
    't2_prac':           'T2 Practical-IA Marks',
    'hy':                'Half Yearly Exam',
    'annual':            'Annual Exam',
    'best_ut12':         'Best_UT12',
    'best_ut34':         'Best_UT34',
    'hy_total':          'HY_Theory_Total',
    'hy_conv':           'HY_Converted_100',
    'term1_wt':          'Term1_Weightage_40',
    'yearly_total':      'Yearly_Theory_Total',
    'yearly_conv':       'Yearly_Converted_100',
    'term2_wt':          'Term2_Weightage_60',
    'theory_final_100':  'Theory_Final_100',
    'theory_final_mm':   'Theory_Final_MM',
    'practical_avg':     'Practical_Avg',
    'grand_total':       'Grand_Total_100',
    'grades':            'Grades',
}

OTHER_SHEET_NAMES = [
    'Co-Scholastic',
    'Discipline',
    'Bagless Days',
    'Attendance',
    'Achievements',
    'Skill Subject',
]


def load_all(excel_path: Path) -> DataBundle:
    """
    Read the entire workbook into memory, close the file handle,
    and return a DataBundle ready for processing.
    """
    warnings: list[str] = []

    if not excel_path.exists():
        log.error(f"❌ Data file not found: {excel_path}")
        raise FileNotFoundError(f"Data file not found: {excel_path}")

    xls = pd.ExcelFile(str(excel_path))

    try:
        # -- School info ------------------------------------------------
        try:
            df_school = pd.read_excel(xls, 'SCHOOL INFO')
            df_school.columns = df_school.columns.str.strip()
            raw = df_school.iloc[0].to_dict()
            school = {
                'name':        to_proper_case(raw.get('School Name', raw.get('SchoolName', 'School Name'))),
                'address':     raw.get('Address', ''),
                'affiliation': raw.get('Affiliation', ''),
                'contact':     raw.get('Contact', ''),
                'session':     raw.get('Session', '2024-25'),
                'class':       str(raw.get('Class', 'VI')).upper(),
                'section':     str(raw.get('Section', 'A')).upper(),
                'report_date': _fmt_date(raw.get('Report Date', raw.get('ReportDate', ''))),
            }
        except Exception as e:
            warnings.append(f"SCHOOL INFO issue ({e}). Using defaults.")
            school = {
                'name': 'PM Shri JNV', 'session': '2024-25',
                'class': 'VI', 'section': 'A',
                'address': '', 'affiliation': '', 'contact': '',
                'report_date': date.today().strftime('%d-%m-%Y'),
            }

        # -- Subjects ---------------------------------------------------
        df_subjects = pd.read_excel(xls, 'Subject_Master')
        df_subjects.columns = df_subjects.columns.str.strip()
        df_subjects = df_subjects.dropna(subset=['Subject Name'])
        subjects: list[str] = df_subjects['Subject Name'].astype(str).str.strip().tolist()
        subjects = [s for s in subjects if s]

        # -- Subject combination ----------------------------------------
        try:
            df_combo = pd.read_excel(xls, 'Subject_Combination')
            df_combo.columns = df_combo.columns.str.strip()
            df_combo['Roll'] = pd.to_numeric(df_combo['Roll'], errors='coerce')
            df_combo = df_combo.dropna(subset=['Roll']).set_index('Roll')
            combo_cache: dict = _df_to_roll_dict(df_combo)
        except Exception as e:
            warnings.append(f"Subject_Combination unavailable ({e}).")
            combo_cache = {}

        # -- Student info -----------------------------------------------
        df_students = pd.read_excel(xls, 'STUDENT INFO')
        df_students.columns = df_students.columns.str.strip()
        df_students = df_students.dropna(subset=['Name'])
        df_students['Roll'] = pd.to_numeric(df_students['Roll'], errors='coerce')
        df_students = df_students.dropna(subset=['Roll']).reset_index(drop=True)

        # -- Marks sheets -> nested dict cache --------------------------
        marks_cache: dict[str, dict] = {}
        for key, sheet_name in MARKS_SHEET_NAMES.items():
            try:
                # keep_default_na=False prevents pandas from converting the
                # sentinel strings "NA" / "AB" into float NaN on read.
                # Without this, every "NA" cell comes back as NaN and
                # _get_mark() returns '' instead of 'NA'.
                df = pd.read_excel(xls, sheet_name, keep_default_na=False)
                df.columns = df.columns.str.strip()
                df['Roll'] = pd.to_numeric(df['Roll'], errors='coerce')
                df = df.dropna(subset=['Roll']).set_index('Roll')
                marks_cache[key] = _df_to_roll_dict(df)
            except Exception as e:
                warnings.append(f"Could not load '{sheet_name}': {e}")
                marks_cache[key] = {}

        # -- Other sheets -----------------------------------------------
        other_cache: dict[str, dict] = {}
        for sheet_name in OTHER_SHEET_NAMES:
            try:
                df = pd.read_excel(xls, sheet_name)
                df.columns = df.columns.str.strip()
                df['Roll'] = pd.to_numeric(df['Roll'], errors='coerce')
                df = df.dropna(subset=['Roll']).set_index('Roll')
                other_cache[sheet_name] = _df_to_roll_dict(df)
            except Exception:
                other_cache[sheet_name] = {}

        # -- General Studies --------------------------------------------
        try:
            df_gs = pd.read_excel(xls, 'General Studies')
            df_gs.columns = df_gs.columns.str.strip()
            df_gs['Roll'] = pd.to_numeric(df_gs['Roll'], errors='coerce')
            df_gs = df_gs.dropna(subset=['Roll']).set_index('Roll')
            gs_cache: dict = _df_to_roll_dict(df_gs)
        except Exception as e:
            warnings.append(f"General Studies unavailable ({e}).")
            gs_cache = {}

    finally:
        # -- CRITICAL: close handle before any further processing -------
        xls.close()

    return DataBundle(
        school=school,
        subjects=subjects,
        students_df=df_students,
        combo_cache=combo_cache,
        marks_cache=marks_cache,
        other_cache=other_cache,
        gs_cache=gs_cache,
        warnings=warnings,
    )
