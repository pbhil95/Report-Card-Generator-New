"""
student_builder.py  -  Build the Jinja2 template context dict for one student.

All data lookups use the pre-built dict caches (O(1)) from data_loader.
No pandas I/O happens here.
"""

from __future__ import annotations
import pandas as pd
from typing import Any

from data_loader import DataBundle
from utils import (
    format_int, format_float, format_apar_id, to_proper_case, get_next_class,
    is_na_mark, is_ab_mark,
)


# ---------------------------------------------------------
#  Cache lookup helpers
# ---------------------------------------------------------

def _get_other(bundle: DataBundle, sheet: str, roll: int, col: str, default: Any = '') -> Any:
    row = bundle.other_cache.get(sheet, {}).get(roll, {})
    v = row.get(col)
    return v if (v is not None and not (isinstance(v, float) and pd.isna(v))) else default


def _get_gs(bundle: DataBundle, roll: int, col: str, default: str = 'A1') -> str:
    row = bundle.gs_cache.get(roll, {})
    v = row.get(col)
    return str(v) if (v is not None and not (isinstance(v, float) and pd.isna(v))) else default


def _get_mark(bundle: DataBundle, sheet_key: str, roll: int, subject: str) -> str:
    """
    Return the display value for one cell in the marks table.

    * Numeric / convertible  -> rounded integer string  e.g. '35'
    * NA sentinel (N/A etc.) -> 'NA'   (cell will render as "NA" in HTML)
    * AB sentinel (Absent)   -> 'AB'
    * Missing / NaN          -> ''
    """
    row = bundle.marks_cache.get(sheet_key, {}).get(roll, {})
    v = row.get(subject)
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ''
    if is_na_mark(v):
        return 'NA'
    if is_ab_mark(v):
        return 'AB'
    return format_int(v)


def _get_photo_path(photos_source, roll: int) -> str:
    for ext in ['.jpg', '.jpeg', '.png', '.JPG', '.JPEG', '.PNG']:
        p = photos_source / f"{roll}{ext}"
        if p.exists():
            return f"../photos/{roll}{ext}"
    return ''


# ---------------------------------------------------------
#  Public builder
# ---------------------------------------------------------

def build_student(
    row: pd.Series,
    summary: dict,          # single student summary dict from marks_processor
    bundle: DataBundle,
    photos_source,          # pathlib.Path
    exclude_skill_subject: bool = False,
) -> dict:
    """
    Assemble and return the complete template context dict for one student.
    """
    school = bundle.school
    roll = int(row['Roll'])
    name = to_proper_case(row['Name'])
    father_name = to_proper_case(row.get('FatherName', ''))
    mother_name = to_proper_case(row.get('MotherName', ''))

    # -- Summary stats -------------------------------------------------
    total_marks  = format_float(summary.get('total_marks', ''), 0)
    percentage   = format_float(summary.get('percentage', ''), 2)
    grade        = summary.get('grade', '')
    rank         = summary.get('rank', '')
    result       = summary.get('result', '')
    opted_subjects = summary.get('opted_subjects', bundle.subjects)

    # -- Misc ----------------------------------------------------------
    class_section = f"{school.get('class', 'VI')}-{school.get('section', 'A')}"
    next_class = get_next_class(class_section)

    apar_raw = row.get('AparId', '')
    apar_formatted, apar_valid = format_apar_id(apar_raw)

    photo_path = _get_photo_path(photos_source, roll)

    safe_name = name.replace(' ', '_').replace('/', '_')
    report_filename = f"Report_{roll}_{safe_name}.html"

    # -- Attendance ----------------------------------------------------
    att_t1_p = format_int(_get_other(bundle, 'Attendance', roll, 'Term 1 Present', 0))
    att_t1_t = format_int(_get_other(bundle, 'Attendance', roll, 'Term 1 Total',   0))
    att_t2_p = format_int(_get_other(bundle, 'Attendance', roll, 'Term 2 Present', 0))
    att_t2_t = format_int(_get_other(bundle, 'Attendance', roll, 'Term 2 Total',   0))

    def _pct(p_str, t_str):
        try:
            p, t = float(p_str or 0), float(t_str or 0)
            return round(p / t * 100, 1) if t > 0 else 0.0
        except (ValueError, TypeError):
            return 0.0

    att_t1_pct      = _pct(att_t1_p, att_t1_t)
    att_t2_pct      = _pct(att_t2_p, att_t2_t)
    try:
        tot_p = (float(att_t1_p or 0) + float(att_t2_p or 0))
        tot_t = (float(att_t1_t or 0) + float(att_t2_t or 0))
        att_overall_pct = round(tot_p / tot_t * 100, 1) if tot_t > 0 else 0.0
    except (ValueError, TypeError):
        att_overall_pct = 0.0

    # -- Per-student skill subject name (from 'Skill Subject' sheet) --
    _raw_skill = _get_other(bundle, 'Skill Subject', roll, 'Skill Subject Name', '')
    skill_display_name = to_proper_case(str(_raw_skill).strip()) if _raw_skill else ''

    # -- Build subject rows --------------------------------------------
    subjects_data = []
    for idx, subj in enumerate(opted_subjects):
        is_skill = (idx == len(opted_subjects) - 1)
        display_name = skill_display_name if is_skill and skill_display_name else subj

        def gm(key, s=subj):
            return _get_mark(bundle, key, roll, s)

        subjects_data.append({
            'name': display_name,
            't1': {
                'ut1':                  gm('pwt1'),
                'ut2':                  gm('pwt2'),
                'best_ut':              gm('best_ut12'),
                'hy_exam':              gm('hy'),
                'practical':            gm('t1_prac'),
                'theory_total':         gm('hy_total'),
                'theory_converted_100': gm('hy_conv'),
                'weightage_40':         gm('term1_wt'),
            },
            't2': {
                'ut3':                  gm('pwt3'),
                'ut4':                  gm('pwt4'),
                'best_ut':              gm('best_ut34'),
                'annual_exam':          gm('annual'),
                'practical':            gm('t2_prac'),
                'theory_total':         gm('yearly_total'),
                'theory_converted_100': gm('yearly_conv'),
                'weightage_60':         gm('term2_wt'),
            },
            'overall': {
                'theory_weightage_total': gm('theory_final_100'),
                'theory_converted':       gm('theory_final_mm'),
                'practical_average':      gm('practical_avg'),
                'total_marks':            gm('grand_total'),
                'grade':                  gm('grades'),
            },
        })

    return {
        # Identity
        'name':           name,
        'roll':           roll,
        'roll_no':        roll,
        'father':         father_name,
        'father_name':    father_name,
        'mother_name':    mother_name,
        'dob':            row.get('DOB', ''),
        'apar_id':        apar_formatted,
        'apar_valid':     apar_valid,

        # Class / session
        'class_section':  class_section,
        'session':        school.get('session', '2024-25'),
        'date_of_issue':  school.get('report_date', '31-03-2025'),
        'promotion_text': (
            f"🎓 Promoted to {next_class}" if next_class != 'Graduated'
            else '🎓 Graduated'
        ),

        # Academics summary
        'marks':          total_marks,
        'overall_total':  total_marks,
        'overall_display': '{}/{}'.format(total_marks, summary.get('max_marks', len(opted_subjects) * 100 if not exclude_skill_subject else (len(opted_subjects) - 1) * 100)),
        'overall_max':    summary.get('max_marks', len(opted_subjects) * 100),
        'exclude_skill_subject': exclude_skill_subject,
        'percentage':     percentage,
        'grade':          grade,
        'rank':           rank,
        'result':         result,

        # Media
        'photo_path':       photo_path,
        'report_filename':  report_filename,

        # Co-scholastic
        'sewa_t1':  _get_other(bundle, 'Co-Scholastic', roll, 'SEWA T1',    'A'),
        'sewa_t2':  _get_other(bundle, 'Co-Scholastic', roll, 'SEWA T2',    'A'),
        'phy_t1':   _get_other(bundle, 'Co-Scholastic', roll, 'Phy Ed T1',  'A'),
        'phy_t2':   _get_other(bundle, 'Co-Scholastic', roll, 'Phy Ed T2',  'A'),

        # Discipline
        'disc_t1':  _get_other(bundle, 'Discipline', roll, 'Discipline T1', 'A'),
        'disc_t2':  _get_other(bundle, 'Discipline', roll, 'Discipline T2', 'A'),

        # Attendance
        'att_t1_p':       att_t1_p,
        'att_t1_t':       att_t1_t,
        'att_t2_p':       att_t2_p,
        'att_t2_t':       att_t2_t,
        'att_t1_pct':     att_t1_pct,
        'att_t2_pct':     att_t2_pct,
        'att_overall_pct': att_overall_pct,

        # Bagless days
        'bagless_vac': _get_other(bundle, 'Bagless Days', roll, 'During Vacation', 'YES'),
        'bagless_sch': _get_other(bundle, 'Bagless Days', roll, 'During School',   'YES'),

        # Achievement
        'achievement': _get_other(bundle, 'Achievements', roll, 'Achievement or Remarks', '-- Nil --'),

        # General studies
        'general_studies_t1': _get_gs(bundle, roll, 'Grade T1', 'A1'),
        'general_studies_t2': _get_gs(bundle, roll, 'Grade T2', 'A1'),

        # Subjects table
        'subjects': subjects_data,
    }
