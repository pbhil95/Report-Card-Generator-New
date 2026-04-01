"""
shared/utils.py  -  Single source-of-truth utilities for all Report Card formats.

All functions here are stateless and independently testable.
Format-specific defaults (DEFAULT_SUBJECTS, load_subjects) remain in each
format's own python/ directory because they differ per class.

Usage in any format's python script:
    import sys, os as _os
    sys.path.insert(0, _os.path.join(_os.path.dirname(__file__), '..', '..', 'shared'))
    from utils import is_na_mark, is_ab_mark, to_proper_case, format_int, ...
"""

import math
import pandas as pd


# ---------------------------------------------
#  NA / Absent sentinel detection
# ---------------------------------------------

# Values that mean "this subject does not apply to this student".
# NA subjects are excluded from BOTH the marks total AND the subject count
# used in the percentage denominator.
_NA_STRINGS = {'NA', 'N/A', 'N.A', 'N.A.', 'NOT APPLICABLE'}

# Values that mean "student was absent for this exam".
# AB subjects contribute 0 to the marks total but ARE counted in the
# denominator (the subject still applies; the student just didn't sit it).
_AB_STRINGS = {'AB', 'ABSENT'}


def is_na_mark(val) -> bool:
    """
    Return True if *val* represents "Not Applicable" for a subject.

    NA subjects are excluded from both the total marks sum and the
    subject count used when calculating percentages, so the denominator
    reflects only the subjects that actually apply to the student.

    Examples:
        is_na_mark('NA')   -> True
        is_na_mark('N/A')  -> True
        is_na_mark(35)     -> False
        is_na_mark(None)   -> False   (None = data missing, not NA)
        is_na_mark(float('nan')) -> False
    """
    if val is None:
        return False
    try:
        if pd.isna(val):
            return False   # NaN = missing entry, not explicitly "NA"
    except (TypeError, ValueError):
        pass
    return str(val).strip().upper() in _NA_STRINGS


def is_ab_mark(val) -> bool:
    """
    Return True if *val* represents "Absent" for an exam sitting.

    AB subjects are counted in the denominator (subject still applies)
    but contribute 0 marks to the numerator.

    Examples:
        is_ab_mark('AB')     -> True
        is_ab_mark('Absent') -> True
        is_ab_mark(35)       -> False
    """
    if val is None:
        return False
    try:
        if pd.isna(val):
            return False
    except (TypeError, ValueError):
        pass
    return str(val).strip().upper() in _AB_STRINGS


# ---------------------------------------------
#  Text helpers
# ---------------------------------------------

# Words that must stay fully uppercased regardless of position.
# Add any domain-specific abbreviations here.
_PRESERVE_UPPER = {
    'PM', 'JNV', 'CBSE', 'KV', 'NVS', 'PGT', 'TGT', 'HOD',
    'USA', 'UK', 'UP', 'MP', 'HP', 'AP', 'SC', 'ST', 'OBC',
    'DNA', 'AI', 'IT', 'HR', 'PR', 'ID', 'UT',
}


def to_proper_case(text) -> str:
    """
    Convert text to Title Case while preserving known abbreviations
    (e.g. 'PM', 'JNV', 'CBSE') exactly as uppercase.

    Examples:
        'pm shri jnv almora'  -> 'PM Shri JNV Almora'
        'PM SHRI JNV ALMORA'  -> 'PM Shri JNV Almora'
        'john doe'            -> 'John Doe'
    """
    if text is None or str(text).strip() == '':
        return ''
    try:
        if pd.isna(text):
            return ''
    except (TypeError, ValueError):
        pass

    words = str(text).strip().split()
    result = []
    for word in words:
        upper = word.upper()
        if upper in _PRESERVE_UPPER:
            result.append(upper)
        else:
            result.append(word.capitalize())
    return ' '.join(result)


# ---------------------------------------------
#  Number formatters
# ---------------------------------------------

def format_int(val) -> str:
    """
    Safely convert a value to a rounded integer string.
    Passes NA / AB sentinel strings through unchanged so the HTML
    template's mc() macro can render the correct badge.
    Returns '' for blank / NaN / unconvertible values.
    """
    # Preserve sentinel strings exactly as-is for mc() macro
    if is_na_mark(val):
        return 'NA'
    if is_ab_mark(val):
        return 'AB'
    try:
        if val is None or (isinstance(val, float) and math.isnan(val)):
            return ''
        if pd.isna(val):
            return ''
        if isinstance(val, (int, float)):
            return str(int(round(float(val))))
        s = str(val).strip()
        if s == '':
            return ''
        return str(int(round(float(s))))
    except (ValueError, TypeError):
        return str(val) if val else ''


def format_float(val, decimals: int = 2) -> str:
    """
    Safely format a value to a fixed-decimal string.
    Returns '' for blank / NaN / unconvertible values.
    """
    try:
        if val is None or (isinstance(val, float) and math.isnan(val)):
            return ''
        if pd.isna(val):
            return ''
        f = float(val)
        return f"{f:.{decimals}f}"
    except (ValueError, TypeError):
        return str(val) if val else ''


# ---------------------------------------------
#  Grading
# ---------------------------------------------

def get_grade_from_mark(mark) -> str:
    """
    Convert a numeric mark (0-100) to an 8-point CBSE grade string.
    Returns '' if the value cannot be parsed.
    Does NOT handle NA/AB -- check those before calling this.
    """
    try:
        m = float(mark)
        if m >= 91:  return 'A1'
        if m >= 81:  return 'A2'
        if m >= 71:  return 'B1'
        if m >= 61:  return 'B2'
        if m >= 51:  return 'C1'
        if m >= 41:  return 'C2'
        if m >= 33:  return 'D'
        return 'E'
    except (ValueError, TypeError):
        return ''


def calculate_grade(marks) -> str:
    """
    NA-aware grade calculation for use in data processing (Excel output).
    Returns 'NA' for NA subjects, grade letter for numeric marks.
    Returns 'E (Needs Improvement)' for marks below 33.
    """
    if is_na_mark(marks):
        return 'NA'
    try:
        m = float(marks)
    except (TypeError, ValueError):
        return ''
    if m >= 91:   return 'A1'
    elif m >= 81: return 'A2'
    elif m >= 71: return 'B1'
    elif m >= 61: return 'B2'
    elif m >= 51: return 'C1'
    elif m >= 41: return 'C2'
    elif m >= 33: return 'D'
    else:         return 'E (Needs Improvement)'


def check_pass_fail(row, subjects: list) -> str:
    """
    CBSE rule: a student needs >= 33 in EVERY applicable subject to pass.

    NA subjects are skipped entirely -- they don't count against the student.
    AB subjects score 0 and ARE checked (absent = 0 < 33 -> Needs Improvement).

    'row' may be a pandas Series (from DataFrame.apply) or a plain dict.
    Returns 'Pass' or 'Needs Improvement'.
    """
    for sub in subjects:
        try:
            val = row.get(sub, 0) if hasattr(row, 'get') else row[sub]
            # NA -> subject not applicable, skip completely
            if is_na_mark(val):
                continue
            # AB -> absent = 0 marks, fails the >= 33 threshold
            if is_ab_mark(val):
                return 'Needs Improvement'
            if float(val if pd.notna(val) else 0) < 33:
                return 'Needs Improvement'
        except (TypeError, ValueError, KeyError):
            pass
    return 'Pass'


# ---------------------------------------------
#  APAR ID formatter
# ---------------------------------------------

def format_apar_id(val) -> tuple:
    """
    Format a 12-digit APAR ID as 'DDDD DDDD DDDD'.

    Returns:
        (formatted_string, valid: bool)
        valid=True  -> standard 12-digit ID or blank (blank is acceptable)
        valid=False -> non-standard ID returned as-is with a warning flag
    """
    try:
        is_na = pd.isna(val)
    except (TypeError, ValueError):
        is_na = False

    if is_na or val is None or str(val).strip() == '':
        return '', True   # blank is OK - student may not have one yet

    val_str = str(val).split('.')[0].strip()   # handle Excel float like 123456789012.0

    if len(val_str) == 12 and val_str.isdigit():
        return f"{val_str[:4]} {val_str[4:8]} {val_str[8:]}", True

    # Non-standard: return as-is with a warning flag
    return val_str, False


# ---------------------------------------------
#  Class progression
# ---------------------------------------------

_CLASS_MAP = {
    'I': 'II', 'II': 'III', 'III': 'IV', 'IV': 'V', 'V': 'VI',
    'VI': 'VII', 'VII': 'VIII', 'VIII': 'IX', 'IX': 'X',
    'X': 'XI', 'XI': 'XII',
}


def get_next_class(current_class_section: str) -> str:
    """
    Given a class-section string like 'IX-A', return the next class string.
    Returns 'Graduated' for Class XII, or 'Next Class' for unknown inputs.
    """
    parts = current_class_section.split('-')
    current_class = parts[0].strip()
    section = parts[1].strip() if len(parts) > 1 else ''

    if current_class == 'XII':
        return 'Graduated'

    next_class = _CLASS_MAP.get(current_class, '')
    if not next_class:
        return 'Next Class'

    return f"{next_class}-{section}" if section else next_class
