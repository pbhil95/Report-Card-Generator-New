"""
marks_processor.py  -  Calculate per-student summary statistics.

All logic here is pure (no I/O) and operates on the already-loaded
DataBundle caches, so it is fast and easy to unit-test.
"""

from __future__ import annotations
import logging
import pandas as pd
from typing import Any

from data_loader import DataBundle
from utils import get_grade_from_mark, is_na_mark, is_ab_mark

log = logging.getLogger('reportcard.XI')

# Class XI percentage is calculated on all opted subjects (skill subject excluded when flag set)


def _opted_subjects(roll: int, bundle: DataBundle) -> list[str]:
    """Return the list of subjects opted by this student."""
    combo = bundle.combo_cache.get(roll)
    if combo:
        opted = [s for s in bundle.subjects if combo.get(s) == '✓']
        if opted:
            return opted
    return bundle.subjects   # fallback: all subjects


def _grand_total(
    roll: int,
    opted: list[str],
    bundle: DataBundle,
) -> tuple[float, int]:
    """
    Sum grand-total marks across opted subjects for one student.

    Subjects whose grand-total cell contains an NA sentinel (e.g. 'NA',
    'N/A') are excluded from BOTH the running total and the subject count,
    so the percentage denominator correctly reflects only the subjects
    that actually apply to this student.

    Subjects marked AB (Absent) contribute 0 marks but ARE included in
    the count -- the subject applies; the student just didn't sit the exam.

    Returns:
        (total_marks: float, applicable_subject_count: int)
    """
    gt_cache = bundle.marks_cache.get('grand_total', {})
    row = gt_cache.get(roll, {})
    total = 0.0
    applicable_count = 0

    for subj in opted:
        v = row.get(subj)

        # Completely missing entry -- treat as not yet entered, skip silently
        if v is None or (isinstance(v, float) and pd.isna(v)):
            continue

        # "Not Applicable" -- subject doesn't apply to this student at all;
        # exclude from both numerator and denominator.
        if is_na_mark(v):
            continue

        # "Absent" -- subject applies but student scored 0; count it.
        if is_ab_mark(v):
            applicable_count += 1
            # total += 0 (implicitly)
            continue

        try:
            total += float(v)
            applicable_count += 1
        except (ValueError, TypeError):
            pass

    return total, applicable_count


def build_summary(bundle: DataBundle, exclude_skill_subject: bool = False) -> dict[int, dict[str, Any]]:
    """
    Return a dict keyed by roll number with summary stats:
        total_marks, percentage, grade, result, rank, opted_subjects
    """
    gt_cache = bundle.marks_cache.get('grand_total', {})
    if not gt_cache:
        return {}

    rows = []
    for roll in gt_cache:
        try:
            roll_int = int(roll)
        except (ValueError, TypeError):
            continue

        opted = _opted_subjects(roll_int, bundle)
        # When exclude_skill_subject is True, drop the last opted subject
        # (the skill/optional subject) from the summary calculation.
        pct_subjects = opted[:-1] if exclude_skill_subject and len(opted) > 1 else opted
        total, applicable_count = _grand_total(roll_int, pct_subjects, bundle)
        pct = round((total / (applicable_count * 100)) * 100, 2) if applicable_count > 0 else 0.0
        max_marks = len(pct_subjects) * 100

        rows.append({
            'roll':            roll_int,
            'total_marks':     round(total, 2),
            'percentage':      pct,
            'grade':           get_grade_from_mark(pct),
            'result':          'Pass' if pct >= 33 else 'Essential Repeat',
            'opted_subjects':  opted,             # full list for display
            'max_marks':       max_marks,
        })

    # Sort by percentage descending, assign rank (ties get the same rank)
    rows.sort(key=lambda r: r['percentage'], reverse=True)
    for i, r in enumerate(rows):
        if i == 0 or r['percentage'] != rows[i - 1]['percentage']:
            current_rank = i + 1
        r['rank'] = current_rank

    return {r['roll']: r for r in rows}
