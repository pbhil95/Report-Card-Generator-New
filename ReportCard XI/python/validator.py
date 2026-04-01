"""
validator.py  -  Pre-flight data validation before HTML generation.

Produces a structured list of issues and writes a human-readable
validation_report.txt alongside the output HTML files so teachers
can spot data-entry mistakes before printing.
"""

from __future__ import annotations
import logging
from dataclasses import dataclass, field
from pathlib import Path
from datetime import datetime
from typing import Any

import pandas as pd

from data_loader import DataBundle
from utils import format_apar_id

log = logging.getLogger('reportcard.XI')


@dataclass
class ValidationIssue:
    severity: str      # 'ERROR' | 'WARNING' | 'INFO'
    roll: int | None
    name: str
    message: str


def validate(bundle: DataBundle) -> list[ValidationIssue]:
    """Run all validation checks and return a list of issues."""
    issues: list[ValidationIssue] = []

    gt_cache   = bundle.marks_cache.get('grand_total', {})
    combo_cache = bundle.combo_cache
    students_df = bundle.students_df

    student_rolls = set()
    for _, row in students_df.iterrows():
        try:
            student_rolls.add(int(row['Roll']))
        except (ValueError, TypeError):
            pass

    marks_rolls = set(int(r) for r in gt_cache if r == r)  # excludes NaN

    # 1. Students with data but no entry in STUDENT INFO (orphan marks)
    for roll in marks_rolls - student_rolls:
        issues.append(ValidationIssue('WARNING', roll, '?',
            f"Roll {roll} has marks data but is missing from STUDENT INFO."))

    # 2. Students in STUDENT INFO with no marks at all
    for roll in student_rolls - marks_rolls:
        name = _name(students_df, roll)
        issues.append(ValidationIssue('WARNING', roll, name,
            "Student has no marks in Grand_Total_100."))

    # 3. Per-student checks
    for _, row in students_df.iterrows():
        try:
            roll = int(row['Roll'])
        except (ValueError, TypeError):
            continue

        name = str(row.get('Name', '?'))

        # 3a. APAR ID format
        raw_apar = row.get('AparId', '')
        _, valid = format_apar_id(raw_apar)
        if not valid and str(raw_apar).strip():
            issues.append(ValidationIssue('WARNING', roll, name,
                f"APAR ID '{raw_apar}' is not exactly 12 digits."))

        # 3b. Missing photo
        # (photo validation is done later via get_photo_path -- just note absent ones)

        # 3c. Subject combination: opted subjects
        combo = combo_cache.get(roll, {})
        if combo:
            opted = [s for s in bundle.subjects if combo.get(s) == '✓']
            if not opted:
                issues.append(ValidationIssue('ERROR', roll, name,
                    "No subjects marked as opted (✓) in Subject_Combination."))
        else:
            issues.append(ValidationIssue('INFO', roll, name,
                "No Subject_Combination row found; all subjects assumed opted."))

        # 3d. Marks range checks for opted subjects
        combo_row = combo_cache.get(roll, {})
        opted_subjs = [s for s in bundle.subjects if combo_row.get(s, '✓') == '✓']

        for sheet_key, expected_max in [
            ('pwt1', 40), ('pwt2', 40), ('pwt3', 40), ('pwt4', 40),
        ]:
            sheet_row = bundle.marks_cache.get(sheet_key, {}).get(roll, {})
            for subj in opted_subjs:
                try:
                    v = sheet_row.get(subj)
                    if v is not None and not (isinstance(v, float) and pd.isna(v)):
                        fv = float(v)
                        if fv < 0 or fv > expected_max:
                            issues.append(ValidationIssue('ERROR', roll, name,
                                f"{sheet_key.upper()} '{subj}': {v} is outside "
                                f"valid range [0, {expected_max}]."))
                except (ValueError, TypeError):
                    pass

    # 4. Propagated loader warnings
    for w in bundle.warnings:
        issues.append(ValidationIssue('INFO', None, '--', w))

    return issues


def write_report(issues: list[ValidationIssue], output_path: Path) -> None:
    """Write a human-readable validation report to a text file."""
    errors   = [i for i in issues if i.severity == 'ERROR']
    warnings = [i for i in issues if i.severity == 'WARNING']
    infos    = [i for i in issues if i.severity == 'INFO']

    lines = [
        "=" * 70,
        "  REPORT CARD GENERATOR -- VALIDATION REPORT",
        f"  Generated: {datetime.now().strftime('%d-%m-%Y %H:%M:%S')}",
        "=" * 70,
        "",
        f"  ❌ ERRORS   : {len(errors)}",
        f"  ⚠️  WARNINGS : {len(warnings)}",
        f"  ℹ️  INFO     : {len(infos)}",
        "",
    ]

    if not issues:
        lines += ["  ✅ No issues found. Data looks clean!", ""]
    else:
        for severity, group in [('ERROR', errors), ('WARNING', warnings), ('INFO', infos)]:
            if not group:
                continue
            lines.append(f"{'-'*70}")
            lines.append(f"  {severity}S")
            lines.append(f"{'-'*70}")
            for iss in group:
                roll_tag = f"[Roll {iss.roll}] " if iss.roll is not None else ""
                name_tag = f"({iss.name}) " if iss.name and iss.name != '--' else ""
                lines.append(f"  {roll_tag}{name_tag}{iss.message}")
            lines.append("")

    lines.append("=" * 70)

    output_path.write_text("\n".join(lines), encoding='utf-8')
    log.info(f"📋 Validation report written: {output_path}")


def _name(students_df: pd.DataFrame, roll: int) -> str:
    rows = students_df[students_df['Roll'] == roll]
    if not rows.empty:
        return str(rows.iloc[0].get('Name', '?'))
    return '?'
