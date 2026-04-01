"""
create_complete_data.py -- JNV Data Processing (Class VI-VIII)

NA / AB sentinel handling:
  NA  = "Not Applicable" -- subject excluded from BOTH numerator and denominator.
        The term-total denominator is scaled proportionally so the total is
        always expressed out of 100 even when some components are NA.
  AB  = "Absent" -- student was absent; contributes 0 marks but the assessment
        IS counted in the denominator (the subject still applies).

CRITICAL: keep_default_na=False is used on every pd.read_excel() call so that
the strings 'NA' and 'AB' in the Excel file are never silently converted to NaN.
"""

import pandas as pd
import numpy as np
import os
from pathlib import Path
import sys
import os as _os
import ctypes
import json


if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).parent
else:
    SCRIPT_DIR = Path(__file__).resolve().parent
    BASE_DIR = SCRIPT_DIR.parent

# -- Shared utilities (from shared/utils.py) -----------------------------------
if not getattr(sys, 'frozen', False):
    sys.path.insert(0, _os.path.join(str(SCRIPT_DIR), '..', '..', 'shared'))
from utils import (
    is_na_mark, is_ab_mark, calculate_grade, check_pass_fail,
)

# -- VI-VIII-specific subject defaults -----------------------------------------

DEFAULT_SUBJECTS = [
    "English", "Hindi", "Punjabi", "Mathematics", "Science",
    "Social Science", "Art Education", "Physical Education", "Vocational Education"
]

def load_subjects(config_file: Path) -> list:
    if config_file.exists():
        try:
            with open(config_file, "r") as f:
                return json.load(f).get("subjects", DEFAULT_SUBJECTS)
        except Exception:
            pass
    return DEFAULT_SUBJECTS


def _derive_paths(base_dir: Path) -> dict:
    data_dir = base_dir / "_appdata"
    return {
        "DATA_DIR":    data_dir,
        "INPUT_FILE":  base_dir / "primary_data_input.xlsx",
        "OUTPUT_FILE": data_dir / "complete_school_data.xlsx",
        "TEMP_FILE":   data_dir / "temp_primary_input.xlsx",
        "CONFIG_FILE": base_dir / "subjects_config.json",
    }


def _ensure_appdata(data_dir: Path):
    data_dir.mkdir(exist_ok=True)
    if sys.platform == "win32":
        try:
            ctypes.windll.kernel32.SetFileAttributesW(str(data_dir), 0x02)
        except Exception:
            pass


# -- Temp file creation --------------------------------------------------------

def create_temp_clean_file(paths: dict, subjects: list) -> bool:
    print("Creating Temporary Clean File...")
    input_file = paths["INPUT_FILE"]
    temp_file  = paths["TEMP_FILE"]

    try:
        if not input_file.exists():
            print(f"ERROR: Input file not found: {input_file}")
            return False

        xls = pd.ExcelFile(input_file)

        # keep_default_na=False: prevent pandas converting 'NA' -> NaN
        std_info = pd.read_excel(xls, "STUDENT INFO", keep_default_na=False)
        std_info.columns = std_info.columns.str.strip()
        std_info["Roll"] = pd.to_numeric(std_info["Roll"], errors="coerce")
        std_info["Name"] = std_info["Name"].astype(str).str.strip()

        valid_students = std_info[
            std_info["Roll"].notna() &
            (std_info["Roll"] > 0) &
            (std_info["Name"] != "") &
            (std_info["Name"].str.lower() != "nan")
        ].copy()

        if valid_students.empty:
            print("ERROR: No valid students found. Check Roll numbers and Names in STUDENT INFO.")
            return False

        # Use stable, integer Roll list for alignment
        valid_row_idx = valid_students.index.tolist()
        valid_students["Roll"] = valid_students["Roll"].astype(int)
        valid_rolls = valid_students["Roll"].tolist()

        print(f"   - Found {len(valid_students)} valid students.")

        with pd.ExcelWriter(temp_file, engine="openpyxl") as writer:
            valid_students.to_excel(writer, sheet_name="STUDENT INFO", index=False)

            for sheet_name in xls.sheet_names:
                if sheet_name == "STUDENT INFO":
                    continue

                # CRITICAL: preserve 'NA' and 'AB' strings
                df = pd.read_excel(xls, sheet_name, keep_default_na=False)
                df.columns = df.columns.str.strip()

                if sheet_name == "SCHOOL INFO":
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
                    continue

                n = len(valid_students)

                if "Roll" in df.columns:
                    roll_series = pd.to_numeric(df["Roll"], errors="coerce")
                    if roll_series.dropna().empty:
                        # Roll column exists but has no numeric values (e.g., formulas not evaluated)
                        print(f"   - WARNING: '{sheet_name}' Roll values not numeric -- using row order.")
                        df_clean = df.reindex(valid_row_idx)
                        df_clean.reset_index(drop=True, inplace=True)
                    else:
                        # Align by Roll to avoid row-order misassignment
                        df_roll = df.copy()
                        df_roll["Roll"] = roll_series
                        df_roll = df_roll.dropna(subset=["Roll"])
                        df_roll = df_roll[df_roll["Roll"] > 0]

                        if df_roll["Roll"].duplicated().any():
                            dupes = df_roll.loc[df_roll["Roll"].duplicated(), "Roll"].tolist()
                            print(f"   - WARNING: '{sheet_name}' has duplicate Roll(s) {dupes} -- keeping first.")
                            df_roll = df_roll.drop_duplicates(subset=["Roll"], keep="first")

                        if len(df_roll) < n:
                            print(f"   - WARNING: '{sheet_name}' had only {len(df_roll)} valid roll rows for {n} students -- missing rows will be blank.")

                        df_roll["Roll"] = df_roll["Roll"].astype(int)
                        df_roll = df_roll.set_index("Roll")

                        if "Name" in df_roll.columns:
                            df_roll.drop(columns=["Name"], inplace=True)

                        df_clean = df_roll.reindex(valid_rolls)
                        df_clean.reset_index(drop=True, inplace=True)
                else:
                    # No Roll column -- fall back to row-order selection
                    df_clean = df.reindex(valid_row_idx)
                    df_clean.reset_index(drop=True, inplace=True)

                if "Roll" in df_clean.columns:
                    df_clean.drop(columns=["Roll"], inplace=True)
                if "Name" in df_clean.columns:
                    df_clean.drop(columns=["Name"], inplace=True)

                df_clean.insert(0, "Name", valid_students["Name"].values)
                df_clean.insert(0, "Roll", valid_students["Roll"].values)

                for subject in subjects:
                    if subject not in df_clean.columns:
                        df_clean[subject] = 0

                df_clean.to_excel(writer, sheet_name=sheet_name, index=False)
                print(f"   - Standardised sheet: {sheet_name}")

        xls.close()
        print(f"Temporary file created: {temp_file.name}")
        return True

    except Exception as e:
        print(f"ERROR in create_temp_clean_file: {e}")
        import traceback
        traceback.print_exc()
        return False


# -- NA/AB-aware numeric extraction -------------------------------------------

def _extract_marks_with_masks(df: pd.DataFrame, subjects: list, n_students: int,
                               sheet_key: str, blank_is_na: bool = False):
    """
    For one marks sheet return three parallel arrays of shape
    (n_students, n_subjects):

      numeric  - float   NA/AB cells -> 0.0
      na_mask  - bool    True = cell is NA  (subject not applicable)
      ab_mask  - bool    True = cell is AB  (student absent)

    blank_is_na=True  -> blank cells treated as NA (PWT not conducted).
    blank_is_na=False -> blank cells stay 0.0 (data not entered yet).
                        A blank_mask is returned for deferred NA inference
                        (e.g. blank HY when both UTs are also NA).
    """
    n_subj = len(subjects)
    numeric    = np.zeros((n_students, n_subj), dtype=float)
    na_mask    = np.zeros((n_students, n_subj), dtype=bool)
    ab_mask    = np.zeros((n_students, n_subj), dtype=bool)
    blank_mask = np.zeros((n_students, n_subj), dtype=bool)

    for j, subj in enumerate(subjects):
        if subj not in df.columns:
            na_mask[:, j] = True
            print(f"      [{sheet_key}] Column '{subj}' missing -- treated as NA")
            continue

        col = df[subj]
        for i in range(n_students):
            v = col.iloc[i] if i < len(col) else None

            is_blank = (
                v is None
                or (isinstance(v, float) and pd.isna(v))
                or (str(v).strip() == '')
            )

            if is_blank:
                if blank_is_na:
                    na_mask[i, j] = True
                else:
                    # Track blank for deferred NA inference in non-PWT sheets
                    blank_mask[i, j] = True
            elif is_na_mark(v):
                na_mask[i, j] = True
            elif is_ab_mark(v):
                ab_mask[i, j] = True
                numeric[i, j] = 0.0
            else:
                try:
                    numeric[i, j] = float(v)
                except (ValueError, TypeError):
                    numeric[i, j] = 0.0

    return numeric, na_mask, ab_mask, blank_mask


# -- Main calculation ----------------------------------------------------------

def generate_complete_data(paths: dict, subjects: list, main_subjects_only: bool = False):
    print("Generating Final Report...")
    temp_file   = paths["TEMP_FILE"]
    output_file = paths["OUTPUT_FILE"]

    xls = None
    try:
        if not temp_file.exists():
            print("ERROR: Temp file not found.")
            return

        xls = pd.ExcelFile(temp_file)

        # -- Load student list -------------------------------------------------
        df_students = pd.read_excel(xls, "STUDENT INFO", keep_default_na=False)
        df_students.columns = df_students.columns.str.strip()
        df_students["Roll"] = pd.to_numeric(df_students["Roll"], errors="coerce").astype(int)
        n_students = len(df_students)
        rolls = df_students["Roll"].tolist()
        print(f"   Loaded STUDENT INFO: {n_students} students")

        # -- Helper: load a sheet Roll-indexed --------------------------------
        def _load_sheet(name):
            try:
                df = pd.read_excel(xls, name, keep_default_na=False)
                df.columns = df.columns.str.strip()
                if "Roll" in df.columns:
                    df["Roll"] = pd.to_numeric(df["Roll"], errors="coerce").astype(int)
                    df.set_index("Roll", inplace=True)
                return df
            except Exception as e:
                print(f"   Warning loading '{name}': {e}")
                return pd.DataFrame()

        # -- Sheets where blank = "test not conducted" (NA) -------------------
        blank_is_na_sheets = {'pwt1', 'pwt2', 'pwt3', 'pwt4'}

        sheet_map = {
            'pwt1':   'Marks in PWT-1',
            'pwt2':   'Marks in PWT-2',
            'pwt3':   'Marks in PWT-3',
            'pwt4':   'Marks in PWT-4',
            't1_ma':  'T1 Multiple Assessment',
            't1_port':'T1 Portfolio Weightage',
            't1_se':  'T1 Sub Enrichment',
            'hy':     'Half Yearly Exam',
            't2_ma':  'T2 Multiple Assessment',
            't2_port':'T2 Portfolio Weightage',
            't2_se':  'T2 Sub Enrichment',
            'annual': 'Annual Exam',
        }

        raw_dfs     = {}
        numerics    = {}
        na_masks    = {}
        ab_masks    = {}
        blank_masks = {}   # blank cells in non-PWT sheets (for deferred NA inference)
        na_log      = []
        ab_log      = []

        for key, sheet_name in sheet_map.items():
            df_raw = _load_sheet(sheet_name)

            if df_raw.empty:
                dummy_num = np.zeros((n_students, len(subjects)), dtype=float)
                dummy_na  = np.ones ((n_students, len(subjects)), dtype=bool)
                dummy_ab  = np.zeros((n_students, len(subjects)), dtype=bool)
                raw_dfs[key]     = pd.DataFrame(0, index=rolls, columns=subjects)
                numerics[key]    = dummy_num
                na_masks[key]    = dummy_na
                ab_masks[key]    = dummy_ab
                blank_masks[key] = dummy_ab.copy()  # no blanks when sheet is missing
                print(f"   Warning: '{sheet_name}' missing -- all values treated as NA")
                continue

            df_aligned = df_raw.reindex(rolls)

            num, na_m, ab_m, blank_m = _extract_marks_with_masks(
                df_aligned, subjects, n_students, key,
                blank_is_na=(key in blank_is_na_sheets)
            )
            raw_dfs[key]     = df_aligned
            numerics[key]    = num
            na_masks[key]    = na_m
            ab_masks[key]    = ab_m
            blank_masks[key] = blank_m

            for i in range(n_students):
                roll = rolls[i]
                for j, subj in enumerate(subjects):
                    if na_m[i, j]:
                        na_log.append(f"  Roll {roll:>3} | {subj:<25} | {sheet_name}")
                    elif ab_m[i, j]:
                        ab_log.append(f"  Roll {roll:>3} | {subj:<25} | {sheet_name}")

            print(f"   Loaded: {sheet_name}")

        # -- Load non-mark sheets ----------------------------------------------
        other_sheets = {}
        for name in ['SCHOOL INFO', 'Co-Scholastic', 'Discipline', 'Skill Subject',
                     'Bagless Days', 'Attendance', 'Achievements']:
            other_sheets[name] = _load_sheet(name)

        print("Calculating Marks (NA/AB aware)...")

        # -- PWT best-of-two (NA/AB-aware) ------------------------------------
        # NA = test not conducted -> excluded from denominator (both must be NA).
        # AB = absent -> scores 0, still counted in denominator.
        # Priority: both NA -> NA | one NA -> use other | both AB -> AB=0 |
        #           one AB one numeric -> numeric wins | neither -> max
        def _best_of_two(num_a, na_a, ab_a, num_b, na_b, ab_b):
            both_na    = na_a & na_b
            only_a_na  = na_a & ~na_b
            only_b_na  = na_b & ~na_a
            neither_na = ~na_a & ~na_b
            best = np.where(both_na,    0.0,
                   np.where(only_a_na,  num_b,
                   np.where(only_b_na,  num_a,
                   np.where(neither_na, np.maximum(num_a, num_b),
                   0.0))))
            result_ab = ab_a & ab_b & ~both_na
            return best, both_na, result_ab

        best12, na_best12, ab_best12 = _best_of_two(
            numerics['pwt1'], na_masks['pwt1'], ab_masks['pwt1'],
            numerics['pwt2'], na_masks['pwt2'], ab_masks['pwt2'],
        )
        best34, na_best34, ab_best34 = _best_of_two(
            numerics['pwt3'], na_masks['pwt3'], ab_masks['pwt3'],
            numerics['pwt4'], na_masks['pwt4'], ab_masks['pwt4'],
        )

        # -- Auto-infer NA for blank non-PWT T1/T2 components -----------------
        # If both UTs (PWT1+PWT2) are NA AND a non-PWT assessment was blank
        # (not explicitly entered), the student was not in school that term ->
        # treat the blank cell as NA too.  Applies only for NA, not AB.
        for _key in ['t1_ma', 't1_port', 't1_se', 'hy']:
            _inferred = na_best12 & blank_masks[_key]
            na_masks[_key] = na_masks[_key] | _inferred
        for _key in ['t2_ma', 't2_port', 't2_se', 'annual']:
            _inferred = na_best34 & blank_masks[_key]
            na_masks[_key] = na_masks[_key] | _inferred

        # VI-VIII PWT conversion: best of 40 -> weighted to 20
        # (divide by 2, i.e. 40-mark test -> 20-mark weightage)
        pwt12_wt = np.where(na_best12, 0.0, np.round(best12 / 2, 1))
        pwt34_wt = np.where(na_best34, 0.0, np.round(best34 / 2, 1))

        # VI-VIII HY/Annual conversion: 80 marks -> 50 marks (× 0.625)
        # For NA/AB cells numerics[] already holds 0.0; we apply conversion
        # to all cells and let the mask handle suppression later.
        hy_50     = np.where(na_masks['hy'],     0.0,
                    np.where(ab_masks['hy'],     0.0,
                    np.round(numerics['hy'] * 0.625, 1)))
        annual_50 = np.where(na_masks['annual'], 0.0,
                    np.where(ab_masks['annual'], 0.0,
                    np.round(numerics['annual'] * 0.625, 1)))

        # -- Term totals (NA-aware, proportionally scaled to 100) -------------
        # Component max-marks for VI-VIII (must sum to 100):
        #   PWT weightage : 20   MA : 10   Portfolio : 10   SEA : 10   HY/Annual : 50
        _T1_MAX = {'pwt': 20, 'ma': 10, 'port': 10, 'se': 10, 'hy': 50}
        _T2_MAX = {'pwt': 20, 'ma': 10, 'port': 10, 'se': 10, 'ann': 50}
        _TERM_FULL_MAX = 100

        def _safe(key):
            return numerics[key].copy()

        def _all_na(*masks):
            result = masks[0].copy()
            for m in masks[1:]:
                result = result & m
            return result

        def _scale_to_100(raw_sum, na_components, max_map):
            """
            Scale raw_sum to 100 by dividing by the actual achievable max.
            Only NA components reduce the max -- AB does not (student expected to sit it).
            """
            actual_max = np.full_like(raw_sum, float(_TERM_FULL_MAX))
            for na_m, key in na_components:
                actual_max -= np.where(na_m, float(max_map[key]), 0.0)
            safe_max = np.where(actual_max > 0, actual_max, 1.0)
            return np.round(raw_sum / safe_max * _TERM_FULL_MAX, 1)

        na_t1_all = _all_na(
            na_best12, na_masks['t1_ma'], na_masks['t1_port'],
            na_masks['t1_se'], na_masks['hy']
        )
        t1_raw = (
            pwt12_wt
            + np.where(na_masks['t1_ma'],   0.0, _safe('t1_ma'))
            + np.where(na_masks['t1_port'], 0.0, _safe('t1_port'))
            + np.where(na_masks['t1_se'],   0.0, _safe('t1_se'))
            + hy_50     # already zeroed for NA/AB via hy_50 calculation above
        )
        t1_scaled = _scale_to_100(t1_raw, [
            (na_best12,          'pwt'),
            (na_masks['t1_ma'],  'ma'),
            (na_masks['t1_port'],'port'),
            (na_masks['t1_se'],  'se'),
            (na_masks['hy'],     'hy'),
        ], _T1_MAX)

        na_t2_all = _all_na(
            na_best34, na_masks['t2_ma'], na_masks['t2_port'],
            na_masks['t2_se'], na_masks['annual']
        )
        t2_raw = (
            pwt34_wt
            + np.where(na_masks['t2_ma'],   0.0, _safe('t2_ma'))
            + np.where(na_masks['t2_port'], 0.0, _safe('t2_port'))
            + np.where(na_masks['t2_se'],   0.0, _safe('t2_se'))
            + annual_50
        )
        t2_scaled = _scale_to_100(t2_raw, [
            (na_best34,           'pwt'),
            (na_masks['t2_ma'],  'ma'),
            (na_masks['t2_port'],'port'),
            (na_masks['t2_se'],  'se'),
            (na_masks['annual'], 'ann'),
        ], _T2_MAX)

        t1_total = np.where(na_t1_all, 0.0, t1_scaled)
        t2_total = np.where(na_t2_all, 0.0, t2_scaled)

        # -- Weightages & overall ----------------------------------------------
        # Dynamic weightage: if one term fully NA, the other gets 100%
        # (e.g. student joined mid-year -> T1 all NA -> T2 carries 100%)
        t1_factor = np.where(na_t1_all, 0.0, np.where(na_t2_all, 1.0, 0.4))
        t2_factor = np.where(na_t2_all, 0.0, np.where(na_t1_all, 1.0, 0.6))
        term1_40  = np.round(t1_total * t1_factor, 1)
        term2_60  = np.round(t2_total * t2_factor, 1)

        na_overall  = na_t1_all & na_t2_all
        overall_raw = np.where(na_overall, 0.0, np.round(term1_40 + term2_60, 0))

        # -- Helper: ndarray -> DataFrame with NA/AB patches --------------------
        def _to_df(arr, na_mask_2d, ab_mask_2d=None):
            out = pd.DataFrame(arr, index=rolls, columns=subjects).astype(object)
            for j, subj in enumerate(subjects):
                na_idx = np.where(na_mask_2d[:, j])[0]
                out.iloc[na_idx, out.columns.get_loc(subj)] = 'NA'
                if ab_mask_2d is not None:
                    ab_idx = np.where(ab_mask_2d[:, j])[0]
                    out.iloc[ab_idx, out.columns.get_loc(subj)] = 'AB'
            out.index.name = 'Roll'
            return out

        # -- Patch raw input sheets (restore NA/AB strings before export) ------
        for key in sheet_map:
            df_p = raw_dfs[key].copy().astype(object)
            for j, subj in enumerate(subjects):
                if subj not in df_p.columns:
                    continue
                for i, roll in enumerate(rolls):
                    if na_masks[key][i, j]:
                        df_p.at[roll, subj] = 'NA'
                    elif ab_masks[key][i, j]:
                        df_p.at[roll, subj] = 'AB'
            raw_dfs[key] = df_p

        # -- HY_50 / Annual_50 DataFrames (with NA/AB patches) ----------------
        df_hy_50     = _to_df(hy_50,     na_masks['hy'],     ab_masks['hy'])
        df_annual_50 = _to_df(annual_50, na_masks['annual'], ab_masks['annual'])

        # -- Build result DataFrames -------------------------------------------
        df_pwt12_wt = _to_df(pwt12_wt, na_best12, ab_best12)
        df_pwt34_wt = _to_df(pwt34_wt, na_best34, ab_best34)
        df_t1_total = _to_df(t1_total,    na_t1_all)
        df_t2_total = _to_df(t2_total,    na_t2_all)
        df_40pct    = _to_df(term1_40,    na_t1_all)
        df_60pct    = _to_df(term2_60,    na_t2_all)
        df_overall  = _to_df(overall_raw, na_overall)

        df_grade = df_overall.copy()
        for col in subjects:
            df_grade[col] = df_overall[col].apply(calculate_grade)

        # -- Summary -----------------------------------------------------------
        print("Generating Summary...")
        summary = df_students.copy().set_index('Roll')

        total_marks_list      = []
        applicable_count_list = []

        _EXCLUDED_SUBJECTS = {
            'Art Education', 'Physical Education', 'Vocational Education'
        }

        for i, roll in enumerate(rolls):
            total = 0.0
            count = 0
            for j, subj in enumerate(subjects):
                if main_subjects_only and subj in _EXCLUDED_SUBJECTS:
                    continue
                v = df_overall.at[roll, subj] if roll in df_overall.index else None
                if v is None or (isinstance(v, float) and pd.isna(v)):
                    continue
                if is_na_mark(v):
                    # NA -> excluded from both numerator AND denominator
                    continue
                if is_ab_mark(v):
                    # AB -> 0 marks, subject IS counted in denominator
                    count += 1
                    continue
                try:
                    total += float(v)
                    count += 1
                except (ValueError, TypeError):
                    pass
            total_marks_list.append(round(total, 0))
            applicable_count_list.append(count)

        summary['TotalMarks'] = total_marks_list
        summary['MaxMarks'] = 600 if main_subjects_only else 900
        summary['Percentage'] = [
            round((tm / (cnt * 100)) * 100, 2) if cnt > 0 else 0.0
            for tm, cnt in zip(total_marks_list, applicable_count_list)
        ]
        summary['Grade']  = summary['Percentage'].apply(calculate_grade)
        summary['Rank']   = summary['Percentage'].rank(ascending=False, method='min').astype(int)
        summary['Result'] = [
            check_pass_fail(df_overall.loc[r] if r in df_overall.index else {}, subjects)
            for r in rolls
        ]
        print(f"   - Summary generated for {len(summary)} students")

        # -- NA / AB log -------------------------------------------------------
        print("=" * 60)
        if na_log or ab_log:
            print("SPECIAL MARKS ENTRIES FOUND:")
            if na_log:
                print(f"  NA (Not Applicable) -- {len(na_log)} cell(s):")
                print("  These subjects are excluded from total AND max-marks denominator.")
                for e in na_log:
                    print(e)
            if ab_log:
                print(f"  AB (Absent) -- {len(ab_log)} cell(s):")
                print("  These count as 0 marks; subject IS included in denominator.")
                for e in ab_log:
                    print(e)
        else:
            print("No NA / AB entries found -- all marks are numeric.")
        print("=" * 60)

        # -- Export ------------------------------------------------------------
        print(f"Saving to {output_file}...")

        def _prep(df):
            out = df.copy()
            if out.index.name == 'Roll':
                out.reset_index(inplace=True)
            elif 'Roll' not in out.columns:
                out.insert(0, 'Roll', rolls)
            if 'Name' not in out.columns:
                name_map = dict(zip(df_students['Roll'], df_students['Name']))
                out.insert(1, 'Name', out['Roll'].map(name_map))
            return out

        def _prep_raw(key):
            df = raw_dfs[key].copy()
            if df.index.name == 'Roll':
                df.reset_index(inplace=True)
            elif 'Roll' not in df.columns:
                df.insert(0, 'Roll', rolls)
            if 'Name' not in df.columns:
                name_map = dict(zip(df_students['Roll'], df_students['Name']))
                df.insert(1, 'Name', df['Roll'].map(name_map))
            return df

        def _prep_other(name):
            df = other_sheets.get(name, pd.DataFrame())
            if df.empty:
                return df
            out = df.copy()
            if out.index.name == 'Roll':
                out.reset_index(inplace=True)
            return out

        export_order = [
            ("SCHOOL INFO",             _prep_other('SCHOOL INFO')),
            ("STUDENT INFO",            df_students.reset_index(drop=True)),
            ("STUDENT SUMMARY",         _prep(summary.reset_index()
                                              if summary.index.name == 'Roll'
                                              else summary)),
            ("Marks in PWT-1",          _prep_raw('pwt1')),
            ("Marks in PWT-2",          _prep_raw('pwt2')),
            ("Best PWT12 Weightage",    _prep(df_pwt12_wt)),
            ("T1 Multiple Assessment",  _prep_raw('t1_ma')),
            ("T1 Portfolio Weightage",  _prep_raw('t1_port')),
            ("T1 Sub Enrichment",       _prep_raw('t1_se')),
            ("Half Yearly Exam",        _prep_raw('hy')),
            ("Half Yearly_50",          _prep(df_hy_50)),
            ("T1 Total Marks",          _prep(df_t1_total)),
            ("Marks in PWT-3",          _prep_raw('pwt3')),
            ("Marks in PWT-4",          _prep_raw('pwt4')),
            ("Best PWT34 Weightage",    _prep(df_pwt34_wt)),
            ("T2 Multiple Assessment",  _prep_raw('t2_ma')),
            ("T2 Portfolio Weightage",  _prep_raw('t2_port')),
            ("T2 Sub Enrichment",       _prep_raw('t2_se')),
            ("Annual Exam",             _prep_raw('annual')),
            ("Annual_50",               _prep(df_annual_50)),
            ("T2 Total Marks",          _prep(df_t2_total)),
            ("40% of Term 1",           _prep(df_40pct)),
            ("60% of Term 2",           _prep(df_60pct)),
            ("Overall Marks",           _prep(df_overall)),
            ("Overall Grade",           _prep(df_grade)),
            ("Co-Scholastic",           _prep_other('Co-Scholastic')),
            ("Discipline",              _prep_other('Discipline')),
            ("Skill Subject",           _prep_other('Skill Subject')),
            ("Bagless Days",            _prep_other('Bagless Days')),
            ("Attendance",              _prep_other('Attendance')),
            ("Achievements",            _prep_other('Achievements')),
        ]

        with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
            for sheet_name, df_out in export_order:
                try:
                    if df_out is not None and not df_out.empty:
                        df_out.to_excel(writer, sheet_name=sheet_name, index=False)
                        print(f"   - Exported: {sheet_name}")
                except Exception as e:
                    print(f"   - Warning: Could not export '{sheet_name}': {e}")

        print("SUCCESS: Complete Report Generated.")

    except Exception as e:
        print(f"ERROR in generate_complete_data: {e}")
        import traceback
        traceback.print_exc()
    finally:
        if xls:
            xls.close()


# -- Entry point ---------------------------------------------------------------

def main(base_dir=None, main_subjects_only=False):
    global BASE_DIR
    if base_dir:
        BASE_DIR = Path(base_dir)

    paths = _derive_paths(BASE_DIR)
    _ensure_appdata(paths["DATA_DIR"])

    subjects = load_subjects(paths["CONFIG_FILE"])
    print(f"Using subjects: {', '.join(subjects)}")
    print(f"Reading from: {paths['INPUT_FILE']}")

    if create_temp_clean_file(paths, subjects):
        generate_complete_data(paths, subjects, main_subjects_only=main_subjects_only)
        if paths["TEMP_FILE"].exists():
            try:
                os.remove(paths["TEMP_FILE"])
                print("Cleanup: Temp file removed.")
            except Exception as e:
                print(f"Note: Could not delete temp file: {e}")
    else:
        print("FAILED: Could not process data. Check errors above.")


if __name__ == "__main__":
    main()
