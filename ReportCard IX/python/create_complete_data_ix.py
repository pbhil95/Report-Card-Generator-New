import pandas as pd
import numpy as np
import os
from pathlib import Path
import sys
import os as _os
import ctypes  # For Windows hidden attribute

if getattr(sys, 'frozen', False):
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

# -- IX-specific config --------------------------------------------------------
from utils_ix import DEFAULT_SUBJECTS, load_subjects


def _derive_paths(base_dir: Path) -> dict:
    data_dir = base_dir / '_appdata'
    return {
        'DATA_DIR':    data_dir,
        'INPUT_FILE':  base_dir / 'primary_data_input.xlsx',
        'OUTPUT_FILE': data_dir / 'complete_school_data.xlsx',
        'TEMP_FILE':   data_dir / 'temp_primary_input.xlsx',
        'CONFIG_FILE': base_dir / 'subjects_config.json',
    }


def _ensure_appdata(data_dir: Path):
    """Create _appdata folder (hidden on Windows)."""
    data_dir.mkdir(exist_ok=True)
    if sys.platform == 'win32':
        try:
            ctypes.windll.kernel32.SetFileAttributesW(str(data_dir), 0x02)
        except Exception:
            pass


# -- Temp file creation --------------------------------------------------------

def create_temp_clean_file(paths: dict, subjects: list) -> bool:
    """
    Creates a standardised temp file where Roll numbers are guaranteed
    to be numeric and consistent across all sheets.
    This fixes the '0 rows' issue caused by formula/text mismatches.

    CRITICAL: uses keep_default_na=False on every sheet read so that the
    sentinel strings 'NA' and 'AB' are NOT silently converted to NaN.
    """
    print("Creating Temporary Clean File...")
    input_file = paths['INPUT_FILE']
    temp_file  = paths['TEMP_FILE']

    try:
        if not input_file.exists():
            print(f"ERROR: Input file not found: {input_file}")
            return False

        xls = pd.ExcelFile(input_file)

        # keep_default_na=False is critical here too -- STUDENT INFO may contain
        # names or notes that look like NA to pandas.
        std_info = pd.read_excel(xls, 'STUDENT INFO', keep_default_na=False)
        std_info.columns = std_info.columns.str.strip()

        # CRITICAL: Force Roll to numeric (handles text "1" or float 1.0)
        std_info['Roll'] = pd.to_numeric(std_info['Roll'], errors='coerce')
        std_info['Name'] = std_info['Name'].astype(str).str.strip()

        valid_students = std_info[
            (std_info['Roll'] > 0) &
            (std_info['Roll'].notna()) &
            (std_info['Name'] != '') &
            (std_info['Name'].str.lower() != 'nan')
        ].copy()

        if valid_students.empty:
            print("ERROR: No valid students found. Check Roll numbers and Names in STUDENT INFO.")
            return False

        print(f"   - Found {len(valid_students)} valid students.")

        with pd.ExcelWriter(temp_file, engine='openpyxl') as writer:
            valid_students.to_excel(writer, sheet_name='STUDENT INFO', index=False)

            for sheet_name in xls.sheet_names:
                if sheet_name == 'STUDENT INFO':
                    continue

                # CRITICAL: keep_default_na=False preserves 'NA' and 'AB' strings
                df = pd.read_excel(xls, sheet_name, keep_default_na=False)
                df.columns = df.columns.str.strip()

                if sheet_name == 'SCHOOL INFO':
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
                    continue

                # Replace formula-based Roll/Name with clean values
                n = len(valid_students)
                if len(df) >= n:
                    df_clean = df.iloc[:n].copy()
                else:
                    # Sheet has fewer rows than students (e.g. only dummy data was present)
                    # Pad with empty rows so every student gets a blank entry
                    padding = pd.DataFrame('', index=range(n - len(df)), columns=df.columns)
                    df_clean = pd.concat([df, padding], ignore_index=True)
                    print(f"   - WARNING: '{sheet_name}' had only {len(df)} rows for {n} students -- padded with blanks.")

                if 'Roll' in df_clean.columns:
                    df_clean.drop(columns=['Roll'], inplace=True)
                if 'Name' in df_clean.columns:
                    df_clean.drop(columns=['Name'], inplace=True)

                df_clean.insert(0, 'Name', valid_students['Name'].values)
                df_clean.insert(0, 'Roll', valid_students['Roll'].values)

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
      na_mask  - bool    True = cell is NA (subject not applicable)
      ab_mask  - bool    True = cell is AB (student was absent)

    blank_is_na=True  -> blank cells treated as NA (test not conducted).
                        Used for PWT sheets: a missing PWT score means the
                        test was not held for that subject.
    blank_is_na=False -> blank cells stay as 0.0 (data not entered yet).
                        Used for HY / Annual / MA / Portfolio / SEA sheets.
                        A separate blank_mask is returned to allow deferred
                        NA inference (e.g. blank HY when both UTs are also NA).
    """
    n_subj = len(subjects)
    numeric    = np.zeros((n_students, n_subj), dtype=float)
    na_mask    = np.zeros((n_students, n_subj), dtype=bool)
    ab_mask    = np.zeros((n_students, n_subj), dtype=bool)
    blank_mask = np.zeros((n_students, n_subj), dtype=bool)

    for j, subj in enumerate(subjects):
        if subj not in df.columns:
            # Column missing entirely -> treat every row as NA
            na_mask[:, j] = True
            print(f"      [{sheet_key}] Column '{subj}' missing -- treated as NA")
            continue

        col = df[subj]
        for i in range(n_students):
            v = col.iloc[i] if i < len(col) else None

            # Detect blank: None, float NaN, or empty string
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
                numeric[i, j] = 0.0   # AB = 0 marks in numerator
            else:
                try:
                    numeric[i, j] = float(v)
                except (ValueError, TypeError):
                    numeric[i, j] = 0.0

    return numeric, na_mask, ab_mask, blank_mask


# -- Main calculation ----------------------------------------------------------

def generate_complete_data(paths: dict, subjects: list, exclude_skill_subject: bool = False):
    """Generate calculated sheets from the clean temp file."""
    print("Generating Final Report...")
    temp_file   = paths['TEMP_FILE']
    output_file = paths['OUTPUT_FILE']

    xls = None
    try:
        if not temp_file.exists():
            print("ERROR: Temp file not found. Run create_temp_clean_file() first.")
            return

        xls = pd.ExcelFile(temp_file)

        # -- Load student list -------------------------------------------------
        df_students = pd.read_excel(xls, 'STUDENT INFO', keep_default_na=False)
        df_students.columns = df_students.columns.str.strip()
        df_students['Roll'] = pd.to_numeric(df_students['Roll'], errors='coerce').astype(int)
        n_students = len(df_students)
        rolls = df_students['Roll'].tolist()
        print(f"   Loaded STUDENT INFO: {n_students} students")

        # -- Helper: load a sheet Roll-indexed --------------------------------
        def _load_sheet(name):
            try:
                df = pd.read_excel(xls, name, keep_default_na=False)
                df.columns = df.columns.str.strip()
                if 'Roll' in df.columns:
                    df['Roll'] = pd.to_numeric(df['Roll'], errors='coerce').astype(int)
                    df.set_index('Roll', inplace=True)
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

        raw_dfs     = {}   # {key: Roll-indexed DataFrame -- with NA/AB patched back}
        numerics    = {}   # {key: float ndarray (n_students, n_subjects)}
        na_masks    = {}   # {key: bool  ndarray}
        ab_masks    = {}   # {key: bool  ndarray}
        blank_masks = {}   # {key: bool  ndarray} -- blank cells in non-PWT sheets

        na_log = []
        ab_log = []

        for key, sheet_name in sheet_map.items():
            df_raw = _load_sheet(sheet_name)

            if df_raw.empty:
                # Sheet missing -- mark everything NA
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

            # Align to student roll order
            df_aligned = df_raw.reindex(rolls)

            num, na_m, ab_m, blank_m = _extract_marks_with_masks(
                df_aligned, subjects, n_students, key,
                blank_is_na=(key in blank_is_na_sheets)
            )
            raw_dfs[key]    = df_aligned
            numerics[key]   = num
            na_masks[key]   = na_m
            ab_masks[key]   = ab_m
            blank_masks[key] = blank_m

            # Build human-readable log entries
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

        # -- PWT best-of-two (NA-aware) ----------------------------------------
        # Rules:
        #   both NA  -> result NA
        #   one NA   -> use the other
        #   neither  -> max of the two
        def _best_of_two(num_a, na_a, num_b, na_b):
            both_na   = na_a & na_b
            only_a_na = na_a & ~na_b
            only_b_na = na_b & ~na_a
            best = np.where(only_a_na, num_b,
                   np.where(only_b_na, num_a,
                   np.where(both_na,  0.0,
                   np.maximum(num_a, num_b))))
            return best, both_na

        best12, na_best12 = _best_of_two(
            numerics['pwt1'], na_masks['pwt1'],
            numerics['pwt2'], na_masks['pwt2'],
        )
        best34, na_best34 = _best_of_two(
            numerics['pwt3'], na_masks['pwt3'],
            numerics['pwt4'], na_masks['pwt4'],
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

        # PWT weightage: best / 8 -> converts 40-mark PWT to 5-mark weightage
        pwt12_wt = np.where(na_best12, 0.0, np.round(best12 / 8, 1))
        pwt34_wt = np.where(na_best34, 0.0, np.round(best34 / 8, 1))

        # -- Term totals (NA-aware, proportionally scaled to 100) -----------------
        # Each term has 5 components with these maximum marks:
        #   PWT weightage : 5    MA : 5    Portfolio : 5    SEA : 5    HY/Annual : 80
        #   Total max     : 100
        #
        # When one or more components are NA (not conducted / not applicable),
        # the student's raw sum must be scaled UP to 100 so the term total is
        # always expressed out of 100.
        #
        # Formula: scaled = round(raw_sum / actual_max * 100)
        #
        # Example (image):  PWT NA -> max = 95,  raw = 91
        #   scaled = round(91 / 95 * 100) = round(95.79) = 96  ✓
        #
        # The term total is marked NA only when ALL five components are NA.

        # Component max-marks (must sum to 100)
        _T1_MAX = {'pwt': 5, 'ma': 5, 'port': 5, 'se': 5, 'hy': 80}
        _T2_MAX = {'pwt': 5, 'ma': 5, 'port': 5, 'se': 5, 'ann': 80}
        _TERM_FULL_MAX = 100

        def _safe(key):
            """Return numeric array with NA/AB cells already zeroed."""
            return numerics[key].copy()

        def _all_na(*masks):
            result = masks[0].copy()
            for m in masks[1:]:
                result = result & m
            return result

        def _scale_to_100(raw_sum, na_masks_components, max_map):
            """
            Scale raw_sum to 100 by dividing by the actual achievable max
            (full max minus the max of each NA component).

            raw_sum            - float ndarray (n_students, n_subjects)
            na_masks_components- list of (na_mask, component_key) pairs
            max_map            - dict {component_key: max_marks}

            Returns a float ndarray scaled to 100, rounded to 1 dp.
            Returns 0.0 wherever actual_max == 0 (all components NA).
            """
            actual_max = np.full_like(raw_sum, float(_TERM_FULL_MAX))
            for na_m, key in na_masks_components:
                actual_max -= np.where(na_m, float(max_map[key]), 0.0)

            # Avoid division by zero (actual_max == 0 -> all NA -> handled outside)
            safe_max = np.where(actual_max > 0, actual_max, 1.0)
            scaled = np.round(raw_sum / safe_max * _TERM_FULL_MAX, 1)
            return scaled

        na_t1_all = _all_na(
            na_best12, na_masks['t1_ma'], na_masks['t1_port'],
            na_masks['t1_se'], na_masks['hy']
        )
        t1_raw = (
            pwt12_wt
            + np.where(na_masks['t1_ma'],   0.0, _safe('t1_ma'))
            + np.where(na_masks['t1_port'], 0.0, _safe('t1_port'))
            + np.where(na_masks['t1_se'],   0.0, _safe('t1_se'))
            + np.where(na_masks['hy'],      0.0, _safe('hy'))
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
            + np.where(na_masks['annual'],  0.0, _safe('annual'))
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

        # Overall is NA only when BOTH terms are entirely NA
        na_overall = na_t1_all & na_t2_all
        overall_raw = np.where(na_overall, 0.0, np.round(term1_40 + term2_60, 0))

        # -- Helper: ndarray -> DataFrame with NA/AB string patches -------------
        def _to_df(arr, na_mask_2d, ab_mask_2d=None):
            """
            Convert float ndarray to a Roll-indexed DataFrame.
            Positions in na_mask_2d -> 'NA'
            Positions in ab_mask_2d -> 'AB'  (if supplied)
            """
            out = pd.DataFrame(arr, index=rolls, columns=subjects).astype(object)
            for j, subj in enumerate(subjects):
                na_idx = np.where(na_mask_2d[:, j])[0]
                out.iloc[na_idx, out.columns.get_loc(subj)] = 'NA'
                if ab_mask_2d is not None:
                    ab_idx = np.where(ab_mask_2d[:, j])[0]
                    out.iloc[ab_idx, out.columns.get_loc(subj)] = 'AB'
            out.index.name = 'Roll'
            return out

        # -- Patch raw input sheets (restore NA/AB strings before export) -------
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

        # -- Build result DataFrames -------------------------------------------
        df_pwt12_wt = _to_df(pwt12_wt, na_best12)
        df_pwt34_wt = _to_df(pwt34_wt, na_best34)
        df_t1_total = _to_df(t1_total,  na_t1_all)
        df_t2_total = _to_df(t2_total,  na_t2_all)
        df_40pct    = _to_df(term1_40,  na_t1_all)
        df_60pct    = _to_df(term2_60,  na_t2_all)
        df_overall  = _to_df(overall_raw, na_overall)

        # Overall Grade -- NA-aware via updated calculate_grade()
        df_grade = df_overall.copy()
        for subj in subjects:
            df_grade[subj] = df_overall[subj].apply(calculate_grade)

        # -- Summary -----------------------------------------------------------
        print("Generating Summary...")
        summary = df_students.copy().set_index('Roll')

        total_marks_list     = []
        applicable_count_list = []

        for i, roll in enumerate(rolls):
            total = 0.0
            count = 0
            for j, subj in enumerate(subjects):
                if exclude_skill_subject and subj.strip().lower() == 'skill subject':
                    continue
                v = df_overall.at[roll, subj] if roll in df_overall.index else None
                if v is None or (isinstance(v, float) and pd.isna(v)):
                    continue
                if is_na_mark(v):
                    # NA -> excluded from BOTH numerator and denominator
                    continue
                if is_ab_mark(v):
                    # AB -> 0 marks, but subject IS counted in denominator
                    count += 1
                    continue
                try:
                    total += float(v)
                    count += 1
                except (ValueError, TypeError):
                    pass
            total_marks_list.append(round(total, 0))
            applicable_count_list.append(count)

        max_marks_per_subj = 100
        n_counted = len([s for s in subjects if not (exclude_skill_subject and s.strip().lower() == 'skill subject')])
        summary['TotalMarks'] = total_marks_list
        summary['MaxMarks'] = n_counted * max_marks_per_subj
        # Percentage denominator = only subjects that apply to this student
        summary['Percentage'] = [
            round((tm / (cnt * 100)) * 100, 2) if cnt > 0 else 0.0
            for tm, cnt in zip(total_marks_list, applicable_count_list)
        ]
        summary['Grade']  = summary['Percentage'].apply(calculate_grade)
        summary['Rank']   = summary['Percentage'].rank(ascending=False, method='min').astype(int)
        # Per-subject pass/fail -- NA-aware via updated check_pass_fail()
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
            """Reset Roll index and add Name column for export."""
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
            ('SCHOOL INFO',              _prep_other('SCHOOL INFO')),
            ('STUDENT INFO',             df_students.reset_index()),
            ('STUDENT SUMMARY',          _prep(summary.reset_index()
                                               if summary.index.name == 'Roll'
                                               else summary)),
            ('Marks in PWT-1',           _prep_raw('pwt1')),
            ('Marks in PWT-2',           _prep_raw('pwt2')),
            ('Best PWT12 Weightage',     _prep(df_pwt12_wt)),
            ('T1 Multiple Assessment',   _prep_raw('t1_ma')),
            ('T1 Portfolio Weightage',   _prep_raw('t1_port')),
            ('T1 Sub Enrichment',        _prep_raw('t1_se')),
            ('Half Yearly Exam',         _prep_raw('hy')),
            ('T1 Total Marks',           _prep(df_t1_total)),
            ('Marks in PWT-3',           _prep_raw('pwt3')),
            ('Marks in PWT-4',           _prep_raw('pwt4')),
            ('Best PWT34 Weightage',     _prep(df_pwt34_wt)),
            ('T2 Multiple Assessment',   _prep_raw('t2_ma')),
            ('T2 Portfolio Weightage',   _prep_raw('t2_port')),
            ('T2 Sub Enrichment',        _prep_raw('t2_se')),
            ('Annual Exam',              _prep_raw('annual')),
            ('T2 Total Marks',           _prep(df_t2_total)),
            ('40% of Term 1',            _prep(df_40pct)),
            ('60% of Term 2',            _prep(df_60pct)),
            ('Overall Marks',            _prep(df_overall)),
            ('Overall Grade',            _prep(df_grade)),
            ('Co-Scholastic',            _prep_other('Co-Scholastic')),
            ('Discipline',               _prep_other('Discipline')),
            ('Skill Subject',            _prep_other('Skill Subject')),
            ('Bagless Days',             _prep_other('Bagless Days')),
            ('Attendance',               _prep_other('Attendance')),
            ('Achievements',             _prep_other('Achievements')),
        ]

        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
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

def main(base_dir=None, exclude_skill_subject=False):
    """
    Accepts an optional base_dir so the GUI can pass its working directory
    without using the process-wide os.chdir().
    """
    global BASE_DIR
    if base_dir:
        BASE_DIR = Path(base_dir)

    paths = _derive_paths(BASE_DIR)
    _ensure_appdata(paths['DATA_DIR'])

    # Reload subjects fresh -- not frozen at import time
    subjects = load_subjects(paths['CONFIG_FILE'])
    print(f"Using subjects: {', '.join(subjects)}")
    print(f"Reading from: {paths['INPUT_FILE']}")

    if create_temp_clean_file(paths, subjects):
        generate_complete_data(paths, subjects, exclude_skill_subject=exclude_skill_subject)

        if paths['TEMP_FILE'].exists():
            try:
                os.remove(paths['TEMP_FILE'])
                print("Cleanup: Temp file removed.")
            except Exception as e:
                print(f"Note: Could not delete temp file (will be overwritten next run): {e}")
    else:
        print("FAILED: Could not process data. Check errors above.")


if __name__ == "__main__":
    main()
