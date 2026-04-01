# -*- coding: utf-8 -*-
"""
JNV Result Analysis GUI -- Class XI / XII
Combined Section A + Section B result report generator.

XI Formula per subject (Grand Total always out of 100):
  theory_max  = from Subject_Master  (e.g. 80)
  prac_max    = 100 - theory_max     (e.g. 20)

  THEORY TRACK
  ------------
  Best_UT12 = max(PWT-1, PWT-2)                    [max 40]
  Best_UT34 = max(PWT-3, PWT-4)                    [max 40]
  HY_Total  = Best_UT12 + HY_Exam                  [max 40 + theory_max]
  HY_Conv   = (HY_Total / HY_Max) * 100            [scaled to 100]
  Yr_Total  = Best_UT34 + Annual_Exam              [max 40 + theory_max]
  Yr_Conv   = (Yr_Total / Yr_Max) * 100            [scaled to 100]
  Term1_Wt  = round(HY_Conv  * 0.4)               [max 40]
  Term2_Wt  = round(Yr_Conv  * 0.6)               [max 60]
  Theory_100 = Term1_Wt + Term2_Wt                 [max 100]
  Theory_MM  = round(Theory_100 / 100 * theory_max)[max theory_max]

  PRACTICAL TRACK
  ---------------
  Prac_Avg  = round(avg of non-NA T1 & T2 practical)

  GRAND TOTAL (out of 100)
  ------------------------
  Grand_Total = Theory_MM + Prac_Avg
"""

import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import warnings
warnings.filterwarnings('ignore')

# ------------------------------------------------------------------
#  CONSTANTS
# ------------------------------------------------------------------
APP_TITLE  = "JNV Result Analysis Generator  --  Class XI / XII"
APP_VER    = "v1.0"
ACCENT     = "#4A235A"
ACCENT2    = "#7D3C98"
BTN_GREEN  = "#1E8449"
BTN_HOVER  = "#145A32"
BG         = "#F5EEF8"
WHITE      = "#FFFFFF"
FONT_MAIN  = ("Segoe UI", 10)
FONT_BOLD  = ("Segoe UI", 10, "bold")
FONT_SMALL = ("Segoe UI", 9)

RANGE_LABELS = ['Below 33%', '33-59%', '60-74%', '75-89%', '90-95%', '95% & Above']

REQUIRED_SHEETS = [
    'STUDENT INFO', 'Subject_Master',
    'Half Yearly Exam', 'Annual Exam',
    'T1 Practical-IA Marks',
]


# ------------------------------------------------------------------
#  HELPER FUNCTIONS
# ------------------------------------------------------------------

def to_num(val):
    """Returns (float_or_nan, is_na, is_ab)."""
    if pd.isna(val):
        return np.nan, True, False
    s = str(val).strip().upper()
    if s in {'NA', 'N/A', ''}:
        return np.nan, True, False
    if s in {'AB', 'ABSENT'}:
        return 0.0, False, True
    try:
        return float(val), False, False
    except Exception:
        return np.nan, True, False


def _nan(v):
    return isinstance(v, float) and np.isnan(v)


def best_of(a, b):
    """
    Best of two marks. Returns (value, is_na).
    Both NA -> (0, True); one NA -> use other; both present -> max.
    """
    va, na_a, _ = to_num(a)
    vb, na_b, _ = to_num(b)
    if na_a and na_b:
        return 0.0, True
    if na_a:
        return vb, False
    if na_b:
        return va, False
    return max(va, vb), False


# ------------------------------------------------------------------
#  SUBJECT MASTER LOADER
# ------------------------------------------------------------------

def load_subject_master(path):
    """
    Returns list of dicts: [{'name': str, 'theory_max': int, 'prac_max': int}, ...]
    """
    df = pd.read_excel(path, sheet_name='Subject_Master', header=None)
    df = df.astype(str)

    # Find the header row that contains 'Subject Name'
    hdr_row = None
    for i, row in df.iterrows():
        if any('Subject Name' in str(c) for c in row.values):
            hdr_row = i
            break

    if hdr_row is None:
        raise ValueError("Cannot find 'Subject Name' header in Subject_Master sheet.")

    df2 = pd.read_excel(path, sheet_name='Subject_Master', header=hdr_row)
    df2.columns = df2.columns.str.strip()
    df2 = df2.dropna(subset=['Subject Name'])
    df2 = df2[df2['Subject Name'].astype(str).str.strip() != 'nan']

    subjects = []
    for _, row in df2.iterrows():
        name = str(row['Subject Name']).strip()
        if not name or name.lower() == 'nan':
            continue
        name = name.title()
        try:
            theory_max = int(float(row['Theory Max Marks']))
        except Exception:
            theory_max = 80
        prac_max = 100 - theory_max
        subjects.append({'name': name, 'theory_max': theory_max, 'prac_max': prac_max})
    return subjects


# ------------------------------------------------------------------
#  MARKS SHEET LOADER  (positional -- works for both named/unnamed cols)
# ------------------------------------------------------------------

def load_marks_sheet(path, sheet_name, n_subjects):
    """
    Returns a 2-D list: rows[student_pos][subject_pos] = raw_value.
    Ignores Roll / Name columns. Uses positional mapping to subjects.
    Returns None if sheet doesn't exist or has no data.
    """
    try:
        df = pd.read_excel(path, sheet_name=sheet_name)
        # Drop Roll / Name (first two columns if they exist as identifiers)
        # Keep only numeric/data columns
        cols_to_drop = []
        for col in df.columns[:2]:
            if str(col).lower() in ('roll', 'name') or 'unnamed' not in str(col).lower():
                cols_to_drop.append(col)
        df = df.drop(columns=cols_to_drop, errors='ignore')
        df = df.reset_index(drop=True)

        if df.empty or df.shape[1] == 0:
            return None

        # Pad or trim to n_subjects columns
        data = []
        for i in range(len(df)):
            row_vals = []
            for j in range(n_subjects):
                if j < df.shape[1]:
                    row_vals.append(df.iloc[i, j])
                else:
                    row_vals.append(np.nan)
            data.append(row_vals)
        return data if any(not pd.isna(v) for row in data for v in row) else None
    except Exception:
        return None


def get_cell(data, pos, subj_idx):
    """Safe getter from load_marks_sheet output."""
    if data is None or pos >= len(data) or subj_idx >= len(data[pos]):
        return np.nan
    return data[pos][subj_idx]


# ------------------------------------------------------------------
#  SECTION LOADER  (Class XI formula)
# ------------------------------------------------------------------

def load_section_xi(label, path, exclude_skills=True, log_fn=None):
    """
    Returns (rows, subjects) where:
      rows    = list of dicts per student
      subjects = list of {'name', 'theory_max', 'prac_max'}
    """
    def log(msg):
        if log_fn:
            log_fn(msg)

    log("  Reading Subject_Master ...")
    subjects = load_subject_master(path)
    n_subj   = len(subjects)
    log(f"  Subjects ({n_subj}): {', '.join(s['name'] for s in subjects)}")

    log("  Reading STUDENT INFO ...")
    si = pd.read_excel(path, sheet_name='STUDENT INFO')
    si = si[si['Name'].notna()].reset_index(drop=True)
    n  = len(si)
    log(f"  Found {n} students in {label}")

    log("  Loading marks sheets ...")
    sh = {
        'pwt1':   load_marks_sheet(path, 'Marks in PWT-1',          n_subj),
        'pwt2':   load_marks_sheet(path, 'Marks in PWT-2',          n_subj),
        'pwt3':   load_marks_sheet(path, 'Marks in PWT-3',          n_subj),
        'pwt4':   load_marks_sheet(path, 'Marks in PWT-4',          n_subj),
        'hy':     load_marks_sheet(path, 'Half Yearly Exam',        n_subj),
        'annual': load_marks_sheet(path, 'Annual Exam',             n_subj),
        't1p':    load_marks_sheet(path, 'T1 Practical-IA Marks',  n_subj),
        't2p':    load_marks_sheet(path, 'T2 Practical-IA Marks',  n_subj),
    }

    rows = []
    for pos, stu_row in si.iterrows():
        roll = int(stu_row['Roll'])
        row  = {
            'Roll':    roll,
            'Name':    str(stu_row['Name']).strip().title(),
            'Section': label,
        }
        total = 0.0
        count = 0

        for si2, subj in enumerate(subjects):
            theory_max = subj['theory_max']
            sname      = subj['name']

            # ---- Term 1 theory ----
            raw_p1 = get_cell(sh['pwt1'],   pos, si2)
            raw_p2 = get_cell(sh['pwt2'],   pos, si2)
            raw_hy = get_cell(sh['hy'],     pos, si2)

            best12, na12 = best_of(raw_p1, raw_p2)
            hy_v,   na_hy, _ = to_num(raw_hy)

            hy_num = (0.0 if na12 else best12) + (0.0 if na_hy else hy_v)
            hy_den = (0.0 if na12 else 40.0) + (0.0 if na_hy else float(theory_max))
            hy_conv = round(hy_num / hy_den * 100) if hy_den > 0 else np.nan
            na_t1   = _nan(hy_conv)

            # ---- Term 2 theory ----
            raw_p3  = get_cell(sh['pwt3'],   pos, si2)
            raw_p4  = get_cell(sh['pwt4'],   pos, si2)
            raw_ann = get_cell(sh['annual'], pos, si2)

            best34, na34 = best_of(raw_p3, raw_p4)
            ann_v,  na_ann, _ = to_num(raw_ann)

            yr_num  = (0.0 if na34 else best34) + (0.0 if na_ann else ann_v)
            yr_den  = (0.0 if na34 else 40.0) + (0.0 if na_ann else float(theory_max))
            yr_conv = round(yr_num / yr_den * 100) if yr_den > 0 else np.nan
            na_t2   = _nan(yr_conv)

            # ---- Term weighting ----
            if na_t1 and na_t2:
                theory_100 = np.nan
            elif na_t1:
                theory_100 = yr_conv
            elif na_t2:
                theory_100 = hy_conv
            else:
                theory_100 = round(hy_conv * 0.4) + round(yr_conv * 0.6)

            if not _nan(theory_100):
                theory_mm = round(theory_100 / 100.0 * theory_max)
            else:
                theory_mm = np.nan

            # ---- Practical ----
            raw_t1p = get_cell(sh['t1p'], pos, si2)
            raw_t2p = get_cell(sh['t2p'], pos, si2)
            vp1, na_p1, _ = to_num(raw_t1p)
            vp2, na_p2, _ = to_num(raw_t2p)

            if na_p1 and na_p2:
                prac_avg = np.nan
            elif na_p1:
                prac_avg = round(vp2)
            elif na_p2:
                prac_avg = round(vp1)
            else:
                prac_avg = round((vp1 + vp2) / 2.0)

            # ---- Grand Total ----
            if _nan(theory_mm) and _nan(prac_avg):
                grand = np.nan   # subject not applicable
            else:
                grand = (0.0 if _nan(theory_mm) else theory_mm) + \
                        (0.0 if _nan(prac_avg)  else prac_avg)
                grand = round(grand)

            if not _nan(grand):
                row[sname] = int(grand)
                if not (exclude_skills and sname.lower() == 'automotive'):
                    total      += grand
                    count      += 1
            else:
                row[sname] = '-'

        row['Total']      = int(round(total)) if count > 0 else 0
        row['Percentage'] = round((total / (count * 100)) * 100, 2) if count > 0 else 0.0
        rows.append(row)

    return rows, subjects


# ------------------------------------------------------------------
#  GRADE / CLASSIFY
# ------------------------------------------------------------------

def get_grade(pct):
    if pct >= 91: return 'A1'
    if pct >= 81: return 'A2'
    if pct >= 71: return 'B1'
    if pct >= 61: return 'B2'
    if pct >= 51: return 'C1'
    if pct >= 41: return 'C2'
    if pct >= 33: return 'D'
    return 'E'


def classify_pct(pct):
    if pct < 33:  return 'Below 33%'
    if pct < 60:  return '33-59%'
    if pct < 75:  return '60-74%'
    if pct < 90:  return '75-89%'
    if pct <= 95: return '90-95%'
    return '95% & Above'


def get_result(row, subj_names):
    for s in subj_names:
        v = row.get(s, '-')
        if pd.isna(v) or str(v).strip() == '-':
            continue
        try:
            if int(float(v)) < 33:
                return 'FAIL'
        except (ValueError, TypeError):
            continue
    return 'PASS'


# ------------------------------------------------------------------
#  EXCEL WRITER
# ------------------------------------------------------------------

def hf(hex_color):
    return PatternFill('solid', fgColor=hex_color)


FILLS = {
    'title':     hf('4A235A'),
    'sec_hdr':   hf('7D3C98'),
    'col_hdr':   hf('D2B4DE'),
    'sec_a':     hf('EBD5F5'),
    'sec_b':     hf('D5EEF5'),
    'total_row': hf('D5F5E3'),
    'ana_hdr':   hf('1D6A39'),
    'ana_sub':   hf('E9F7EF'),
    'rng_hdr':   hf('784212'),
    'rng_row':   hf('FDEBD0'),
    'top3':      hf('A9DFBF'),
    'pass_f':    hf('D5F5E3'),
    'fail_f':    hf('FADBD8'),
}
GRADE_CLR = {
    'A1': 'A9DFBF', 'A2': 'A9DFBF',
    'B1': 'FAD7A0', 'B2': 'FAD7A0',
    'C1': 'F9E79F', 'C2': 'F9E79F',
    'D':  'F5CBA7', 'E':  'F1948A',
}

_thin   = Side(style='thin')
_BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)


def cs(ws, row, col, value, bold=False, fill=None, align='center',
       sz=9, color='000000', wrap=False, nfmt=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(name='Arial', bold=bold, size=sz, color=color)
    c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=wrap)
    c.border    = _BORDER
    if fill:  c.fill          = fill
    if nfmt:  c.number_format = nfmt
    return c


def write_excel_xi(df, subjs_a, subjs_b, la, lb, out_path, school, exclude_skills=True, log_fn=None):
    def log(msg):
        if log_fn:
            log_fn(msg)

    log("Building Excel workbook ...")
    wb = openpyxl.Workbook()

    # Build combined ordered subject list (A subjects first, then B-only).
    # Case-insensitive dedup: if B has 'ENGLISH' and A has 'English', treat as one column.
    names_a       = [s['name'] for s in subjs_a]
    names_b       = [s['name'] for s in subjs_b]
    names_a_lower = {n.lower(): n for n in names_a}
    all_subjs     = list(names_a)
    for s in subjs_b:
        canonical = names_a_lower.get(s['name'].lower())
        if canonical is None:                   # truly new subject
            all_subjs.append(s['name'])

    sec_fills = {la: FILLS['sec_a'], lb: FILLS['sec_b']}

    def subj_hdr(s):
        words = s.split()
        if len(words) > 1:
            return '\n'.join(words)
        return s

    # ================================================================
    # SHEET 1: Combined Result Sheet
    # ================================================================
    ws = wb.active
    ws.title = 'Result Sheet'
    ws.sheet_view.showGridLines = False

    n_data_cols = 3 + len(all_subjs) + 5   # Roll Name Sec [subjs] Total Max % Rank Grade Result
    last_col = get_column_letter(n_data_cols)

    title_val = (f"{school + ' -- ' if school else ''}Class XI  |  "
                 f"{la} & {lb}  --  COMBINED RESULT ANALYSIS")
    ws.merge_cells(f'A1:{last_col}1')
    c = ws.cell(row=1, column=1, value=title_val)
    c.font      = Font(name='Arial', bold=True, size=13, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['title']
    ws.row_dimensions[1].height = 26

    ws.merge_cells(f'A2:{last_col}2')
    sub_text = 'XI Formula: (Best_UT+HY+Annual)/Max*100 -> T1x40%+T2x60% -> Theory_MM + Practical_Avg = Grand Total (out of 100)'
    if exclude_skills:
        sub_text += '  |  Total, %, Rank based on Main Subjects (Automotive excluded)'
    else:
        sub_text += '  |  Total, %, Rank based on All Subjects'
    c = ws.cell(row=2, column=1,
                value=f'Jawahar Navodaya Vidyalaya  |  {sub_text}')
    c.font      = Font(name='Arial', size=8, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['sec_hdr']
    ws.row_dimensions[2].height = 14

    # Headers row 3
    HDR = ['Roll', 'Name', 'Sec'] + [subj_hdr(s) for s in all_subjs] + \
          ['Total', 'Max', '%', 'Rank', 'Grade', 'Result']
    WIDTHS = [6, 26, 7] + [9] * len(all_subjs) + [8, 6, 7, 6, 7, 8]

    for ci, (h, w) in enumerate(zip(HDR, WIDTHS), 1):
        cs(ws, 3, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[3].height = 36

    # Note row (which section uses which subjects)
    ws.merge_cells(f'A4:{last_col}4')
    note_a = ', '.join(names_a)
    note_b = ', '.join(names_b)
    c = ws.cell(row=4, column=1,
                value=f'{la} subjects: {note_a}     |     {lb} subjects: {note_b}')
    c.font      = Font(name='Arial', italic=True, size=8, color='444444')
    c.alignment = Alignment(horizontal='left', vertical='center')
    c.fill      = hf('F5EEF8')
    ws.row_dimensions[4].height = 14

    data_start = 5
    for ri, row in df.iterrows():
        er    = data_start + ri
        sec   = row['Section']
        fill  = sec_fills.get(sec, FILLS['sec_a'])
        grade = row['Grade']
        res   = row.get('Result', 'PASS')
        pct   = row['Percentage']
        if exclude_skills:
            inc_subjs = [s for s in all_subjs if s.lower() != 'automotive']
            max_m = sum(1 for s in inc_subjs if pd.notna(row.get(s)) and str(row.get(s)).strip() != '-') * 100
        else:
            max_m = sum(1 for s in all_subjs if pd.notna(row.get(s)) and str(row.get(s)).strip() != '-') * 100

        vals = [row['Roll'], row['Name'], sec]
        for s in all_subjs:
            val = row.get(s)
            vals.append(val if pd.notna(val) else '-')
        vals += [row['Total'], max_m, pct, row['Rank'], grade, res]

        pct_col    = 3 + len(all_subjs) + 3
        grade_col  = 3 + len(all_subjs) + 4
        result_col = 3 + len(all_subjs) + 5

        for ci, v in enumerate(vals, 1):
            al = 'left' if ci == 2 else 'center'
            f  = fill
            if ci == grade_col:
                f = hf(GRADE_CLR.get(grade, 'FFFFFF'))
            elif ci == result_col:
                f = FILLS['pass_f'] if res == 'PASS' else FILLS['fail_f']
            c2 = cs(ws, er, ci, v, align=al, fill=f)
            if ci == pct_col:
                c2.number_format = '0.00'

    ws.freeze_panes = 'D5'

    # ================================================================
    # SHEET 2: Subject Analysis (per section)
    # ================================================================
    log("  Writing Subject Analysis sheet ...")
    ws2 = wb.create_sheet('Subject Analysis')
    ws2.sheet_view.showGridLines = False

    ws2.merge_cells('A1:L1')
    c = ws2.cell(row=1, column=1,
                 value=f'SUBJECT-WISE ANALYSIS  --  Class XI  |  {la} & {lb} COMBINED')
    c.font      = Font(name='Arial', bold=True, size=12, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['title']
    ws2.row_dimensions[1].height = 24

    rng_hdr = ['Subject', 'Sec', 'Students', 'Below 33%', '33-59%', '60-74%',
               '75-89%', '90-95%', '95% & Above', 'Avg Marks', '% Fail', '% Pass']
    rng_w   = [22, 8, 10, 11, 9, 9, 9, 9, 12, 11, 9, 9]

    cur_row = 3
    ws2.merge_cells(f'A{cur_row}:L{cur_row}')
    c = ws2.cell(row=cur_row, column=1,
                 value=f'MARKS RANGE -- {la} & {lb} COMBINED  ({len(df)} students)  |  '
                       f'Subjects: {", ".join(all_subjs)}')
    c.font      = Font(name='Arial', bold=True, size=10, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['ana_hdr']
    ws2.row_dimensions[cur_row].height = 20
    cur_row += 1

    for ci, (h, w) in enumerate(zip(rng_hdr, rng_w), 1):
        cs(ws2, cur_row, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)
        ws2.column_dimensions[get_column_letter(ci)].width = w
    ws2.row_dimensions[cur_row].height = 28
    cur_row += 1

    names_a_set = {s['name'] for s in subjs_a}
    names_b_set = {s['name'] for s in subjs_b}

    for sname in all_subjs:
        marks = []
        for _, r in df.iterrows():
            val = r.get(sname)
            if pd.notna(val) and str(val).strip() != '-':
                marks.append(float(val))
        n_app = len(marks)
        cnts  = {lb2: 0 for lb2 in RANGE_LABELS}
        for m in marks:
            lb2 = classify_pct(m)
            if lb2:
                cnts[lb2] += 1
        avg      = round(sum(marks) / n_app, 1) if marks else 0.0
        pct_fail = round(cnts['Below 33%'] / n_app * 100, 1) if n_app else 0.0
        pct_pass = round(100 - pct_fail, 1)

        in_a = sname in names_a_set
        in_b = sname in names_b_set
        if in_a and in_b:
            sec_label = 'Both'
        elif in_a:
            sec_label = la
        else:
            sec_label = lb

        vals = [sname, sec_label, n_app] + [cnts[lb2] for lb2 in RANGE_LABELS] + \
               [avg, pct_fail, pct_pass]
        for ci, v in enumerate(vals, 1):
            f = FILLS['ana_sub']
            if ci == 4 and cnts['Below 33%'] > 0:
                f = hf('FADBD8')
            cs(ws2, cur_row, ci, v, fill=f, align='left' if ci <= 2 else 'center')
        cur_row += 1

    cur_row += 1   # spacer

    # Overall pct range (combined)
    ws2.merge_cells(f'A{cur_row}:L{cur_row}')
    c = ws2.cell(row=cur_row, column=1,
                 value=f'OVERALL PERCENTAGE RANGE  ({la} & {lb} Combined  |  {len(df)} students)')
    c.font      = Font(name='Arial', bold=True, size=10, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['rng_hdr']
    ws2.row_dimensions[cur_row].height = 20
    cur_row += 1

    for ci, h in enumerate(['Range', 'Students', '% of Total', 'Cumulative %'], 1):
        cs(ws2, cur_row, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)
    cur_row += 1

    total_s = len(df); cum = 0.0
    for lb2 in RANGE_LABELS:
        cnt  = sum(1 for _, r in df.iterrows() if classify_pct(r['Percentage']) == lb2)
        po   = round(cnt / total_s * 100, 1) if total_s else 0
        cum += po
        f    = FILLS['rng_row']
        if lb2 == 'Below 33%' and cnt > 0:
            f = hf('FADBD8')
        for ci, v in enumerate([lb2, cnt, f'{po}%', f'{round(cum, 1)}%'], 1):
            cs(ws2, cur_row, ci, v, fill=f, align='left' if ci == 1 else 'center')
        cur_row += 1

    for ci, v in enumerate(['TOTAL', total_s, '100%', ''], 1):
        cs(ws2, cur_row, ci, v, bold=True, fill=FILLS['total_row'])
    cur_row += 2

    # Section-wise summary
    ws2.merge_cells(f'A{cur_row}:L{cur_row}')
    c = ws2.cell(row=cur_row, column=1, value='SECTION-WISE SUMMARY')
    c.font      = Font(name='Arial', bold=True, size=10, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['sec_hdr']
    ws2.row_dimensions[cur_row].height = 20
    cur_row += 1

    for ci, h in enumerate(['Section', 'Students', 'Pass', 'Pass %',
                             'Fail', 'Fail %', 'Highest %', 'Lowest %', 'Average %'], 1):
        cs(ws2, cur_row, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)
    cur_row += 1

    for sec_lbl in [la, lb, 'Both']:
        sdf  = df if sec_lbl == 'Both' else df[df['Section'] == sec_lbl]
        ns   = len(sdf)
        pn   = int((sdf.get('Result', pd.Series(['PASS'] * ns)) == 'PASS').sum())
        fn   = ns - pn
        hi   = round(sdf['Percentage'].max(), 2) if ns else 0
        lo   = round(sdf['Percentage'].min(), 2) if ns else 0
        av   = round(sdf['Percentage'].mean(), 2) if ns else 0
        f    = (FILLS['sec_a'] if sec_lbl == la else
                FILLS['sec_b'] if sec_lbl == lb else FILLS['total_row'])
        vals = [sec_lbl, ns, pn, f'{round(pn/ns*100,1) if ns else 0}%',
                fn, f'{round(fn/ns*100,1) if ns else 0}%', hi, lo, av]
        for ci, v in enumerate(vals, 1):
            cs(ws2, cur_row, ci, v, bold=(sec_lbl == 'Both'), fill=f,
               align='left' if ci == 1 else 'center')
        cur_row += 1

    # ================================================================
    # SHEET 3: Rank List
    # ================================================================
    log("  Writing Rank List sheet ...")
    ws3 = wb.create_sheet('Rank List')
    ws3.sheet_view.showGridLines = False

    ws3.merge_cells('A1:H1')
    c = ws3.cell(row=1, column=1,
                 value=f'MERIT / RANK LIST  --  Class XI  |  {la} & {lb} COMBINED')
    c.font      = Font(name='Arial', bold=True, size=12, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['title']
    ws3.row_dimensions[1].height = 24

    for ci, (h, w) in enumerate(
            zip(['Rank', 'Roll', 'Name', 'Section', 'Total', '%', 'Grade', 'Result'],
                [7, 7, 28, 10, 9, 10, 8, 8]), 1):
        cs(ws3, 2, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)
        ws3.column_dimensions[get_column_letter(ci)].width = w

    df_r = df.sort_values('Rank').reset_index(drop=True)
    for ri, row in df_r.iterrows():
        rr    = 3 + ri
        grade = row['Grade']
        res   = row.get('Result', 'PASS')
        sf    = sec_fills.get(row['Section'], FILLS['sec_a'])
        f     = FILLS['top3'] if ri < 3 else sf
        for ci, v in enumerate([row['Rank'], row['Roll'], row['Name'], row['Section'],
                                 row['Total'], row['Percentage'], grade, res], 1):
            gf = (hf(GRADE_CLR.get(grade, 'FFFFFF')) if ci == 7 else
                  (FILLS['pass_f'] if res == 'PASS' else FILLS['fail_f']) if ci == 8 else f)
            c2 = cs(ws3, rr, ci, v, fill=gf, align='left' if ci == 3 else 'center',
                    bold=(ri < 3))
            if ci == 6:
                c2.number_format = '0.00'

    note_r = 3 + len(df_r) + 1
    ws3.merge_cells(f'A{note_r}:H{note_r}')
    c = ws3.cell(row=note_r, column=1,
                 value='* Green = Top 3  |  PASS = all opted subjects >= 33')
    c.font      = Font(name='Arial', italic=True, size=9)
    c.alignment = Alignment(horizontal='left')

    log(f"Saving to: {out_path}")
    wb.save(out_path)
    log("Done!")


# ------------------------------------------------------------------
#  GUI APPLICATION
# ------------------------------------------------------------------

class ResultAnalysisAppXI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.resizable(False, False)
        self.configure(bg=BG)
        self._center(880, 660)
        self._build_ui()

    def _center(self, w, h):
        self.update_idletasks()
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    # ---- UI --------------------------------------------------------

    def _build_ui(self):
        self._build_header()
        body = tk.Frame(self, bg=BG, padx=20, pady=10)
        body.pack(fill='both', expand=True)
        self._build_school_row(body)
        self._build_file_card(body, 'A')
        self._build_file_card(body, 'B')
        self._build_output_row(body)
        self._build_generate_btn(body)
        self._build_log(body)
        self._build_footer()

    def _build_header(self):
        hdr = tk.Frame(self, bg=ACCENT, height=72)
        hdr.pack(fill='x')
        hdr.pack_propagate(False)
        tk.Label(hdr, text="JNV Result Analysis  --  Class XI / XII",
                 font=("Segoe UI", 15, "bold"), bg=ACCENT, fg=WHITE).pack(side='left', padx=20)
        tk.Label(hdr, text="Combined Section A + B  |  Subjects auto-detected",
                 font=("Segoe UI", 10), bg=ACCENT, fg='#D2B4DE').pack(side='left', padx=6)
        tk.Label(hdr, text=APP_VER,
                 font=("Segoe UI", 9), bg=ACCENT, fg='#AF7AC5').pack(side='right', padx=16)

    def _build_school_row(self, parent):
        fr = tk.LabelFrame(parent, text=" School / Report Settings ",
                           font=FONT_BOLD, bg=BG, fg=ACCENT, bd=1, relief='groove')
        fr.pack(fill='x', pady=(8, 4))
        tk.Label(fr, text="School Name (optional):", font=FONT_MAIN, bg=BG).grid(
            row=0, column=0, padx=10, pady=6, sticky='w')
        self.school_var = tk.StringVar(value="Jawahar Navodaya Vidyalaya")
        tk.Entry(fr, textvariable=self.school_var, width=52, font=FONT_MAIN).grid(
            row=0, column=1, padx=6, pady=6, sticky='w')

        self.exclude_skills_var = tk.BooleanVar(value=True)
        exc_cb = tk.Checkbutton(fr, text="Calculate Total, % & Rank on Main Subjects Only (Exclude Automotive)",
                                variable=self.exclude_skills_var, font=FONT_MAIN, bg=BG)
        exc_cb.grid(row=1, column=0, columnspan=2, padx=10, pady=(0, 6), sticky='w')

    def _build_file_card(self, parent, which):
        color   = '#EBD5F5' if which == 'A' else '#D5EEF5'
        bdr_clr = '#7D3C98' if which == 'A' else '#1A5276'

        fr = tk.LabelFrame(parent,
                           text=f"  Section {which}  --  Input File  "
                                f"(subjects auto-read from Subject_Master sheet)",
                           font=FONT_BOLD, bg=color, fg=bdr_clr, bd=2, relief='groove')
        fr.pack(fill='x', pady=4)

        tk.Label(fr, text="Section label:", font=FONT_MAIN, bg=color).grid(
            row=0, column=0, padx=10, pady=6, sticky='w')
        lbl_var = tk.StringVar(value=f"XI-{which}")
        tk.Entry(fr, textvariable=lbl_var, width=14, font=FONT_MAIN).grid(
            row=0, column=1, padx=4, pady=6, sticky='w')

        tk.Label(fr, text="Excel file:", font=FONT_MAIN, bg=color).grid(
            row=0, column=2, padx=(14, 4), pady=6, sticky='w')
        path_var = tk.StringVar()
        tk.Entry(fr, textvariable=path_var, width=46,
                 font=FONT_SMALL, state='readonly',
                 readonlybackground=WHITE).grid(row=0, column=3, padx=4, pady=6)

        tk.Button(fr, text="Browse...",
                  font=FONT_MAIN, bg=bdr_clr, fg=WHITE,
                  activebackground=ACCENT, activeforeground=WHITE,
                  relief='flat', padx=10, cursor='hand2',
                  command=lambda pv=path_var: self._browse(pv)).grid(
            row=0, column=4, padx=10, pady=6)

        status = tk.Label(fr, text="o No file selected", font=FONT_SMALL, bg=color, fg='#888888')
        status.grid(row=1, column=0, columnspan=5, padx=10, pady=(0, 4), sticky='w')

        path_var.trace_add('write',
            lambda *a, pv=path_var, sl=status, c=color: self._on_file_set(pv, sl, c))

        if which == 'A':
            self.sec_a_label = lbl_var
            self.sec_a_path  = path_var
        else:
            self.sec_b_label = lbl_var
            self.sec_b_path  = path_var

    def _build_output_row(self, parent):
        fr = tk.LabelFrame(parent, text=" Output File ",
                           font=FONT_BOLD, bg=BG, fg=ACCENT, bd=1, relief='groove')
        fr.pack(fill='x', pady=4)
        tk.Label(fr, text="Save report as:", font=FONT_MAIN, bg=BG).grid(
            row=0, column=0, padx=10, pady=6, sticky='w')
        self.out_path = tk.StringVar()
        tk.Entry(fr, textvariable=self.out_path, width=60,
                 font=FONT_SMALL, state='readonly',
                 readonlybackground=WHITE).grid(row=0, column=1, padx=4, pady=6)
        tk.Button(fr, text="Browse...",
                  font=FONT_MAIN, bg=ACCENT2, fg=WHITE,
                  activebackground=ACCENT, activeforeground=WHITE,
                  relief='flat', padx=10, cursor='hand2',
                  command=self._browse_out).grid(row=0, column=2, padx=10, pady=6)

    def _build_generate_btn(self, parent):
        fr = tk.Frame(parent, bg=BG)
        fr.pack(fill='x', pady=(6, 2))

        self.gen_btn = tk.Button(
            fr, text="Generate Combined Report",
            font=("Segoe UI", 12, "bold"),
            bg=BTN_GREEN, fg=WHITE,
            activebackground=BTN_HOVER, activeforeground=WHITE,
            relief='flat', padx=22, pady=8, cursor='hand2',
            command=self._on_generate)
        self.gen_btn.pack(side='left')

        self.open_btn = tk.Button(
            fr, text="Open Report",
            font=FONT_MAIN, bg='#5D6D7E', fg=WHITE,
            activebackground='#333', activeforeground=WHITE,
            relief='flat', padx=12, pady=8, cursor='hand2',
            state='disabled', command=self._open_output)
        self.open_btn.pack(side='left', padx=12)

        self.progress = ttk.Progressbar(fr, mode='indeterminate', length=200)
        self.progress.pack(side='right', padx=10)

    def _build_log(self, parent):
        fr = tk.LabelFrame(parent, text=" Log ",
                           font=FONT_BOLD, bg=BG, fg=ACCENT, bd=1, relief='groove')
        fr.pack(fill='both', expand=True, pady=(4, 0))

        self.log_text = tk.Text(
            fr, height=9, font=("Consolas", 9),
            bg='#0D1117', fg='#C9D1D9',
            insertbackground=WHITE, relief='flat',
            state='disabled', wrap='word')
        self.log_text.pack(fill='both', expand=True, padx=4, pady=4)

        sb = ttk.Scrollbar(self.log_text, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')

        self.log_text.tag_configure('ok',    foreground='#3FB950')
        self.log_text.tag_configure('error', foreground='#F85149')
        self.log_text.tag_configure('info',  foreground='#58A6FF')
        self.log_text.tag_configure('dim',   foreground='#8B949E')

    def _build_footer(self):
        ft = tk.Frame(self, bg='#D7BDE2', height=24)
        ft.pack(fill='x', side='bottom')
        ft.pack_propagate(False)
        tk.Label(ft,
                 text="XI Formula: (Best_UT+HY)/Max*100 -> T1x40%+T2x60% -> Theory_MM + Practical_Avg = Grand Total (out of 100)  |  "
                      "Subjects auto-read from Subject_Master sheet in each file",
                 font=("Segoe UI", 8), bg='#D7BDE2', fg='#4A235A').pack(side='left', padx=10)

    # ---- HELPERS ---------------------------------------------------

    def _browse(self, path_var):
        f = filedialog.askopenfilename(
            title="Select Class XI Primary Data Input Excel",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")])
        if f:
            path_var.set(f)

    def _browse_out(self):
        f = filedialog.asksaveasfilename(
            title="Save Report As",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile="XI_Combined_Result_Analysis.xlsx")
        if f:
            self.out_path.set(f)

    def _on_file_set(self, path_var, status_lbl, bg_color):
        p = path_var.get()
        if not p:
            status_lbl.config(text="o No file selected", fg='#888888')
            return
        if not os.path.isfile(p):
            status_lbl.config(text="x File not found", fg='#922B21')
            return
        # Quick preview of subjects
        try:
            subjs = load_subject_master(p)
            names = ', '.join(s['name'] for s in subjs)
            status_lbl.config(text=f"ok  {os.path.basename(p)}   |   "
                                   f"Subjects ({len(subjs)}): {names}", fg='#1E8449')
        except Exception:
            status_lbl.config(text=f"ok  {os.path.basename(p)}", fg='#1E8449')

    def _log(self, msg, tag='info'):
        self.log_text.configure(state='normal')
        self.log_text.insert('end', msg + '\n', tag)
        self.log_text.see('end')
        self.log_text.configure(state='disabled')
        self.update_idletasks()

    def _open_output(self):
        p = self.out_path.get()
        if p and os.path.isfile(p):
            os.startfile(p)

    # ---- VALIDATION ------------------------------------------------

    def _validate(self):
        pa = self.sec_a_path.get().strip()
        pb = self.sec_b_path.get().strip()
        po = self.out_path.get().strip()

        for label, path in [("Section A", pa), ("Section B", pb)]:
            if not path:
                messagebox.showerror("Missing File", f"Please select the {label} Excel file.")
                return False
            if not os.path.isfile(path):
                messagebox.showerror("File Not Found", f"{label} file not found:\n{path}")
                return False
            try:
                xl      = pd.ExcelFile(path)
                missing = [s for s in REQUIRED_SHEETS if s not in xl.sheet_names]
                if missing:
                    messagebox.showerror(
                        "Invalid File",
                        f"{label}: Missing required sheets:\n" + "\n".join(missing))
                    return False
            except Exception as e:
                messagebox.showerror("Read Error", f"Cannot open {label} file:\n{e}")
                return False

        if not po:
            messagebox.showerror("Missing Output", "Please choose where to save the report.")
            return False
        return True

    # ---- GENERATE --------------------------------------------------

    def _on_generate(self):
        if not self._validate():
            return
        self.gen_btn.config(state='disabled')
        self.open_btn.config(state='disabled')
        self.progress.start(12)
        self.log_text.configure(state='normal')
        self.log_text.delete('1.0', 'end')
        self.log_text.configure(state='disabled')
        threading.Thread(target=self._run, daemon=True).start()

    def _run(self):
        try:
            la     = self.sec_a_label.get().strip() or 'XI-A'
            lb     = self.sec_b_label.get().strip() or 'XI-B'
            pa     = self.sec_a_path.get()
            pb     = self.sec_b_path.get()
            po     = self.out_path.get()
            school = self.school_var.get().strip()
            exc_skills = self.exclude_skills_var.get()

            self._log(f"Loading {la} ...", 'info')
            rows_a, subjs_a = load_section_xi(la, pa, exclude_skills=exc_skills,
                                              log_fn=lambda m: self._log(m, 'dim'))

            self._log(f"Loading {lb} ...", 'info')
            rows_b, subjs_b = load_section_xi(lb, pb, exclude_skills=exc_skills,
                                              log_fn=lambda m: self._log(m, 'dim'))

            self._log("Combining & calculating ranks ...", 'info')

            # Build case-insensitive name mapping: XI-B subject -> XI-A canonical name
            names_a_lower = {s['name'].lower(): s['name'] for s in subjs_a}
            rename_b = {}   # old_name -> canonical_name
            for s in subjs_b:
                canonical = names_a_lower.get(s['name'].lower())
                if canonical and canonical != s['name']:
                    rename_b[s['name']] = canonical
                    self._log(f"  Merging '{s['name']}' -> '{canonical}' (same subject)", 'dim')

            # Rename subject keys in rows_b and update subjs_b names
            for row in rows_b:
                for old, new in rename_b.items():
                    if old in row:
                        row[new] = row.pop(old)
            for s in subjs_b:
                if s['name'] in rename_b:
                    s['name'] = rename_b[s['name']]

            df = pd.DataFrame(rows_a + rows_b)
            df['Rank']  = df['Percentage'].rank(method='min', ascending=False).astype(int)
            df['Grade'] = df['Percentage'].apply(get_grade)

            all_subj_names = [s['name'] for s in subjs_a]
            for s in subjs_b:
                if s['name'] not in all_subj_names:
                    all_subj_names.append(s['name'])
            df['Result'] = df.apply(lambda r: get_result(r, all_subj_names), axis=1)

            sec_order = {la: 0, lb: 1}
            df['_ord'] = df['Section'].map(sec_order)
            df = df.sort_values(['_ord', 'Roll']).reset_index(drop=True)
            df.drop(columns=['_ord'], inplace=True)

            self._log(f"Writing Excel ({len(df)} students) ...", 'info')
            write_excel_xi(df, subjs_a, subjs_b, la, lb, po, school, exclude_skills=exc_skills,
                           log_fn=lambda m: self._log(m, 'dim'))

            self._log(f"\nok  Report saved!", 'ok')
            self._log(f"   {po}", 'ok')
            na = (df['Section'] == la).sum()
            nb = (df['Section'] == lb).sum()
            self._log(f"   {la}: {na} students ({len(subjs_a)} subjects)  |  "
                      f"{lb}: {nb} students ({len(subjs_b)} subjects)", 'info')
            pass_n = int((df['Result'] == 'PASS').sum())
            self._log(f"   Pass: {pass_n}  |  Fail: {len(df) - pass_n}", 'info')
            top = df.sort_values('Rank').iloc[0]
            self._log(f"   Topper: {top['Name']} ({top['Section']}) -- {top['Percentage']}%",
                      'info')

            self.after(0, self._on_success)

        except Exception as e:
            import traceback
            self._log(f"\nx  Error: {e}", 'error')
            self._log(traceback.format_exc(), 'error')
            self.after(0, self._on_error)

    def _on_success(self):
        self.progress.stop()
        self.gen_btn.config(state='normal')
        self.open_btn.config(state='normal', bg=BTN_GREEN)
        messagebox.showinfo("Success",
                            "Class XI combined result report generated!\n\n"
                            "Click 'Open Report' to view it.")

    def _on_error(self):
        self.progress.stop()
        self.gen_btn.config(state='normal')


# ------------------------------------------------------------------
if __name__ == '__main__':
    app = ResultAnalysisAppXI()
    app.mainloop()
