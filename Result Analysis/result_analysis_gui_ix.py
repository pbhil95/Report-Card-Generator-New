# -*- coding: utf-8 -*-
"""
JNV Result Analysis GUI -- Class IX
Combined Section A + Section B result report generator (IX format).

IX Marks Formula per subject (out of 100):
  PWT best = max(PWT-1, PWT-2) or max(PWT-3, PWT-4)
  PWT weight  = best / 8           -> out of 5
  MA/Port/SEA = 5 marks each       -> max 15
  HY / Annual = 80 marks as-is     -> max 80
  --------------------------------------------------
  Term total  = PWT(5) + MA(5) + Port(5) + SEA(5) + HY/Ann(80) = 100
                (scaled proportionally if any component is NA)
  Overall     = Term1 x 40%  +  Term2 x 60%  (rounded)
"""

import os
import sys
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
APP_TITLE  = "JNV Result Analysis Generator  --  Class IX"
APP_VER    = "v1.0"
ACCENT     = "#1B4F72"
ACCENT2    = "#2874A6"
BTN_GREEN  = "#1E8449"
BTN_HOVER  = "#145A32"
BG         = "#EAF2FB"
WHITE      = "#FFFFFF"
FONT_MAIN  = ("Segoe UI", 10)
FONT_BOLD  = ("Segoe UI", 10, "bold")
FONT_SMALL = ("Segoe UI", 9)

# Default subjects; overridden if subjects_config.json is found
DEFAULT_SUBJECTS = [
    'English', 'Hindi', 'Punjabi', 'Mathematics',
    'Science', 'Social Science', 'Skill Subject'
]

RANGE_LABELS = ['Below 33%', '33-59%', '60-74%', '75-89%', '90-95%', '95% & Above']

REQUIRED_SHEETS = [
    'STUDENT INFO', 'Half Yearly Exam', 'Annual Exam',
    'T1 Multiple Assessment', 'T1 Portfolio Weightage', 'T1 Sub Enrichment',
    'T2 Multiple Assessment', 'T2 Portfolio Weightage', 'T2 Sub Enrichment',
]

# IX component maxima (per term)
T1_MAX = {'pwt': 5, 'ma': 5, 'port': 5, 'sea': 5, 'hy':  80}
T2_MAX = {'pwt': 5, 'ma': 5, 'port': 5, 'sea': 5, 'ann': 80}
TERM_FULL_MAX = 100.0


# ------------------------------------------------------------------
#  MARKS CALCULATION LOGIC  (Class IX)
# ------------------------------------------------------------------

def to_numeric(val):
    if pd.isna(val):
        return np.nan, True, False
    s = str(val).strip().upper()
    if s in {'NA', 'N/A'}:
        return np.nan, True, False
    if s in {'AB', 'ABSENT'}:
        return 0.0, False, True
    try:
        return float(val), False, False
    except Exception:
        return np.nan, True, False


def _is_nan(v):
    return isinstance(v, float) and np.isnan(v)


def load_sheet_ix(path, sheet_name):
    """Load a marks sheet by position (drop Roll/Name, use 0-based integer index)."""
    try:
        df = pd.read_excel(path, sheet_name=sheet_name)
        if df is None or df.empty or df.shape[0] == 0:
            return None
        df = df.drop(columns=['Roll', 'Name'], errors='ignore')
        df = df.reset_index(drop=True)
        return df
    except Exception:
        return None


def get_val_by_pos(df, pos, subj):
    """Get (value, is_na, is_ab) for a student by row position and subject."""
    if df is None or subj not in df.columns or pos >= len(df):
        return np.nan, True, False
    return to_numeric(df.iloc[pos][subj])


def best_pwt_ix(df1, df2, pos, subj):
    """Return (best_value, is_na) for best of two PWT sheets for one student position+subject."""
    v1, na1, _ = get_val_by_pos(df1, pos, subj)
    v2, na2, _ = get_val_by_pos(df2, pos, subj)
    cands = [x for x, na in ((v1, na1), (v2, na2)) if not na and not _is_nan(x)]
    if cands:
        return max(cands), False
    return 0.0, True


def calc_term_total(components):
    """
    components: list of (value, is_na, max_val)
    Returns scaled-to-100 term total (float) or np.nan if all NA.
    """
    raw = denom = 0.0
    for v, na, max_v in components:
        if not na and not _is_nan(v):
            raw   += v
            denom += max_v
    if denom <= 0:
        return np.nan
    return round(raw / denom * TERM_FULL_MAX, 1)


def calc_overall_ix(t1, t2):
    """
    t1, t2: term totals (float or nan).
    Returns final overall mark (rounded int) or nan.
    """
    t1_ok = not _is_nan(t1)
    t2_ok = not _is_nan(t2)
    if t1_ok and t2_ok:
        return round(t1 * 0.4 + t2 * 0.6)
    if t1_ok:
        return round(t1)
    if t2_ok:
        return round(t2)
    return np.nan


def load_section_ix(label, path, subjects, exclude_skills=True, log_fn=None):
    def log(msg):
        if log_fn:
            log_fn(msg)

    log(f"  Reading STUDENT INFO ...")
    si = pd.read_excel(path, sheet_name='STUDENT INFO')
    si = si[si['Name'].notna()].copy()
    si['Roll'] = si['Roll'].astype(int)
    si = si.reset_index(drop=True)
    n  = len(si)
    log(f"  Found {n} students in {label}")

    log("  Loading marks sheets ...")
    sheet_names = [
        'Marks in PWT-1', 'Marks in PWT-2', 'Marks in PWT-3', 'Marks in PWT-4',
        'T1 Multiple Assessment', 'T1 Portfolio Weightage', 'T1 Sub Enrichment',
        'Half Yearly Exam',
        'T2 Multiple Assessment', 'T2 Portfolio Weightage', 'T2 Sub Enrichment',
        'Annual Exam',
    ]
    sh = {s: load_sheet_ix(path, s) for s in sheet_names}

    rows = []
    for pos, stu in si.iterrows():
        roll = int(stu['Roll'])
        row  = {
            'Roll':    roll,
            'Name':    str(stu['Name']).strip().title(),
            'Section': label,
        }
        total = 0.0
        count = 0

        for idx, subj in enumerate(subjects):
            # --- Term 1 ---
            b12, n12 = best_pwt_ix(sh['Marks in PWT-1'], sh['Marks in PWT-2'], pos, subj)
            pwt1_v   = 0.0 if n12 else round(b12 / 8, 1)

            ma1,   ma1_na,   _ = get_val_by_pos(sh['T1 Multiple Assessment'],  pos, subj)
            port1, port1_na, _ = get_val_by_pos(sh['T1 Portfolio Weightage'],  pos, subj)
            sea1,  sea1_na,  _ = get_val_by_pos(sh['T1 Sub Enrichment'],       pos, subj)
            hy,    hy_na,    _ = get_val_by_pos(sh['Half Yearly Exam'],         pos, subj)

            t1 = calc_term_total([
                (pwt1_v, n12,      T1_MAX['pwt']),
                (ma1,    ma1_na,   T1_MAX['ma']),
                (port1,  port1_na, T1_MAX['port']),
                (sea1,   sea1_na,  T1_MAX['sea']),
                (hy,     hy_na,    T1_MAX['hy']),
            ])

            # --- Term 2 ---
            b34, n34 = best_pwt_ix(sh['Marks in PWT-3'], sh['Marks in PWT-4'], pos, subj)
            pwt2_v   = 0.0 if n34 else round(b34 / 8, 1)

            ma2,   ma2_na,   _ = get_val_by_pos(sh['T2 Multiple Assessment'],  pos, subj)
            port2, port2_na, _ = get_val_by_pos(sh['T2 Portfolio Weightage'],  pos, subj)
            sea2,  sea2_na,  _ = get_val_by_pos(sh['T2 Sub Enrichment'],       pos, subj)
            ann,   ann_na,   _ = get_val_by_pos(sh['Annual Exam'],              pos, subj)

            t2 = calc_term_total([
                (pwt2_v, n34,      T2_MAX['pwt']),
                (ma2,    ma2_na,   T2_MAX['ma']),
                (port2,  port2_na, T2_MAX['port']),
                (sea2,   sea2_na,  T2_MAX['sea']),
                (ann,    ann_na,   T2_MAX['ann']),
            ])

            overall = calc_overall_ix(t1, t2)

            if not _is_nan(overall):
                row[subj] = int(overall)
                if not (exclude_skills and idx == 6):
                    total    += overall
                    count    += 1
            else:
                row[subj] = '-'

        row['Total']      = int(round(total)) if count > 0 else 0
        row['Percentage'] = round((total / (count * 100)) * 100, 2) if count > 0 else 0.0
        rows.append(row)

    return rows


def get_grade(pct):
    if pct >= 91: return 'A1'
    if pct >= 81: return 'A2'
    if pct >= 71: return 'B1'
    if pct >= 61: return 'B2'
    if pct >= 51: return 'C1'
    if pct >= 41: return 'C2'
    if pct >= 33: return 'D'
    return 'E'


def get_result(row, subjects):
    """Pass if all applicable subjects >= 33, else Fail."""
    for subj in subjects:
        v = row.get(subj, '-')
        if v != '-' and int(v) < 33:
            return 'FAIL'
    return 'PASS'


def classify_pct(pct):
    if pct < 33:  return 'Below 33%'
    if pct < 60:  return '33-59%'
    if pct < 75:  return '60-74%'
    if pct < 90:  return '75-89%'
    if pct <= 95: return '90-95%'
    return '95% & Above'


def classify_mark(m):
    if isinstance(m, str):
        return None
    return classify_pct(float(m))


# ------------------------------------------------------------------
#  EXCEL WRITER
# ------------------------------------------------------------------

def hdr_fill(hex_color):
    return PatternFill('solid', fgColor=hex_color)


FILLS = {
    'title':     hdr_fill('1B4F72'),
    'sec_hdr':   hdr_fill('2874A6'),
    'col_hdr':   hdr_fill('AED6F1'),
    'sec_a':     hdr_fill('D6EAF8'),
    'sec_b':     hdr_fill('FEF9E7'),
    'total_row': hdr_fill('D5F5E3'),
    'ana_hdr':   hdr_fill('1D6A39'),
    'ana_sub':   hdr_fill('E9F7EF'),
    'rng_hdr':   hdr_fill('784212'),
    'rng_row':   hdr_fill('FDEBD0'),
    'top3':      hdr_fill('A9DFBF'),
    'pass_fill': hdr_fill('D5F5E3'),
    'fail_fill': hdr_fill('FADBD8'),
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


def write_excel_ix(df, subjects, sec_a_label, sec_b_label,
                   out_path, school_name, exclude_skills=True, log_fn=None):
    def log(msg):
        if log_fn:
            log_fn(msg)

    log("Building Excel workbook ...")
    wb        = openpyxl.Workbook()
    n_subj    = len(subjects)
    sec_fills = {sec_a_label: FILLS['sec_a'], sec_b_label: FILLS['sec_b']}

    # Short header names for wide subjects
    subj_hdr = {
        'Social Science': 'Social\nSci.',
        'Skill Subject':  'Skill\nSubj.',
        'Mathematics':    'Math.',
    }

    # ================================================================
    # SHEET 1 -- Result Sheet
    # ================================================================
    ws = wb.active
    ws.title = 'Result Sheet'
    ws.sheet_view.showGridLines = False

    title_txt = (f"{school_name + ' -- ' if school_name else ''}"
                 f"Class IX  |  {sec_a_label} & {sec_b_label}  --  COMBINED RESULT ANALYSIS")
    n_cols = 5 + n_subj   # Roll Name Sec [subjects] Total Max % Rank Grade Result
    last_col = get_column_letter(n_cols + 5)

    ws.merge_cells(f'A1:{last_col}1')
    c = ws.cell(row=1, column=1, value=title_txt)
    c.font      = Font(name='Arial', bold=True, size=13, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['title']
    ws.row_dimensions[1].height = 26

    ws.merge_cells(f'A2:{last_col}2')
    sub_text = ('IX Formula: PWT(5)+MA(5)+Port(5)+SEA(5)+HY/Ann(80)=100  |  '
                'Overall = Term1 x 40% + Term2 x 60%')
    if exclude_skills:
        sub_text += '  |  Total, %, Rank based on Main Subjects (Skill Subj excluded)'
    else:
        sub_text += '  |  Total, %, Rank based on All Subjects'
    c = ws.cell(row=2, column=1, value=f'Jawahar Navodaya Vidyalaya  |  {sub_text}')
    c.font      = Font(name='Arial', size=8, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['sec_hdr']
    ws.row_dimensions[2].height = 15

    # Column headers
    HDR = (['Roll', 'Name', 'Sec']
           + [subj_hdr.get(s, s) for s in subjects]
           + ['Total', 'Max', '%', 'Rank', 'Grade', 'Result'])
    WIDTHS = ([6, 26, 7]
              + [9 if s not in subj_hdr else 9 for s in subjects]
              + [8, 6, 7, 6, 7, 8])

    for ci, (h, w) in enumerate(zip(HDR, WIDTHS), 1):
        cs(ws, 3, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[3].height = 32

    for ri, row in df.iterrows():
        er    = 4 + ri
        sec   = row['Section']
        fill  = sec_fills.get(sec, FILLS['sec_a'])
        grade = row['Grade']
        res   = row['Result']
        pct   = row['Percentage']
        if exclude_skills and len(subjects) > 6:
            inc_subjs = [s for i, s in enumerate(subjects) if i != 6]
            max_m = sum(1 for s in inc_subjs if row[s] != '-') * 100
        else:
            max_m = sum(1 for s in subjects if row[s] != '-') * 100

        vals = ([row['Roll'], row['Name'], sec]
                + [row[s] for s in subjects]
                + [row['Total'], max_m, pct, row['Rank'], grade, res])

        for ci, v in enumerate(vals, 1):
            al = 'left' if ci == 2 else 'center'
            f  = fill
            n_grade_col  = 4 + n_subj + 4   # Grade column index
            n_result_col = 4 + n_subj + 5   # Result column index
            if ci == n_grade_col:
                f = hdr_fill(GRADE_CLR.get(grade, 'FFFFFF'))
            elif ci == n_result_col:
                f = FILLS['pass_fill'] if res == 'PASS' else FILLS['fail_fill']
            c2 = cs(ws, er, ci, v, align=al, fill=f)
            if ci == 3 + n_subj + 3:        # % column
                c2.number_format = '0.00'

    ws.freeze_panes = 'D4'

    # ================================================================
    # SHEET 2 -- Subject Analysis
    # ================================================================
    log("  Writing Subject Analysis sheet ...")
    ws2 = wb.create_sheet('Subject Analysis')
    ws2.sheet_view.showGridLines = False

    ws2.merge_cells('A1:L1')
    c = ws2.cell(row=1, column=1,
                 value=f'SUBJECT-WISE ANALYSIS  --  Class IX  |  {sec_a_label} & {sec_b_label} COMBINED')
    c.font      = Font(name='Arial', bold=True, size=12, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['title']
    ws2.row_dimensions[1].height = 24

    # -- marks range per subject --
    ws2.merge_cells('A3:L3')
    c = ws2.cell(row=3, column=1,
                 value='MARKS RANGE DISTRIBUTION PER SUBJECT  (each subject out of 100)')
    c.font      = Font(name='Arial', bold=True, size=10, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['ana_hdr']
    ws2.row_dimensions[3].height = 20

    rng_hdr = ['Subject', 'Students', 'Below 33%', '33-59%', '60-74%',
               '75-89%', '90-95%', '95% & Above', 'Avg Marks', '% Fail', '% Pass']
    rng_w   = [20, 10, 11, 9, 9, 9, 9, 12, 11, 9, 9]
    for ci, (h, w) in enumerate(zip(rng_hdr, rng_w), 1):
        cs(ws2, 4, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)
        ws2.column_dimensions[get_column_letter(ci)].width = w
    ws2.row_dimensions[4].height = 30

    sr = 5
    for subj in subjects:
        marks = [float(r[subj]) for _, r in df.iterrows() if r[subj] != '-']
        n_app = len(marks)
        cnts  = {lb: 0 for lb in RANGE_LABELS}
        for m in marks:
            lb = classify_mark(m)
            if lb:
                cnts[lb] += 1
        avg      = round(sum(marks) / n_app, 1) if marks else 0.0
        pct_fail = round(cnts['Below 33%'] / n_app * 100, 1) if n_app else 0.0
        pct_pass = round(100 - pct_fail, 1)

        vals = [subj, n_app] + [cnts[lb] for lb in RANGE_LABELS] + [avg, pct_fail, pct_pass]
        for ci, v in enumerate(vals, 1):
            f = FILLS['ana_sub']
            if ci == 3 and cnts['Below 33%'] > 0:
                f = hdr_fill('FADBD8')
            cs(ws2, sr, ci, v, fill=f, align='left' if ci == 1 else 'center')
        sr += 1

    # -- overall pct range --
    gap = sr + 2
    ws2.merge_cells(f'A{gap}:L{gap}')
    c = ws2.cell(row=gap, column=1,
                 value=f'OVERALL PERCENTAGE RANGE  ({sec_a_label} & {sec_b_label} Combined)')
    c.font      = Font(name='Arial', bold=True, size=10, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['rng_hdr']
    ws2.row_dimensions[gap].height = 20

    phr = gap + 1; pdr = gap + 2
    for ci, h in enumerate(['Range', 'No. of Students', '% of Total', 'Cumulative %'], 1):
        cs(ws2, phr, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)

    total_s = len(df); cum = 0.0
    for ri2, lb in enumerate(RANGE_LABELS):
        cnt  = sum(1 for _, r in df.iterrows() if classify_pct(r['Percentage']) == lb)
        po   = round(cnt / total_s * 100, 1) if total_s else 0
        cum += po
        f    = FILLS['rng_row']
        if lb == 'Below 33%' and cnt > 0:
            f = hdr_fill('FADBD8')
        for ci, v in enumerate([lb, cnt, f'{po}%', f'{round(cum, 1)}%'], 1):
            cs(ws2, pdr + ri2, ci, v, fill=f, align='left' if ci == 1 else 'center')

    tot_r = pdr + len(RANGE_LABELS)
    for ci, v in enumerate(['TOTAL', total_s, '100%', ''], 1):
        cs(ws2, tot_r, ci, v, bold=True, fill=FILLS['total_row'])

    # -- Pass / Fail summary --
    pf_gap = tot_r + 2
    ws2.merge_cells(f'A{pf_gap}:L{pf_gap}')
    c = ws2.cell(row=pf_gap, column=1, value='PASS / FAIL SUMMARY')
    c.font      = Font(name='Arial', bold=True, size=10, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['sec_hdr']
    ws2.row_dimensions[pf_gap].height = 20

    pf_hdr = ['Section', 'Students', 'Pass', 'Pass %', 'Fail', 'Fail %',
              'Highest %', 'Lowest %', 'Average %']
    for ci, h in enumerate(pf_hdr, 1):
        cs(ws2, pf_gap + 1, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)

    for ri3, sec in enumerate([sec_a_label, sec_b_label, 'Both'], 1):
        sdf  = df if sec == 'Both' else df[df['Section'] == sec]
        ns   = len(sdf)
        pn   = int((sdf['Result'] == 'PASS').sum())
        fn   = ns - pn
        hi   = round(sdf['Percentage'].max(), 2) if ns else 0
        lo   = round(sdf['Percentage'].min(), 2) if ns else 0
        av   = round(sdf['Percentage'].mean(), 2) if ns else 0
        f    = (FILLS['sec_a'] if sec == sec_a_label else
                FILLS['sec_b'] if sec == sec_b_label else FILLS['total_row'])
        vals = [sec, ns, pn, f'{round(pn/ns*100,1) if ns else 0}%',
                fn, f'{round(fn/ns*100,1) if ns else 0}%', hi, lo, av]
        for ci, v in enumerate(vals, 1):
            cs(ws2, pf_gap + 1 + ri3, ci, v, bold=(sec == 'Both'), fill=f,
               align='left' if ci == 1 else 'center')

    # ================================================================
    # SHEET 3 -- Rank List
    # ================================================================
    log("  Writing Rank List sheet ...")
    ws3 = wb.create_sheet('Rank List')
    ws3.sheet_view.showGridLines = False

    ws3.merge_cells('A1:H1')
    c = ws3.cell(row=1, column=1,
                 value=f'MERIT / RANK LIST  --  Class IX  |  {sec_a_label} & {sec_b_label} COMBINED')
    c.font      = Font(name='Arial', bold=True, size=12, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['title']
    ws3.row_dimensions[1].height = 24

    rk_hdrs = ['Rank', 'Roll', 'Name', 'Section', 'Total', '%', 'Grade', 'Result']
    rk_ws   = [7, 7, 28, 10, 9, 10, 8, 8]
    for ci, (h, w) in enumerate(zip(rk_hdrs, rk_ws), 1):
        cs(ws3, 2, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)
        ws3.column_dimensions[get_column_letter(ci)].width = w

    df_r = df.sort_values('Rank').reset_index(drop=True)
    for ri4, row in df_r.iterrows():
        rr    = 3 + ri4
        grade = row['Grade']
        res   = row['Result']
        sf    = sec_fills.get(row['Section'], FILLS['sec_a'])
        f     = FILLS['top3'] if ri4 < 3 else sf
        for ci, v in enumerate([row['Rank'], row['Roll'], row['Name'], row['Section'],
                                 row['Total'], row['Percentage'], grade, res], 1):
            gf = (hdr_fill(GRADE_CLR.get(grade, 'FFFFFF')) if ci == 7 else
                  (FILLS['pass_fill'] if res == 'PASS' else FILLS['fail_fill']) if ci == 8
                  else f)
            c2 = cs(ws3, rr, ci, v, fill=gf, align='left' if ci == 3 else 'center',
                    bold=(ri4 < 3))
            if ci == 6:
                c2.number_format = '0.00'

    note_r = 3 + len(df_r) + 1
    ws3.merge_cells(f'A{note_r}:H{note_r}')
    c = ws3.cell(row=note_r, column=1,
                 value='* Green highlight = Top 3 students  |  PASS = all subjects >= 33')
    c.font      = Font(name='Arial', italic=True, size=9)
    c.alignment = Alignment(horizontal='left')

    # ================================================================
    # Save
    # ================================================================
    log(f"Saving to: {out_path}")
    wb.save(out_path)
    log("Done!")


# ------------------------------------------------------------------
#  GUI APPLICATION
# ------------------------------------------------------------------

class ResultAnalysisAppIX(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.resizable(False, False)
        self.configure(bg=BG)
        self._center(860, 680)
        self.subjects = list(DEFAULT_SUBJECTS)
        self._try_load_subjects_config()
        self._build_ui()

    def _center(self, w, h):
        self.update_idletasks()
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _try_load_subjects_config(self):
        """Load subjects from subjects_config.json if alongside this script."""
        import json
        candidates = [
            os.path.join(os.path.dirname(os.path.abspath(__file__)),
                         'ReportCard IX', 'subjects_config.json'),
            os.path.join(os.path.dirname(os.path.abspath(__file__)),
                         'subjects_config_ix.json'),
        ]
        for p in candidates:
            if os.path.isfile(p):
                try:
                    with open(p, encoding='utf-8') as f:
                        data = json.load(f)
                    if 'subjects' in data and isinstance(data['subjects'], list):
                        self.subjects = data['subjects']
                        return
                except Exception:
                    pass

    # ---- UI --------------------------------------------------------

    def _build_ui(self):
        self._build_header()
        body = tk.Frame(self, bg=BG, padx=20, pady=10)
        body.pack(fill='both', expand=True)
        self._build_school_row(body)
        self._build_subjects_row(body)
        self._build_file_card(body, 'A', 0)
        self._build_file_card(body, 'B', 1)
        self._build_output_row(body)
        self._build_generate_btn(body)
        self._build_log(body)
        self._build_footer()

    def _build_header(self):
        hdr = tk.Frame(self, bg=ACCENT, height=72)
        hdr.pack(fill='x')
        hdr.pack_propagate(False)
        tk.Label(hdr, text="JNV Result Analysis  --  Class IX",
                 font=("Segoe UI", 15, "bold"), bg=ACCENT, fg=WHITE).pack(side='left', padx=20)
        tk.Label(hdr, text="Combined Section A + B",
                 font=("Segoe UI", 10), bg=ACCENT, fg='#AED6F1').pack(side='left', padx=6)
        tk.Label(hdr, text=APP_VER,
                 font=("Segoe UI", 9), bg=ACCENT, fg='#7FB3D3').pack(side='right', padx=16)

    def _build_school_row(self, parent):
        fr = tk.LabelFrame(parent, text=" School / Report Settings ",
                           font=FONT_BOLD, bg=BG, fg=ACCENT, bd=1, relief='groove')
        fr.pack(fill='x', pady=(8, 4))
        tk.Label(fr, text="School Name (optional):", font=FONT_MAIN, bg=BG).grid(
            row=0, column=0, padx=10, pady=6, sticky='w')
        self.school_var = tk.StringVar(value="Jawahar Navodaya Vidyalaya")
        tk.Entry(fr, textvariable=self.school_var, width=50, font=FONT_MAIN).grid(
            row=0, column=1, padx=6, pady=6, sticky='w')

    def _build_subjects_row(self, parent):
        fr = tk.LabelFrame(parent, text=" Subjects (edit if different from config) ",
                           font=FONT_BOLD, bg=BG, fg=ACCENT, bd=1, relief='groove')
        fr.pack(fill='x', pady=4)

        tk.Label(fr, text="Subjects (comma-separated):", font=FONT_MAIN, bg=BG).grid(
            row=0, column=0, padx=10, pady=6, sticky='w')
        self.subjects_var = tk.StringVar(value=', '.join(self.subjects))
        subj_entry = tk.Entry(fr, textvariable=self.subjects_var, width=68, font=FONT_SMALL)
        subj_entry.grid(row=0, column=1, padx=6, pady=6, sticky='w')

        note = tk.Label(fr,
                        text=f"Auto-loaded from subjects_config.json  |  {len(self.subjects)} subjects",
                        font=FONT_SMALL, bg=BG, fg='#555555')
        note.grid(row=1, column=1, padx=6, sticky='w')
        self._subj_note = note

        self.exclude_skills_var = tk.BooleanVar(value=True)
        exc_cb = tk.Checkbutton(fr, text="Calculate Total, % & Rank on Main Subjects Only (Exclude Skill Subject)",
                                variable=self.exclude_skills_var, font=FONT_MAIN, bg=BG)
        exc_cb.grid(row=2, column=0, columnspan=2, padx=10, pady=(0, 6), sticky='w')

    def _build_file_card(self, parent, which, idx):
        color   = '#D6EAF8' if which == 'A' else '#FEF9E7'
        bdr_clr = '#2874A6' if which == 'A' else '#B7770D'

        fr = tk.LabelFrame(parent,
                           text=f"  Section {which}  --  Input File  ",
                           font=FONT_BOLD, bg=color, fg=bdr_clr,
                           bd=2, relief='groove')
        fr.pack(fill='x', pady=4)

        tk.Label(fr, text="Section label:", font=FONT_MAIN, bg=color).grid(
            row=0, column=0, padx=10, pady=6, sticky='w')
        lbl_var = tk.StringVar(value=f"IX-{which}")
        tk.Entry(fr, textvariable=lbl_var, width=16, font=FONT_MAIN).grid(
            row=0, column=1, padx=4, pady=6, sticky='w')

        tk.Label(fr, text="Excel file:", font=FONT_MAIN, bg=color).grid(
            row=0, column=2, padx=(16, 4), pady=6, sticky='w')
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

        status = tk.Label(fr, text="o No file selected",
                          font=FONT_SMALL, bg=color, fg='#888888')
        status.grid(row=1, column=1, columnspan=4, padx=10, sticky='w')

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
            font=FONT_MAIN,
            bg='#5D6D7E', fg=WHITE,
            activebackground='#333', activeforeground=WHITE,
            relief='flat', padx=12, pady=8, cursor='hand2',
            state='disabled',
            command=self._open_output)
        self.open_btn.pack(side='left', padx=12)

        self.progress = ttk.Progressbar(fr, mode='indeterminate', length=200)
        self.progress.pack(side='right', padx=10)

    def _build_log(self, parent):
        fr = tk.LabelFrame(parent, text=" Log ",
                           font=FONT_BOLD, bg=BG, fg=ACCENT, bd=1, relief='groove')
        fr.pack(fill='both', expand=True, pady=(4, 0))

        self.log_text = tk.Text(
            fr, height=8, font=("Consolas", 9),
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
        ft = tk.Frame(self, bg='#C8D8EC', height=24)
        ft.pack(fill='x', side='bottom')
        ft.pack_propagate(False)
        tk.Label(ft,
                 text="IX Formula: PWT(5)+MA(5)+Port(5)+SEA(5)+HY/Ann(80)=100  |  "
                      "Overall=T1x40%+T2x60%  |  Pass: all subjects >= 33",
                 font=("Segoe UI", 8), bg='#C8D8EC', fg='#1B4F72').pack(side='left', padx=10)

    # ---- HELPERS ---------------------------------------------------

    def _browse(self, path_var):
        f = filedialog.askopenfilename(
            title="Select Class IX Primary Data Input Excel",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")])
        if f:
            path_var.set(f)

    def _browse_out(self):
        f = filedialog.asksaveasfilename(
            title="Save Report As",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile="IX_Combined_Result_Analysis.xlsx")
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

    def _get_subjects(self):
        """Parse subjects from the editable entry."""
        raw = self.subjects_var.get()
        return [s.strip() for s in raw.split(',') if s.strip()]

    # ---- VALIDATION ------------------------------------------------

    def _validate(self):
        pa = self.sec_a_path.get().strip()
        pb = self.sec_b_path.get().strip()
        po = self.out_path.get().strip()

        if not pa:
            messagebox.showerror("Missing File", "Please select the Section A Excel file.")
            return False
        if not os.path.isfile(pa):
            messagebox.showerror("File Not Found", f"Section A file not found:\n{pa}")
            return False
        if not pb:
            messagebox.showerror("Missing File", "Please select the Section B Excel file.")
            return False
        if not os.path.isfile(pb):
            messagebox.showerror("File Not Found", f"Section B file not found:\n{pb}")
            return False
        if not po:
            messagebox.showerror("Missing Output",
                                 "Please choose a location to save the report.")
            return False
        if not self._get_subjects():
            messagebox.showerror("No Subjects",
                                 "Please enter at least one subject name.")
            return False

        for label, path in [(self.sec_a_label.get(), pa), (self.sec_b_label.get(), pb)]:
            try:
                xl      = pd.ExcelFile(path)
                missing = [s for s in REQUIRED_SHEETS if s not in xl.sheet_names]
                if missing:
                    messagebox.showerror(
                        "Invalid File",
                        f"{label}: Missing required sheets:\n" + "\n".join(missing))
                    return False
            except Exception as e:
                messagebox.showerror("Read Error",
                                     f"Cannot open {label} file:\n{e}")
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
            la       = self.sec_a_label.get().strip() or 'IX-A'
            lb       = self.sec_b_label.get().strip() or 'IX-B'
            pa       = self.sec_a_path.get()
            pb       = self.sec_b_path.get()
            po       = self.out_path.get()
            school   = self.school_var.get().strip()
            subjects = self._get_subjects()
            exc_skills = self.exclude_skills_var.get()

            self._log(f"Subjects: {', '.join(subjects)}", 'dim')
            self._log(f"Loading {la} ...", 'info')
            rows_a = load_section_ix(la, pa, subjects, exclude_skills=exc_skills,
                                     log_fn=lambda m: self._log(m, 'dim'))

            self._log(f"Loading {lb} ...", 'info')
            rows_b = load_section_ix(lb, pb, subjects, exclude_skills=exc_skills,
                                     log_fn=lambda m: self._log(m, 'dim'))

            self._log("Combining & calculating ranks ...", 'info')
            df = pd.DataFrame(rows_a + rows_b)
            df['Rank']   = df['Percentage'].rank(method='min', ascending=False).astype(int)
            df['Grade']  = df['Percentage'].apply(get_grade)
            df['Result'] = df.apply(lambda r: get_result(r, subjects), axis=1)

            sec_order = {la: 0, lb: 1}
            df['_ord'] = df['Section'].map(sec_order)
            df = df.sort_values(['_ord', 'Roll']).reset_index(drop=True)
            df.drop(columns=['_ord'], inplace=True)

            self._log(f"Writing Excel ({len(df)} students) ...", 'info')
            write_excel_ix(df, subjects, la, lb, po, school, exclude_skills=exc_skills,
                           log_fn=lambda m: self._log(m, 'dim'))

            self._log(f"\nok  Report saved successfully!", 'ok')
            self._log(f"   {po}", 'ok')
            na = (df['Section'] == la).sum()
            nb = (df['Section'] == lb).sum()
            self._log(f"   {la}: {na} students  |  {lb}: {nb} students", 'info')

            pass_n = (df['Result'] == 'PASS').sum()
            fail_n = len(df) - pass_n
            self._log(f"   Pass: {pass_n}  |  Fail: {fail_n}", 'info')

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
                            "Class IX combined result report generated!\n\n"
                            "Click 'Open Report' to view it.")

    def _on_error(self):
        self.progress.stop()
        self.gen_btn.config(state='normal')


# ------------------------------------------------------------------
if __name__ == '__main__':
    app = ResultAnalysisAppIX()
    app.mainloop()
