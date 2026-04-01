# -*- coding: utf-8 -*-
"""
JNV Result Analysis GUI
Combined Section A + Section B result report generator (VI-VIII format).
Overall marks formula: Term1x40% + Term2x60%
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

# ----------------------------------------------
#  CONSTANTS
# ----------------------------------------------
APP_TITLE  = "JNV Result Analysis Generator"
APP_VER    = "v1.0"
ACCENT     = "#1F3864"   # dark navy
ACCENT2    = "#2E75B6"   # medium blue
BTN_GREEN  = "#217346"
BTN_HOVER  = "#185A32"
BG         = "#F0F4FA"
WHITE      = "#FFFFFF"
FONT_MAIN  = ("Segoe UI", 10)
FONT_BOLD  = ("Segoe UI", 10, "bold")
FONT_TITLE = ("Segoe UI", 14, "bold")
FONT_SMALL = ("Segoe UI", 9)

SUBJECTS = [
    'English', 'Hindi', 'Punjabi', 'Mathematics', 'Science',
    'Social Science', 'Art Education', 'Physical Education', 'Vocational Education'
]
RANGE_LABELS = ['Below 33%', '33-59%', '60-74%', '75-89%', '90-95%', '95% & Above']

REQUIRED_SHEETS = [
    'STUDENT INFO', 'Half Yearly Exam', 'Annual Exam',
    'T1 Multiple Assessment', 'T1 Portfolio Weightage', 'T1 Sub Enrichment',
    'T2 Multiple Assessment', 'T2 Portfolio Weightage', 'T2 Sub Enrichment',
]

# ----------------------------------------------
#  MARKS CALCULATION LOGIC
# ----------------------------------------------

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


def load_sheet(path, sheet):
    try:
        df = pd.read_excel(path, sheet_name=sheet)
        if df.empty or df.shape[0] == 0:
            return None
        df = df.drop(columns=['Roll', 'Name'], errors='ignore')
        return df
    except Exception:
        return None


def get_col(df, subj):
    if df is None or subj not in df.columns:
        return None
    return df[subj]


def best_pwt(s1, s2, n):
    result  = np.zeros(n)
    is_na   = np.ones(n, dtype=bool)
    for i in range(n):
        v1 = v2 = np.nan
        if s1 is not None and i < len(s1):
            v1, _, _ = to_numeric(s1.iloc[i])
        if s2 is not None and i < len(s2):
            v2, _, _ = to_numeric(s2.iloc[i])
        cands = [x for x in (v1, v2) if not np.isnan(x)]
        if cands:
            result[i] = max(cands)
            is_na[i]  = False
    return result, is_na


def _is_nan(v):
    return isinstance(v, float) and np.isnan(v)


def calc_subject_overall(n,
                          t1_best, t1_na, t1_ma, t1_port, t1_sea, hy,
                          t2_best, t2_na, t2_ma, t2_port, t2_sea, annual):
    T1 = {'pwt': 20, 'ma': 10, 'port': 10, 'sea': 10, 'hy': 50}
    T2 = {'pwt': 20, 'ma': 10, 'port': 10, 'sea': 10, 'ann': 50}
    overall = np.full(n, np.nan)

    def gv(series, i):
        if series is None or i >= len(series):
            return np.nan, True, False
        return to_numeric(series.iloc[i])

    for i in range(n):
        # ---- Term 1 ----
        p1  = 0.0 if t1_na[i] else round(t1_best[i] / 2, 1)
        p1n = t1_na[i]
        m1, m1n, _ = gv(t1_ma,   i)
        o1, o1n, _ = gv(t1_port, i)
        e1, e1n, _ = gv(t1_sea,  i)
        h,  hn,  _ = gv(hy,      i)
        h50 = round(h * 0.625, 1) if not hn else np.nan

        raw1 = den1 = 0.0
        for v, na, mx in ((p1, p1n, T1['pwt']), (m1, m1n, T1['ma']),
                           (o1, o1n, T1['port']), (e1, e1n, T1['sea']),
                           (h50, hn, T1['hy'])):
            if not na and not _is_nan(v):
                raw1 += v; den1 += mx
        t1s = round(raw1 / den1 * 100, 1) if den1 > 0 else np.nan

        # ---- Term 2 ----
        p2  = 0.0 if t2_na[i] else round(t2_best[i] / 2, 1)
        p2n = t2_na[i]
        m2, m2n, _ = gv(t2_ma,   i)
        o2, o2n, _ = gv(t2_port, i)
        e2, e2n, _ = gv(t2_sea,  i)
        a,  an,  _ = gv(annual,  i)
        a50 = round(a * 0.625, 1) if not an else np.nan

        raw2 = den2 = 0.0
        for v, na, mx in ((p2, p2n, T2['pwt']), (m2, m2n, T2['ma']),
                           (o2, o2n, T2['port']), (e2, e2n, T2['sea']),
                           (a50, an, T2['ann'])):
            if not na and not _is_nan(v):
                raw2 += v; den2 += mx
        t2s = round(raw2 / den2 * 100, 1) if den2 > 0 else np.nan

        if not _is_nan(t1s) and not _is_nan(t2s):
            overall[i] = round(t1s * 0.4 + t2s * 0.6)
        elif not _is_nan(t1s):
            overall[i] = round(t1s)
        elif not _is_nan(t2s):
            overall[i] = round(t2s)

    return overall


def load_section(label, path, exclude_skills=True, log_fn=None):
    def log(msg):
        if log_fn:
            log_fn(msg)

    log(f"  Reading STUDENT INFO ...")
    si = pd.read_excel(path, sheet_name='STUDENT INFO')
    si = si[si['Name'].notna()].reset_index(drop=True)
    n  = len(si)
    log(f"  Found {n} students in {label}")

    snames = [
        'Marks in PWT-1', 'Marks in PWT-2', 'Marks in PWT-3', 'Marks in PWT-4',
        'T1 Multiple Assessment', 'T1 Portfolio Weightage', 'T1 Sub Enrichment',
        'Half Yearly Exam',
        'T2 Multiple Assessment', 'T2 Portfolio Weightage', 'T2 Sub Enrichment',
        'Annual Exam',
    ]
    log(f"  Loading marks sheets ...")
    sheets = {s: load_sheet(path, s) for s in snames}

    subj_marks = {}
    for subj in SUBJECTS:
        b12, n12 = best_pwt(get_col(sheets['Marks in PWT-1'], subj),
                             get_col(sheets['Marks in PWT-2'], subj), n)
        b34, n34 = best_pwt(get_col(sheets['Marks in PWT-3'], subj),
                             get_col(sheets['Marks in PWT-4'], subj), n)
        subj_marks[subj] = calc_subject_overall(
            n, b12, n12,
            get_col(sheets['T1 Multiple Assessment'], subj),
            get_col(sheets['T1 Portfolio Weightage'], subj),
            get_col(sheets['T1 Sub Enrichment'], subj),
            get_col(sheets['Half Yearly Exam'], subj),
            b34, n34,
            get_col(sheets['T2 Multiple Assessment'], subj),
            get_col(sheets['T2 Portfolio Weightage'], subj),
            get_col(sheets['T2 Sub Enrichment'], subj),
            get_col(sheets['Annual Exam'], subj),
        )

    rows = []
    for i in range(n):
        row = {
            'Roll':    int(si['Roll'].iloc[i]),
            'Name':    str(si['Name'].iloc[i]).strip().title(),
            'Section': label,
        }
        total = 0.0; count = 0
        for subj in SUBJECTS:
            v = subj_marks[subj][i]
            if not np.isnan(v):
                row[subj] = int(v)
                if not (exclude_skills and subj in ['Art Education', 'Physical Education', 'Vocational Education']):
                    total += v
                    count += 1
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


def classify_pct(pct):
    if pct < 33:  return 'Below 33%'
    if pct < 60:  return '33-59%'
    if pct < 75:  return '60-74%'
    if pct < 90:  return '75-89%'
    if pct <= 95: return '90-95%'
    return '95% & Above'


def classify_mark(m):
    if isinstance(m, str): return None
    return classify_pct(m)


# ----------------------------------------------
#  EXCEL WRITER
# ----------------------------------------------

def hdr_fill(hex_color):
    return PatternFill('solid', fgColor=hex_color)

FILLS = {
    'title':      hdr_fill('1F3864'),
    'sec_hdr':    hdr_fill('2E75B6'),
    'col_hdr':    hdr_fill('BDD7EE'),
    'sec_a':      hdr_fill('DEEAF1'),
    'sec_b':      hdr_fill('FFF2CC'),
    'total_row':  hdr_fill('D6E4BC'),
    'ana_hdr':    hdr_fill('375623'),
    'ana_sub':    hdr_fill('E2EFDA'),
    'rng_hdr':    hdr_fill('C55A11'),
    'rng_row':    hdr_fill('FCE4D6'),
    'top3':       hdr_fill('C6EFCE'),
}
GRADE_CLR = {
    'A1': 'C6EFCE', 'A2': 'C6EFCE',
    'B1': 'FFEB9C', 'B2': 'FFEB9C',
    'C1': 'FFCC99', 'C2': 'FFCC99',
    'D':  'FFC7CE', 'E':  'FF0000',
}

_thin = Side(style='thin')
_BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)


def cs(ws, row, col, value, bold=False, fill=None, align='center',
       sz=9, color='000000', wrap=False, nfmt=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(name='Arial', bold=bold, size=sz, color=color)
    c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=wrap)
    c.border    = _BORDER
    if fill:   c.fill          = fill
    if nfmt:   c.number_format = nfmt
    return c


def write_excel(df, sec_a_label, sec_b_label, out_path, school_name, class_name="VI", exclude_skills=True, log_fn=None):
    def log(msg):
        if log_fn: log_fn(msg)

    log("Building Excel workbook ...")

    wb = openpyxl.Workbook()
    sec_fills = {sec_a_label: FILLS['sec_a'], sec_b_label: FILLS['sec_b']}

    # -- Sheet 1: Result Sheet -------------------------------------------
    ws = wb.active
    ws.title = 'Result Sheet'
    ws.sheet_view.showGridLines = False

    title_txt = (f"{school_name + ' -- ' if school_name else ''}"
                 f"CLASS {class_name} -- {sec_a_label} & {sec_b_label} -- COMBINED RESULT ANALYSIS")
    ws.merge_cells('A1:Q1')
    c = ws.cell(row=1, column=1, value=title_txt)
    c.font      = Font(name='Arial', bold=True, size=13, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['title']
    ws.row_dimensions[1].height = 26

    ws.merge_cells('A2:Q2')
    sub_text = 'Overall Marks = Term 1 x 40%  +  Term 2 x 60%'
    if exclude_skills:
        sub_text += '  |  Total, %, Rank based on 6 Main Subjects (Art/PE/Voc excluded)'
    else:
        sub_text += '  |  Total, %, Rank based on all 9 Subjects'
    c = ws.cell(row=2, column=1,
                value=f'Jawahar Navodaya Vidyalaya  |  {sub_text}')
    c.font      = Font(name='Arial', size=9, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['sec_hdr']
    ws.row_dimensions[2].height = 16

    HDR = ['Roll', 'Name', 'Sec', 'English', 'Hindi', 'Punjabi', 'Mathematics',
           'Science', 'Social\nSci.', 'Art\nEduc.', 'Phy.\nEduc.', 'Voc.\nEduc.',
           'Total', 'Max', '%', 'Rank', 'Grade']
    WIDTHS = [6, 24, 7, 9, 8, 9, 12, 9, 9, 8, 8, 8, 8, 6, 7, 6, 7]

    for ci, (h, w) in enumerate(zip(HDR, WIDTHS), 1):
        cs(ws, 3, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[3].height = 30

    for ri, row in df.iterrows():
        er    = 4 + ri
        sec   = row['Section']
        fill  = sec_fills.get(sec, FILLS['sec_a'])
        grade = row['Grade']
        pct   = row['Percentage']
        if exclude_skills:
            inc_subjs = [s for s in SUBJECTS if s not in ['Art Education', 'Physical Education', 'Vocational Education']]
            max_m = sum(1 for s in inc_subjs if row[s] != '-') * 100
        else:
            max_m = sum(1 for s in SUBJECTS if row[s] != '-') * 100

        vals = ([row['Roll'], row['Name'], sec]
                + [row[s] for s in SUBJECTS]
                + [row['Total'], max_m, pct, row['Rank'], grade])

        for ci, v in enumerate(vals, 1):
            al = 'left' if ci == 2 else 'center'
            f  = fill
            if ci == len(vals):             # Grade cell
                f = hdr_fill(GRADE_CLR.get(grade, 'FFFFFF'))
            c2 = cs(ws, er, ci, v, align=al, fill=f)
            if ci == 15:                    # % column
                c2.number_format = '0.00'

    ws.freeze_panes = 'D4'

    # -- Sheet 2: Subject Analysis ---------------------------------------
    log("  Writing Subject Analysis sheet ...")
    ws2 = wb.create_sheet('Subject Analysis')
    ws2.sheet_view.showGridLines = False

    ws2.merge_cells('A1:K1')
    c = ws2.cell(row=1, column=1,
                 value=f'SUBJECT-WISE ANALYSIS  --  CLASS {class_name} ({sec_a_label} & {sec_b_label} COMBINED)')
    c.font      = Font(name='Arial', bold=True, size=12, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['title']
    ws2.row_dimensions[1].height = 24

    # --- marks range per subject ---
    ws2.merge_cells('A3:K3')
    c = ws2.cell(row=3, column=1, value='MARKS RANGE DISTRIBUTION PER SUBJECT  (each subject out of 100)')
    c.font      = Font(name='Arial', bold=True, size=10, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['ana_hdr']
    ws2.row_dimensions[3].height = 20

    rng_hdr = ['Subject', 'Students', 'Below 33%', '33-59%', '60-74%',
               '75-89%', '90-95%', '95% & Above', 'Avg Marks', '% Fail', '% Pass']
    rng_w   = [22, 10, 11, 9, 9, 9, 9, 12, 11, 9, 9]
    for ci, (h, w) in enumerate(zip(rng_hdr, rng_w), 1):
        cs(ws2, 4, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)
        ws2.column_dimensions[get_column_letter(ci)].width = w
    ws2.row_dimensions[4].height = 30

    sr = 5
    for subj in SUBJECTS:
        marks = [float(r[subj]) for _, r in df.iterrows() if r[subj] != '-']
        n_app = len(marks)
        cnts  = {lb: 0 for lb in RANGE_LABELS}
        for m in marks:
            lb = classify_mark(m)
            if lb: cnts[lb] += 1
        avg      = round(sum(marks) / n_app, 1) if marks else 0.0
        pct_fail = round(cnts['Below 33%'] / n_app * 100, 1) if n_app else 0.0
        pct_pass = round(100 - pct_fail, 1)

        vals = [subj, n_app] + [cnts[lb] for lb in RANGE_LABELS] + [avg, pct_fail, pct_pass]
        for ci, v in enumerate(vals, 1):
            f = FILLS['ana_sub']
            if ci == 3 and cnts['Below 33%'] > 0:
                f = hdr_fill('FFC7CE')
            cs(ws2, sr, ci, v, fill=f, align='left' if ci == 1 else 'center')
        sr += 1

    # --- overall pct range ---
    gap = sr + 2
    ws2.merge_cells(f'A{gap}:K{gap}')
    c = ws2.cell(row=gap, column=1,
                 value=f'OVERALL PERCENTAGE RANGE  (Class {class_name} - {sec_a_label} & {sec_b_label} Combined)')
    c.font      = Font(name='Arial', bold=True, size=10, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['rng_hdr']
    ws2.row_dimensions[gap].height = 20

    phr = gap + 1; pdr = gap + 2
    for ci, h in enumerate(['Range', 'No. of Students', '% of Total', 'Cumulative %'], 1):
        cs(ws2, phr, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)

    total_s = len(df); cum = 0.0
    for ri2, lb in enumerate(RANGE_LABELS):
        cnt   = sum(1 for _, r in df.iterrows() if classify_pct(r['Percentage']) == lb)
        po    = round(cnt / total_s * 100, 1) if total_s else 0
        cum  += po
        f     = FILLS['rng_row']
        if lb == 'Below 33%' and cnt > 0:
            f = hdr_fill('FFC7CE')
        for ci, v in enumerate([lb, cnt, f'{po}%', f'{round(cum, 1)}%'], 1):
            cs(ws2, pdr + ri2, ci, v, fill=f, align='left' if ci == 1 else 'center')

    tot_r = pdr + len(RANGE_LABELS)
    for ci, v in enumerate(['TOTAL', total_s, '100%', ''], 1):
        cs(ws2, tot_r, ci, v, bold=True, fill=FILLS['total_row'])

    # --- section-wise summary ---
    sg = tot_r + 2
    ws2.merge_cells(f'A{sg}:K{sg}')
    c = ws2.cell(row=sg, column=1, value='SECTION-WISE SUMMARY')
    c.font      = Font(name='Arial', bold=True, size=10, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['sec_hdr']
    ws2.row_dimensions[sg].height = 20

    for ci, h in enumerate(['Section', 'Students', 'Highest %', 'Lowest %',
                             'Average %', 'Pass (>=33)', 'Pass %', 'Fail (<33)', 'Fail %'], 1):
        cs(ws2, sg + 1, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)

    secs_list = [sec_a_label, sec_b_label, 'Both']
    for ri3, sec in enumerate(secs_list, 1):
        sdf  = df if sec == 'Both' else df[df['Section'] == sec]
        ns   = len(sdf)
        hi   = round(sdf['Percentage'].max(), 2) if ns else 0
        lo   = round(sdf['Percentage'].min(), 2) if ns else 0
        av   = round(sdf['Percentage'].mean(), 2) if ns else 0
        pn   = int((sdf['Percentage'] >= 33).sum())
        fn   = ns - pn
        f    = (FILLS['sec_a'] if sec == sec_a_label else
                FILLS['sec_b'] if sec == sec_b_label else FILLS['total_row'])
        vals = [sec, ns, hi, lo, av,
                pn, f'{round(pn/ns*100,1) if ns else 0}%',
                fn, f'{round(fn/ns*100,1) if ns else 0}%']
        for ci, v in enumerate(vals, 1):
            cs(ws2, sg + 1 + ri3, ci, v, bold=(sec == 'Both'), fill=f,
               align='left' if ci == 1 else 'center')

    # -- Sheet 3: Rank List ----------------------------------------------
    log("  Writing Rank List sheet ...")
    ws3 = wb.create_sheet('Rank List')
    ws3.sheet_view.showGridLines = False

    ws3.merge_cells('A1:G1')
    c = ws3.cell(row=1, column=1,
                 value=f'MERIT / RANK LIST  --  CLASS {class_name} ({sec_a_label} & {sec_b_label} COMBINED)')
    c.font      = Font(name='Arial', bold=True, size=12, color='FFFFFF')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.fill      = FILLS['title']
    ws3.row_dimensions[1].height = 24

    for ci, (h, w) in enumerate(
            zip(['Rank', 'Roll', 'Name', 'Section', 'Total', '%', 'Grade'],
                [7, 7, 28, 10, 9, 10, 8]), 1):
        cs(ws3, 2, ci, h, bold=True, fill=FILLS['col_hdr'], wrap=True)
        ws3.column_dimensions[get_column_letter(ci)].width = w

    df_r = df.sort_values('Rank').reset_index(drop=True)
    for ri4, row in df_r.iterrows():
        rr    = 3 + ri4
        grade = row['Grade']
        sf    = sec_fills.get(row['Section'], FILLS['sec_a'])
        f     = FILLS['top3'] if ri4 < 3 else sf
        for ci, v in enumerate([row['Rank'], row['Roll'], row['Name'],
                                 row['Section'], row['Total'], row['Percentage'], grade], 1):
            gf = hdr_fill(GRADE_CLR.get(grade, 'FFFFFF')) if ci == 7 else f
            c2 = cs(ws3, rr, ci, v, fill=gf, align='left' if ci == 3 else 'center',
                    bold=(ri4 < 3))
            if ci == 6:
                c2.number_format = '0.00'

    note_r = 3 + len(df_r) + 1
    ws3.merge_cells(f'A{note_r}:G{note_r}')
    c = ws3.cell(row=note_r, column=1,
                 value='* Green highlight = Top 3 students in combined merit list')
    c.font      = Font(name='Arial', italic=True, size=9)
    c.alignment = Alignment(horizontal='left')

    # -- Save ------------------------------------------------------------
    log(f"Saving to: {out_path}")
    wb.save(out_path)
    log("Done!")


# ----------------------------------------------
#  GUI APPLICATION
# ----------------------------------------------

class ResultAnalysisApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE}  {APP_VER}")
        self.resizable(False, False)
        self.configure(bg=BG)
        self._center_window(820, 640)
        self._build_ui()

    def _center_window(self, w, h):
        self.update_idletasks()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        x  = (sw - w) // 2
        y  = (sh - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    # -- UI BUILDER ----------------------------------------------------

    def _build_ui(self):
        self._build_header()
        body = tk.Frame(self, bg=BG, padx=20, pady=10)
        body.pack(fill='both', expand=True)
        self._build_school_row(body)
        self._build_file_card(body, 'A', 0)
        self._build_file_card(body, 'B', 1)
        self._build_output_row(body)
        self._build_generate_btn(body)
        self._build_log(body)
        self._build_footer()

    def _build_header(self):
        hdr = tk.Frame(self, bg=ACCENT, height=70)
        hdr.pack(fill='x')
        hdr.pack_propagate(False)
        tk.Label(hdr, text="JNV Result Analysis Generator",
                 font=("Segoe UI", 16, "bold"), bg=ACCENT, fg=WHITE).pack(side='left', padx=20)
        tk.Label(hdr, text="Combined Section A + B  |  VI-VIII Format",
                 font=("Segoe UI", 10), bg=ACCENT, fg='#BDD7EE').pack(side='left', padx=5)
        tk.Label(hdr, text=APP_VER, font=("Segoe UI", 9),
                 bg=ACCENT, fg='#8FAADC').pack(side='right', padx=16)

    def _build_school_row(self, parent):
        fr = tk.LabelFrame(parent, text=" School / Report Settings ",
                           font=FONT_BOLD, bg=BG, fg=ACCENT, bd=1, relief='groove')
        fr.pack(fill='x', pady=(8, 4))

        tk.Label(fr, text="School Name (optional):", font=FONT_MAIN, bg=BG).grid(
            row=0, column=0, padx=10, pady=6, sticky='w')
        self.school_var = tk.StringVar(value="Jawahar Navodaya Vidyalaya")
        tk.Entry(fr, textvariable=self.school_var, width=42, font=FONT_MAIN).grid(
            row=0, column=1, padx=6, pady=6, sticky='w')

        tk.Label(fr, text="Class:", font=FONT_MAIN, bg=BG).grid(
            row=1, column=0, padx=10, pady=6, sticky='w')
        self.class_var = tk.StringVar(value="VI")
        class_cb = ttk.Combobox(fr, textvariable=self.class_var, values=["VI", "VII", "VIII"], 
                                state="readonly", font=FONT_MAIN, width=10)
        class_cb.grid(row=1, column=1, padx=6, pady=6, sticky='w')
        class_cb.bind("<<ComboboxSelected>>", self._on_class_change)

        self.exclude_skills_var = tk.BooleanVar(value=True)
        exc_cb = tk.Checkbutton(fr, text="Calculate Total, % & Rank on 6 Main Subjects Only (Exclude Art/PE/Voc)",
                                variable=self.exclude_skills_var, font=FONT_MAIN, bg=BG)
        exc_cb.grid(row=2, column=0, columnspan=2, padx=10, pady=(0, 8), sticky='w')

    def _build_file_card(self, parent, which, idx):
        color   = '#E8F1FB' if which == 'A' else '#FFFBE6'
        bdr_clr = '#2E75B6' if which == 'A' else '#C55A11'

        fr = tk.LabelFrame(parent,
                           text=f"  Section {which} -- Input File  ",
                           font=FONT_BOLD, bg=color, fg=bdr_clr,
                           bd=2, relief='groove')
        fr.pack(fill='x', pady=4)

        # Section label entry
        tk.Label(fr, text="Section label:", font=FONT_MAIN, bg=color).grid(
            row=0, column=0, padx=10, pady=6, sticky='w')
        lbl_var = tk.StringVar(value=f"Section-{which}")
        tk.Entry(fr, textvariable=lbl_var, width=18, font=FONT_MAIN).grid(
            row=0, column=1, padx=4, pady=6, sticky='w')

        # File path
        tk.Label(fr, text="Excel file:", font=FONT_MAIN, bg=color).grid(
            row=0, column=2, padx=(20, 4), pady=6, sticky='w')
        path_var = tk.StringVar()
        path_ent = tk.Entry(fr, textvariable=path_var, width=44,
                            font=("Segoe UI", 9), state='readonly',
                            readonlybackground=WHITE)
        path_ent.grid(row=0, column=3, padx=4, pady=6, sticky='w')

        btn = tk.Button(fr, text="Browse...",
                        font=FONT_MAIN, bg=bdr_clr, fg=WHITE,
                        activebackground=ACCENT, activeforeground=WHITE,
                        relief='flat', padx=10, cursor='hand2',
                        command=lambda pv=path_var: self._browse(pv))
        btn.grid(row=0, column=4, padx=10, pady=6)

        # Status indicator
        status_lbl = tk.Label(fr, text="* No file selected",
                              font=FONT_SMALL, bg=color, fg='#888888')
        status_lbl.grid(row=1, column=1, columnspan=4, padx=10, sticky='w')

        path_var.trace_add('write',
            lambda *a, pv=path_var, sl=status_lbl, c=color: self._on_file_set(pv, sl, c))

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
        self.out_path = tk.StringVar(value="Class_VI_Result_Analysis.xlsx")
        tk.Entry(fr, textvariable=self.out_path, width=58,
                 font=("Segoe UI", 9), state='readonly',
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
            fr, text="*  Generate Combined Report",
            font=("Segoe UI", 12, "bold"),
            bg=BTN_GREEN, fg=WHITE,
            activebackground=BTN_HOVER, activeforeground=WHITE,
            relief='flat', padx=22, pady=8, cursor='hand2',
            command=self._on_generate)
        self.gen_btn.pack(side='left')

        self.open_btn = tk.Button(
            fr, text="? Open Report",
            font=FONT_MAIN,
            bg='#595959', fg=WHITE,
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
            bg='#1E1E2E', fg='#CDD6F4',
            insertbackground=WHITE, relief='flat',
            state='disabled', wrap='word')
        self.log_text.pack(fill='both', expand=True, padx=4, pady=4)

        sb = ttk.Scrollbar(self.log_text, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')

        # log tag colours
        self.log_text.tag_configure('ok',    foreground='#A6E3A1')
        self.log_text.tag_configure('error', foreground='#F38BA8')
        self.log_text.tag_configure('info',  foreground='#89B4FA')
        self.log_text.tag_configure('dim',   foreground='#6C7086')

    def _build_footer(self):
        ft = tk.Frame(self, bg='#D0D8E8', height=24)
        ft.pack(fill='x', side='bottom')
        ft.pack_propagate(False)
        tk.Label(ft, text="Overall = Term1x40% + Term2x60%  |  Grades: A1>=91 A2>=81 B1>=71 B2>=61 C1>=51 C2>=41 D>=33 E<33",
                 font=("Segoe UI", 8), bg='#D0D8E8', fg='#3A4A6B').pack(side='left', padx=10)

    # -- HELPERS ------------------------------------------------------

    def _browse(self, path_var):
        f = filedialog.askopenfilename(
            title="Select Primary Data Input Excel",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")])
        if f:
            path_var.set(f)

    def _browse_out(self):
        cls = getattr(self, 'class_var', None)
        fn = f"Class_{cls.get()}_Result_Analysis.xlsx" if cls else "Combined_Result_Analysis.xlsx"
        f = filedialog.asksaveasfilename(
            title="Save Report As",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile=fn)
        if f:
            self.out_path.set(f)

    def _on_class_change(self, event=None):
        cls = self.class_var.get()
        new_name = f"Class_{cls}_Result_Analysis.xlsx"
        current_path = self.out_path.get()
        if current_path:
            directory = os.path.dirname(current_path)
            if directory:
                self.out_path.set(os.path.join(directory, new_name).replace("\\", "/"))
            else:
                self.out_path.set(new_name)
        else:
            self.out_path.set(new_name)

    def _on_file_set(self, path_var, status_lbl, bg_color):
        p = path_var.get()
        if not p:
            status_lbl.config(text="* No file selected", fg='#888888')
            return
        if not os.path.isfile(p):
            status_lbl.config(text="? File not found", fg='#C00000')
            return
        fname = os.path.basename(p)
        status_lbl.config(text=f"v {fname}", fg='#217346')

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

    # -- VALIDATION ----------------------------------------------------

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
            messagebox.showerror("Missing Output", "Please choose a location to save the report.")
            return False
        # Quick sheet check
        for label, path in [(self.sec_a_label.get(), pa), (self.sec_b_label.get(), pb)]:
            try:
                xl = pd.ExcelFile(path)
                missing = [s for s in REQUIRED_SHEETS if s not in xl.sheet_names]
                if missing:
                    messagebox.showerror(
                        "Invalid File",
                        f"{label}: Missing required sheets:\n" + "\n".join(missing))
                    return False
            except Exception as e:
                messagebox.showerror("Read Error", f"Cannot open {label} file:\n{e}")
                return False
        return True

    # -- GENERATE -----------------------------------------------------

    def _on_generate(self):
        if not self._validate():
            return
        self.gen_btn.config(state='disabled')
        self.open_btn.config(state='disabled')
        self.progress.start(12)
        self.log_text.configure(state='normal')
        self.log_text.delete('1.0', 'end')
        self.log_text.configure(state='disabled')
        threading.Thread(target=self._run_generation, daemon=True).start()

    def _run_generation(self):
        try:
            la = self.sec_a_label.get().strip() or 'Sec-A'
            lb = self.sec_b_label.get().strip() or 'Sec-B'
            pa = self.sec_a_path.get()
            pb = self.sec_b_path.get()
            po = self.out_path.get()
            school = self.school_var.get().strip()
            exc_skills = self.exclude_skills_var.get()

            self._log(f"Loading {la} ...", 'info')
            rows_a = load_section(la, pa, exclude_skills=exc_skills, log_fn=lambda m: self._log(m, 'dim'))

            self._log(f"Loading {lb} ...", 'info')
            rows_b = load_section(lb, pb, exclude_skills=exc_skills, log_fn=lambda m: self._log(m, 'dim'))

            self._log("Combining data & calculating ranks ...", 'info')
            df = pd.DataFrame(rows_a + rows_b)

            df['Rank']  = df['Percentage'].rank(method='min', ascending=False).astype(int)
            df['Grade'] = df['Percentage'].apply(get_grade)

            # Sort: sec A first, then by Roll
            sec_order = {la: 0, lb: 1}
            df['_ord'] = df['Section'].map(sec_order)
            df = df.sort_values(['_ord', 'Roll']).reset_index(drop=True)
            df.drop(columns=['_ord'], inplace=True)

            cls_name = self.class_var.get()
            self._log(f"Writing Excel report ({len(df)} students) ...", 'info')
            write_excel(df, la, lb, po, school, class_name=cls_name, exclude_skills=exc_skills,
                        log_fn=lambda m: self._log(m, 'dim'))

            self._log(f"\nv  Report saved successfully!", 'ok')
            self._log(f"   {po}", 'ok')
            n_a = (df['Section'] == la).sum()
            n_b = (df['Section'] == lb).sum()
            self._log(f"\n   {la}: {n_a} students   |   {lb}: {n_b} students", 'info')
            top = df.sort_values('Rank').iloc[0]
            self._log(f"   Topper: {top['Name']} ({top['Section']}) -- {top['Percentage']}%", 'info')

            self.after(0, self._on_success)

        except Exception as e:
            import traceback
            self._log(f"\n?  Error: {e}", 'error')
            self._log(traceback.format_exc(), 'error')
            self.after(0, self._on_error)

    def _on_success(self):
        self.progress.stop()
        self.gen_btn.config(state='normal')
        self.open_btn.config(state='normal', bg=BTN_GREEN)
        messagebox.showinfo("Success",
                            "Combined result report generated successfully!\n\n"
                            "Click 'Open Report' to view it.")

    def _on_error(self):
        self.progress.stop()
        self.gen_btn.config(state='normal')


# ----------------------------------------------
#  ENTRY POINT
# ----------------------------------------------

if __name__ == '__main__':
    app = ResultAnalysisApp()
    app.mainloop()
