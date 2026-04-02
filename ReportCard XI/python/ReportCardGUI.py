"""

ReportCardGUI.py  �"  JNV Report Card Generator GUI (improved)



Improvements over original:

  � Per-student progress bar during generation

  � "Open in Browser" button that launches index.html after generation

  � --dry-run button that validates data without writing HTML

  � Threads never block the UI

  � Minor clean-ups (removed unused 'random' import, etc.)

"""



import tkinter as tk

from tkinter import ttk, messagebox, scrolledtext, filedialog

import pandas as pd

from openpyxl import load_workbook

from openpyxl.styles import Protection, PatternFill, Font, Alignment, Border, Side

from openpyxl.comments import Comment

from openpyxl.formatting.rule import FormulaRule, CellIsRule

from openpyxl.utils import get_column_letter

from openpyxl.worksheet.datavalidation import DataValidation

from openpyxl.workbook.protection import WorkbookProtection

from pathlib import Path

import os

import sys

import threading

import subprocess

import shutil

import webbrowser

import gc

import random   # kept for sample data generation

import logging

from datetime import datetime

# -- Shared file logger (optional: graceful fallback if shared/ unavailable) ---

_file_logger = None

try:

    _shared_root = Path(__file__).resolve().parents[2]

    if str(_shared_root) not in sys.path:

        sys.path.insert(0, str(_shared_root))

    from shared.logger import get_logger as _get_logger

    _file_logger = _get_logger('XI', Path(__file__).resolve().parents[1])

except Exception as _le:

    logging.getLogger('reportcard.XI').debug(f"Shared logger unavailable: {_le}")



# �"��"��"� Configuration �"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"�

if getattr(sys, 'frozen', False):

    SCRIPT_DIR = Path(__file__).resolve().parent

    BASE_DIR   = Path(sys.executable).parent

else:

    SCRIPT_DIR = Path(__file__).resolve().parent

    BASE_DIR   = SCRIPT_DIR.parent if SCRIPT_DIR.name in ('src', 'python') else SCRIPT_DIR



FILENAME          = BASE_DIR / 'primary_data_input.xlsx'

OUTPUT_DIR        = BASE_DIR / 'output_reports'

PHOTOS_DIR        = BASE_DIR / 'photos'

COMPLETE_DATA_FILE = SCRIPT_DIR / 'complete_data.xlsx'



TOTAL_ROWS    = 40

SAMPLE_COUNT  = 5



SHEET_CONFIG = {

    'Marks in PWT-1':        {'type': 'numeric', 'max': 40,  'desc': '0-40 marks',  'cols': []},

    'Marks in PWT-2':        {'type': 'numeric', 'max': 40,  'desc': '0-40 marks',  'cols': []},

    'Marks in PWT-3':        {'type': 'numeric', 'max': 40,  'desc': '0-40 marks',  'cols': []},

    'Marks in PWT-4':        {'type': 'numeric', 'max': 40,  'desc': '0-40 marks',  'cols': []},

    'T1 Practical-IA Marks': {'type': 'numeric', 'max': 100, 'desc': '0 to (100-Theory Max)', 'cols': []},

    'T2 Practical-IA Marks': {'type': 'numeric', 'max': 100, 'desc': '0 to (100-Theory Max)', 'cols': []},

    'Half Yearly Exam':      {'type': 'numeric', 'max': 80,  'desc': '0-Theory Max', 'cols': []},

    'Annual Exam':           {'type': 'numeric', 'max': 80,  'desc': '0-Theory Max', 'cols': []},

    'Co-Scholastic': {'type': 'list', 'values': '"A,B,C,D,E"',

                      'desc': 'Grade A-E', 'cols': ['SEWA T1','SEWA T2','Phy Ed T1','Phy Ed T2']},

    'Discipline':    {'type': 'list', 'values': '"A,B,C"',

                      'desc': 'Grade A, B, or C', 'cols': ['Discipline T1','Discipline T2']},

    'Bagless Days':  {'type': 'list', 'values': '"YES,NO"',

                      'desc': 'YES or NO', 'cols': ['During Vacation','During School']},

    'Attendance':    {'type': 'numeric', 'max': 300, 'desc': '0-300 days',

                      'cols': ['Term 1 Present','Term 1 Total','Term 2 Present','Term 2 Total']},

    'Achievements':  {'type': 'text', 'desc': 'Text entry', 'cols': ['Achievement or Remarks']},

    'General Studies':{'type': 'list', 'values': '"A1,A2,B1,B2,C1,C2,D1,D2"',

                       'desc': 'Grade A1-D2', 'cols': ['Grade T1','Grade T2']},

}



SAMPLE_STUDENTS = [

    {'Roll':1,'Name':'Aarav Sharma','FatherName':'Rajesh Sharma','MotherName':'Suman Sharma','DOB':'12.04.2013','AparId':'111222333444'},

    {'Roll':2,'Name':'Vivaan Gupta','FatherName':'Amit Gupta','MotherName':'Priya Gupta','DOB':'05.08.2013','AparId':'555666777888'},

    {'Roll':3,'Name':'Diya Patel','FatherName':'Suresh Patel','MotherName':'Anita Patel','DOB':'22.11.2013','AparId':'999000111222'},

    {'Roll':4,'Name':'Ishaan Verma','FatherName':'Vikram Verma','MotherName':'Neha Verma','DOB':'15.01.2013','AparId':'333444555666'},

    {'Roll':5,'Name':'Ananya Singh','FatherName':'Rakesh Singh','MotherName':'Kavita Singh','DOB':'30.06.2013','AparId':'777888999000'},

]



SCHOOL_DATA = [{

    'SchoolName': 'PM Shri Jawahar Navodaya Vidyalaya',

    'Address':    'Tarikhet, Almora, Uttarakhand - 263663',

    'Affiliation':'CBSE Affiliation No. 3540004',

    'Contact':    '05966-297230 | jnvalmora123@gmail.com',

    'Session':    '2025-26',

    'Class':      'XI',

    'Section':    'SC',

    'ReportDate': '31-03-2026',

}]



BTN_FONT = ("Segoe UI", 10, "bold")

BTN_FONT_PRIMARY = ("Segoe UI", 12, "bold")

BTN_REPORT_FONT = ("Segoe UI", 12, "bold")

BTN_HEIGHT = 2

BTN_REPORT_HEIGHT = 2

BTN_STATUS_WIDTH = 18

BTN_ACTION_WIDTH = 20

BTN_TEMPLATE_WIDTH = 22

BTN_OUTPUT_WIDTH = 22

BTN_OUTPUT_WIDE_WIDTH = 26

BTN_REPORT_WIDTH = 56



HEADER_TITLE = "\U0001F4DA Report Card Generator XI"

OPEN_EXCEL_LABEL = "\U0001F4C2 Open Excel File"

UPLOAD_PHOTOS_LABEL = "\U0001F4F7 Upload Photos"

UPDATE_FIELDS_LABEL = "\u21BB Update Subject Fields"

REFRESH_PREVIEW_LABEL = "\u21BB Refresh Preview"

UPDATE_ALL_LABEL = "\U0001F4BE Update All Subjects"

IMPORT_EXCEL_LABEL = "\U0001F4E5 Import Excel File"

GENERATE_TEMPLATE_LABEL = "\u2B07 Generate Template"

TEMPLATE_EXISTS_LABEL = "\u2B07 Template Exists"

GENERATE_REPORTS_LABEL = "\u25B6  GENERATE REPORT CARDS"

VALIDATE_ONLY_LABEL = "\U0001F50D Validate Data Only"

OPEN_OUTPUT_LABEL = "\U0001F4C2  Open Output Folder"

OPEN_BROWSER_LABEL = "\U0001F310  Open Dashboard in Browser"

ALL_STUDENTS_LABEL = "\U0001F4C4  All Students Report"

OPEN_STUDENT_LABEL = "\U0001F464  Open a Student Report"

OPTED_MARK = "\u2713"

NOT_OPTED_MARK = "\u2717"

LEGACY_OPTED_MARKS = {OPTED_MARK, "✔", "✓", "✔"}

LEGACY_NOT_OPTED_MARKS = {NOT_OPTED_MARK, "✘", "✗", "✘"}





# �"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"�



class PrimaryDataGenerator:

    def __init__(self, root):

        self.root = root

        self.root.title("Report Card Generator XI")

        self.root.geometry("950x850")

        self.root.minsize(900, 750)



        self.total_subjects      = tk.IntVar(value=7)

        self.total_students      = tk.IntVar(value=40)

        self.subject_names       = []

        self.subject_max_marks   = []

        self.subject_col_width   = 12

        self.status_text         = tk.StringVar(value="Ready")

        self.file_exists         = False

        self.original_subject_count = 0



        # Backup directory (for Reset Template feature)

        self.backup_dir = BASE_DIR / 'backups'

        self.backup_dir.mkdir(parents=True, exist_ok=True)



        # Progress tracking

        self._progress_var   = tk.DoubleVar(value=0)

        self._progress_label = tk.StringVar(value="")

        self.excl_skill      = tk.BooleanVar(value=True)
        self._roll_mode      = tk.StringVar(value='all')



        self.setup_ui()

        self.check_existing_file()



        if self.file_exists and self.subject_max_marks:

            self.update_subject_fields()

            self.refresh_preview()



        self.update_ui_state()

        self.update_report_button_state()

        self.update_output_button_state()



    # �"��"� Scrollable UI shell �"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"�



    def setup_ui(self):

        main_container = tk.Frame(self.root)

        main_container.pack(fill=tk.BOTH, expand=True)



        self.canvas        = tk.Canvas(main_container, bg="#f0f0f0", highlightthickness=0)

        self.scrollbar     = ttk.Scrollbar(main_container, orient="vertical", command=self.canvas.yview)

        self.scrollable_frame = tk.Frame(self.canvas, bg="#f0f0f0")



        self.scrollable_frame.bind(

            "<Configure>",

            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all"))

        )

        self._canvas_window = self.canvas.create_window(

            (0, 0), window=self.scrollable_frame, anchor="nw"

        )

        self.canvas.bind("<Configure>", self._resize_scroll_frame)

        self.canvas.configure(yscrollcommand=self.scrollbar.set)



        self.scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)



        self._create_widgets(self.scrollable_frame)



    def _on_mousewheel(self, event):

        self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")



    def _resize_scroll_frame(self, event):

        """Keep the scrollable content as wide as the canvas viewport."""

        self.canvas.itemconfig(self._canvas_window, width=event.width)



    def _normalize_choice_mark(self, value):

        if value is None:

            return value



        text = str(value).strip()

        if text in LEGACY_OPTED_MARKS:

            return OPTED_MARK

        if text in LEGACY_NOT_OPTED_MARKS:

            return NOT_OPTED_MARK

        return value



    # �"��"� Widget construction �"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"�



    def _create_widgets(self, parent):

        # Header

        header_frame = tk.Frame(parent, bg="#003366", height=80)

        header_frame.pack(fill=tk.X, pady=0)

        header_frame.pack_propagate(False)

        tk.Label(header_frame, text=HEADER_TITLE,

                 font=("Segoe UI", 20, "bold"), bg="#003366", fg="white").pack(pady=20)



        # File Status

        self.status_frame = tk.LabelFrame(parent, text="File Status",

                                          font=("Segoe UI", 10, "bold"),

                                          padx=15, pady=10, bg="#f0f0f0")

        self.status_frame.pack(fill=tk.X, padx=20, pady=(10, 5))



        self.file_status_label = tk.Label(self.status_frame, text="",

                                          font=("Segoe UI", 10),

                                          bg="#f0f0f0", fg="#003366")

        self.file_status_label.pack(side=tk.LEFT, fill=tk.X, expand=True)



        self.btn_open_excel = tk.Button(self.status_frame, text=OPEN_EXCEL_LABEL,

                                        command=self.open_excel_file,

                                        bg="#2196F3", fg="white",

                                        font=BTN_FONT, width=BTN_STATUS_WIDTH,

                                        height=BTN_HEIGHT)

        self.btn_open_excel.pack(side=tk.RIGHT, padx=5)



        self.btn_upload_photos = tk.Button(

            self.status_frame, text=UPLOAD_PHOTOS_LABEL,

            command=self.upload_photos,

            bg="#E91E63", fg="white",

            font=BTN_FONT, width=BTN_STATUS_WIDTH,

            height=BTN_HEIGHT)

        self.btn_upload_photos.pack(side=tk.RIGHT, padx=5)



        self.btn_import_excel = tk.Button(

            self.status_frame, text=IMPORT_EXCEL_LABEL,

            command=self.import_excel_file,

            bg="#00897B", fg="white",

            font=BTN_FONT, width=BTN_STATUS_WIDTH,

            height=BTN_HEIGHT)

        self.btn_import_excel.pack(side=tk.RIGHT, padx=5)



        # Main frame

        main_frame = tk.Frame(parent, padx=20, pady=10, bg="#f0f0f0")

        main_frame.pack(fill=tk.BOTH, expand=True)



        # Step 1

        count_frame = tk.LabelFrame(main_frame, text="Step 1: Configure Subjects",

                                    font=("Segoe UI", 10, "bold"), padx=15, pady=10, bg="#f0f0f0")

        count_frame.pack(fill=tk.X, pady=(0, 15))



        tk.Label(count_frame, text="Total Number of Subjects:",

                 font=("Segoe UI", 10), bg="#f0f0f0").pack(side=tk.LEFT, padx=(0, 10))



        self.spin_subjects = tk.Spinbox(count_frame, from_=1, to=20,

                                        textvariable=self.total_subjects,

                                        width=5, font=("Segoe UI", 10))

        self.spin_subjects.pack(side=tk.LEFT, padx=(0, 10))



        tk.Button(count_frame, text=UPDATE_FIELDS_LABEL,

                  command=self.update_subject_fields,

                  bg="#2196F3", fg="white",

                  font=BTN_FONT, width=BTN_ACTION_WIDTH,

                  height=BTN_HEIGHT).pack(side=tk.LEFT, padx=5)



        # Step 2

        self.subjects_frame = tk.LabelFrame(

            main_frame, text="Step 2: Enter Subject Names and Maximum Marks",

            font=("Segoe UI", 10, "bold"), padx=15, pady=10, bg="#f0f0f0")

        self.subjects_frame.pack(fill=tk.X, pady=(0, 15))



        self.subject_entries_frame = tk.Frame(self.subjects_frame, bg="#f0f0f0")

        self.subject_entries_frame.pack(fill=tk.X)



        # Step 3

        action_frame = tk.LabelFrame(main_frame, text="Step 3: Preview & Generate Template",

                                     font=("Segoe UI", 10, "bold"), padx=15, pady=10, bg="#f0f0f0")

        action_frame.pack(fill=tk.X, pady=(0, 15))



        self.preview_text = tk.Text(action_frame, height=6, width=85,

                                    font=("Consolas", 9), wrap=tk.WORD)

        self.preview_text.pack(fill=tk.X, pady=5)



        btn_frame = tk.Frame(action_frame, bg="#f0f0f0")

        btn_frame.pack(fill=tk.X, pady=5)



        tk.Button(btn_frame, text=REFRESH_PREVIEW_LABEL,

                  command=self.refresh_preview,

                  bg="#FF9800", fg="white",

                  font=BTN_FONT, width=BTN_TEMPLATE_WIDTH,

                  height=BTN_HEIGHT).pack(side=tk.LEFT, padx=(0, 10))



        self.btn_update_all = tk.Button(btn_frame, text=UPDATE_ALL_LABEL,

                                        command=self.update_all_subjects,

                                        bg="#9C27B0", fg="white",

                                        font=BTN_FONT, width=BTN_TEMPLATE_WIDTH,

                                        height=BTN_HEIGHT)

        self.btn_update_all.pack(side=tk.LEFT, padx=(0, 10))



        self.btn_generate = tk.Button(btn_frame, text=GENERATE_TEMPLATE_LABEL,

                                      command=self.generate_template,

                                      bg="#4CAF50", fg="white",

                                      font=BTN_FONT, width=BTN_TEMPLATE_WIDTH,

                                      height=BTN_HEIGHT)

        self.btn_generate.pack(side=tk.LEFT, padx=5)



        # Total Students field

        tk.Label(btn_frame, text="Total Students:",

                 font=("Segoe UI", 9), bg="#f0f0f0").pack(side=tk.LEFT, padx=(18, 4))

        tk.Spinbox(btn_frame, from_=10, to=500, textvariable=self.total_students,

                   width=5, font=("Segoe UI", 10)).pack(side=tk.LEFT, padx=(0, 6))

        self.btn_update_students = tk.Button(

            btn_frame, text="👥 Update Total Students",

            command=self.update_total_students,

            bg="#607D8B", fg="white",

            font=BTN_FONT, width=BTN_TEMPLATE_WIDTH, height=BTN_HEIGHT)

        self.btn_update_students.pack(side=tk.LEFT, padx=(0, 10))



        self.btn_rebuild_banding = tk.Button(btn_frame, text="🔁 Rebuild Banded Rows",

                                             command=self.rebuild_banded_rows,

                                             bg="#FF5722", fg="white",

                                             font=BTN_FONT, width=BTN_TEMPLATE_WIDTH,

                                             height=BTN_HEIGHT)

        self.btn_rebuild_banding.pack(side=tk.LEFT, padx=(10, 0))



        # Reset / backup row (shown only when template exists)

        self.backup_frame = tk.Frame(action_frame, bg="#f0f0f0")

        self.btn_reset_template = tk.Button(

            self.backup_frame, text="⚠  Reset Template (Backup First)",

            command=self.reset_template_with_backup,

            bg="#FF9800", fg="white", font=BTN_FONT,

            padx=15, pady=5)

        self.btn_reset_template.pack(side=tk.LEFT, padx=5)

        tk.Label(self.backup_frame,

                 text="Creates a backup of your data then makes a fresh template. Use only to start over!",

                 font=("Segoe UI", 9), fg="#666666", bg="#f0f0f0",

                 wraplength=500).pack(side=tk.LEFT, padx=10)



        tk.Label(action_frame, textvariable=self.status_text,

                 font=("Segoe UI", 9, "italic"), fg="#003366", bg="#f0f0f0").pack(pady=(5, 0))



        # Step 3.5 � IA Auto-Fill

        ia_frame = tk.LabelFrame(

            main_frame, text="Step 3.5: Auto-Fill Practical / IA Marks",

            font=("Segoe UI", 10, "bold"), padx=15, pady=12, bg="#f0f0f0", fg="#1565C0")

        ia_frame.pack(fill=tk.X, pady=(0, 15))



        tk.Label(ia_frame,

                 text=(

                     "Fills empty IA cells based on the student's theory performance in that term.\n"

                     "Range: min = max_IA - max_IA/6  ->  max_IA  "

                     "(e.g. 30-mark: 25-30  |  20-mark: 17-20).  "

                     "Pre-filled cells are never overwritten."

                 ),

                 font=("Segoe UI", 9), fg="#555", bg="#f0f0f0",

                 wraplength=900, justify=tk.LEFT).pack(anchor=tk.W, pady=(0, 8))



        ia_btn_row = tk.Frame(ia_frame, bg="#f0f0f0")

        ia_btn_row.pack(fill=tk.X)



        self.btn_ia_t1 = tk.Button(

            ia_btn_row, text="\U0001F3AF Auto IA \u2014 Term 1",

            command=lambda: self.auto_fill_ia(1),

            bg="#1565C0", fg="white",

            font=BTN_FONT, width=BTN_TEMPLATE_WIDTH, height=BTN_HEIGHT)

        self.btn_ia_t1.pack(side=tk.LEFT, padx=(0, 12))



        self.btn_ia_t2 = tk.Button(

            ia_btn_row, text="\U0001F3AF Auto IA \u2014 Term 2",

            command=lambda: self.auto_fill_ia(2),

            bg="#283593", fg="white",

            font=BTN_FONT, width=BTN_TEMPLATE_WIDTH, height=BTN_HEIGHT)

        self.btn_ia_t2.pack(side=tk.LEFT)



        tk.Label(ia_btn_row,

                 text="Term 1 uses Half Yearly Exam  |  Term 2 uses Annual Exam",

                 font=("Segoe UI", 9, "italic"), fg="#888", bg="#f0f0f0").pack(

                     side=tk.LEFT, padx=15)



        # Auto Grades row

        grades_btn_row = tk.Frame(ia_frame, bg="#f0f0f0")

        grades_btn_row.pack(fill=tk.X, pady=(8, 0))



        self.btn_auto_grades = tk.Button(

            grades_btn_row, text="\U0001F4CA Auto Grades \u2014 Co-Sch / Discipline / Gen Studies",

            command=self.auto_fill_grades,

            bg="#2E7D32", fg="white",

            font=BTN_FONT, width=BTN_TEMPLATE_WIDTH * 2 + 3, height=BTN_HEIGHT)

        self.btn_auto_grades.pack(side=tk.LEFT, padx=(0, 12))



        tk.Label(grades_btn_row,

                 text="T1 uses Half Yearly Exam  |  T2 uses Annual Exam  |  Skips pre-filled cells",

                 font=("Segoe UI", 9, "italic"), fg="#888", bg="#f0f0f0").pack(

                     side=tk.LEFT, padx=5)



        # Step 4 � Report generation

        report_frame = tk.LabelFrame(main_frame, text="Step 4: Report Card Generation",

                                     font=("Segoe UI", 11, "bold"),

                                     padx=15, pady=15, bg="#f0f0f0", fg="#673AB7")

        report_frame.pack(fill=tk.X, pady=(0, 15))



        # Progress bar (hidden initially)

        self._progress_frame = tk.Frame(report_frame, bg="#f0f0f0")

        self._progress_frame.pack(fill=tk.X, pady=(0, 8))



        self._progress_bar = ttk.Progressbar(

            self._progress_frame, variable=self._progress_var,

            maximum=100, mode='determinate', length=700)

        self._progress_bar.pack(side=tk.LEFT, padx=(0, 10))



        self._progress_lbl = tk.Label(

            self._progress_frame, textvariable=self._progress_label,

            font=("Segoe UI", 9), bg="#f0f0f0", fg="#555", width=25, anchor=tk.W)

        self._progress_lbl.pack(side=tk.LEFT)

        self._progress_frame.pack_forget()   # hidden until generation starts



        # Generate button row

        gen_btn_row = tk.Frame(report_frame, bg="#f0f0f0")

        gen_btn_row.pack(fill=tk.X, pady=(0, 6))



        self.btn_report_cards = tk.Button(

            gen_btn_row, text=GENERATE_REPORTS_LABEL,

            command=self.generate_full_report_card,

            bg="#673AB7", fg="white",

            font=BTN_REPORT_FONT, height=BTN_REPORT_HEIGHT,

            width=BTN_REPORT_WIDTH, state=tk.NORMAL)

        self.btn_report_cards.pack(side=tk.LEFT, padx=(0, 10))



        self.btn_dry_run = tk.Button(

            gen_btn_row, text=VALIDATE_ONLY_LABEL,

            command=self.run_dry_run,

            bg="#607D8B", fg="white",

            font=BTN_FONT, height=BTN_HEIGHT,

            width=BTN_TEMPLATE_WIDTH)

        self.btn_dry_run.pack(side=tk.LEFT)

        # -- Exclude Skill/Optional Subject checkbox ---------------------------
        excl_row = tk.Frame(gen_btn_row, bg="#f0f0f0")
        excl_row.pack(side=tk.LEFT, padx=(20, 0))
        self.chk_excl_skill = tk.Checkbutton(
            excl_row, variable=self.excl_skill,
            command=self._on_excl_skill_toggle,
            bg="#f0f0f0", activebackground="#f0f0f0",
            font=("Segoe UI", 10, "bold"), fg="#673AB7")
        self.chk_excl_skill.pack(side=tk.LEFT)
        self.lbl_excl_skill = tk.Label(
            excl_row,
            text="Exclude Skill / Optional Subject",
            font=("Segoe UI", 10), bg="#f0f0f0", fg="#673AB7")
        self.lbl_excl_skill.pack(side=tk.LEFT, padx=(4, 0))



        # -- Selected Students section ----------------------------------------
        sel_container = tk.Frame(report_frame, bg="#f0f0f0")
        sel_container.pack(fill=tk.X, pady=(4, 0))

        mode_row_xi = tk.Frame(sel_container, bg="#f0f0f0")
        mode_row_xi.pack(anchor=tk.W)
        tk.Label(mode_row_xi, text="Generate for:",
                 font=("Segoe UI", 10, "bold"), bg="#f0f0f0", fg="#673AB7"
                 ).pack(side=tk.LEFT, padx=(0, 8))
        tk.Radiobutton(mode_row_xi, text="All Students", variable=self._roll_mode,
                       value='all', command=self._on_roll_mode_change,
                       bg="#f0f0f0", fg="#673AB7",
                       font=("Segoe UI", 10)).pack(side=tk.LEFT)
        tk.Radiobutton(mode_row_xi, text="Selected Students", variable=self._roll_mode,
                       value='selected', command=self._on_roll_mode_change,
                       bg="#f0f0f0", fg="#673AB7",
                       font=("Segoe UI", 10)).pack(side=tk.LEFT, padx=(8, 0))

        self._sel_frame = tk.Frame(sel_container, bg="#f0f0f0")
        tk.Label(self._sel_frame,
                 text="Enter Roll Numbers (space-separated)  or use the Excel template below:",
                 font=("Segoe UI", 9), bg="#f0f0f0", fg="#607D8B"
                 ).pack(anchor=tk.W)
        entry_row_xi = tk.Frame(self._sel_frame, bg="#f0f0f0")
        entry_row_xi.pack(fill=tk.X)
        self._roll_entry = tk.Entry(entry_row_xi, font=("Segoe UI", 10))
        self._roll_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        tk.Button(entry_row_xi, text="📋 Sample Template",
                  command=self._download_roll_template,
                  font=("Segoe UI", 9), bg="#607D8B", fg="white"
                  ).pack(side=tk.LEFT, padx=(6, 0))
        tk.Button(entry_row_xi, text="📂 Upload Excel",
                  command=self._load_rolls_from_excel,
                  font=("Segoe UI", 9), bg="#673AB7", fg="white"
                  ).pack(side=tk.LEFT, padx=(4, 0))
        # _sel_frame starts hidden (All Students mode)

        self.report_status_label = tk.Label(

            report_frame,

            text="Complete data file not found. Generate template and complete data first.",

            font=("Segoe UI", 9, "italic"), bg="#f0f0f0", fg="#FF5722")

        self.report_status_label.pack(pady=(0, 10))



        secondary_btn_frame = tk.Frame(report_frame, bg="#f0f0f0")

        secondary_btn_frame.pack(fill=tk.X)



        self.btn_output_folder = tk.Button(

            secondary_btn_frame, text=OPEN_OUTPUT_LABEL,

            command=self.open_output_folder,

            bg="#ff9800", fg="white",

            font=BTN_FONT, height=BTN_HEIGHT,

            width=BTN_OUTPUT_WIDTH, state=tk.DISABLED)

        self.btn_output_folder.pack(side=tk.LEFT, padx=(0, 8))



        self.btn_open_browser = tk.Button(

            secondary_btn_frame, text=OPEN_BROWSER_LABEL,

            command=self.open_in_browser,

            bg="#2196F3", fg="white",

            font=BTN_FONT, height=BTN_HEIGHT,

            width=BTN_OUTPUT_WIDE_WIDTH, state=tk.DISABLED)

        self.btn_open_browser.pack(side=tk.LEFT, padx=(0, 8))



        self.btn_open_combined = tk.Button(

            secondary_btn_frame, text=ALL_STUDENTS_LABEL,

            command=self.open_combined_in_browser,

            bg="#9C27B0", fg="white",

            font=BTN_FONT, height=BTN_HEIGHT,

            width=BTN_ACTION_WIDTH, state=tk.DISABLED)

        self.btn_open_combined.pack(side=tk.LEFT, padx=(0, 8))



        self.btn_open_last = tk.Button(

            secondary_btn_frame, text=OPEN_STUDENT_LABEL,

            command=self.open_student_picker,

            bg="#00796b", fg="white",

            font=BTN_FONT, height=BTN_HEIGHT,

            width=BTN_OUTPUT_WIDTH, state=tk.DISABLED)

        self.btn_open_last.pack(side=tk.LEFT, padx=(0, 8))



        self.btn_view_logs = tk.Button(

            secondary_btn_frame, text="\U0001F4CB  View Logs",

            command=self.open_log_file,

            bg="#455A64", fg="white",

            font=BTN_FONT, height=BTN_HEIGHT,

            width=BTN_STATUS_WIDTH)

        self.btn_view_logs.pack(side=tk.LEFT)



        # Log

        log_frame = tk.LabelFrame(main_frame, text="Activity Log",

                                  font=("Segoe UI", 10, "bold"), padx=15, pady=10, bg="#f0f0f0")

        log_frame.pack(fill=tk.BOTH, expand=True)



        self.log_text = scrolledtext.ScrolledText(log_frame, height=10,

                                                  font=("Consolas", 9), wrap=tk.WORD)

        self.log_text.pack(fill=tk.BOTH, expand=True)



        # Footer

        footer = tk.Frame(parent, bg="#f0f0f0", height=30)

        footer.pack(fill=tk.X, side=tk.BOTTOM)

        tk.Label(footer, text="JNV Report Card System XI v5.0 - Improved",

                 bg="#f0f0f0", font=("Segoe UI", 8)).pack(pady=5)



        self.update_subject_fields()



    # �"��"� Progress helpers (thread-safe) �"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"�



    def _show_progress(self, value: float, label: str = ""):

        def _update():

            self._progress_frame.pack(fill=tk.X, pady=(0, 8))

            self._progress_var.set(value)

            self._progress_label.set(label)

        self.root.after(0, _update)



    def _hide_progress(self):

        def _update():

            self._progress_frame.pack_forget()

            self._progress_var.set(0)

        self.root.after(0, _update)



    # �"��"� Report generation �"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"�



    def _on_excl_skill_toggle(self):
        pass  # label update handled by checkbox text

    def _on_roll_mode_change(self):
        if self._roll_mode.get() == 'selected':
            self._sel_frame.pack(fill=tk.X, pady=(4, 0))
        else:
            self._sel_frame.pack_forget()

    def _get_roll_filter(self):
        """Return a set of int roll numbers, or None for all students."""
        if self._roll_mode.get() != 'selected':
            return None
        text = self._roll_entry.get().strip()
        if not text:
            return None
        rolls = set()
        for token in text.split():
            try:
                rolls.add(int(token))
            except ValueError:
                pass
        return rolls if rolls else None

    def _load_rolls_from_excel(self):
        """Load roll numbers from an Excel file (plain list or template with Generate column)."""
        from tkinter import filedialog, messagebox
        filepath = filedialog.askopenfilename(
            title="Select Excel file with Roll Numbers",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if not filepath:
            return
        try:
            df = pd.read_excel(filepath, keep_default_na=False)
            df.columns = [str(c).strip() for c in df.columns]
            gen_col = next((c for c in df.columns
                            if c.lower() in ('generate', 'generate?', 'gen')), None)
            roll_col = next((c for c in df.columns
                             if c.lower() in ('roll', 'roll no', 'roll number', 'rollno')), None)
            if roll_col is None:
                roll_col = df.columns[0]
            if gen_col:
                df = df[df[gen_col].astype(str).str.strip().str.lower() == 'yes']
            rolls = []
            for val in df[roll_col].dropna():
                try:
                    rolls.append(str(int(float(val))))
                except (ValueError, TypeError):
                    pass
            self._roll_entry.delete(0, tk.END)
            self._roll_entry.insert(0, ' '.join(rolls))
            if gen_col:
                self.log(f"Template loaded: {len(rolls)} student(s) marked 'Yes'.")
        except Exception as e:
            from tkinter import messagebox
            messagebox.showerror("Error", f"Failed to load Excel file:\n{e}")

    def _download_roll_template(self):
        """Generate a selection template Excel pre-filled with Roll & Name from primary data."""
        from tkinter import filedialog, messagebox
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.worksheet.datavalidation import DataValidation

        if not FILENAME.exists():
            messagebox.showwarning("Warning", "Primary data file not found. Import or create it first.")
            return
        try:
            df_stu = pd.read_excel(FILENAME, sheet_name='STUDENT INFO', keep_default_na=False)
            df_stu.columns = df_stu.columns.str.strip()
            if 'Student Name' in df_stu.columns and 'Name' not in df_stu.columns:
                df_stu.rename(columns={'Student Name': 'Name'}, inplace=True)
            df_stu = df_stu[df_stu['Name'].astype(str).str.strip() != '']
            df_stu = df_stu[df_stu['Roll'].notna()]
            df_stu['Roll'] = pd.to_numeric(df_stu['Roll'], errors='coerce')
            df_stu = df_stu.dropna(subset=['Roll']).sort_values('Roll')
        except Exception as e:
            messagebox.showerror("Error", f"Could not read STUDENT INFO:\n{e}")
            return

        save_path = filedialog.asksaveasfilename(
            title="Save Roll Selection Template",
            defaultextension=".xlsx",
            initialfile="roll_selection_template.xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if not save_path:
            return

        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Roll Selection"

            headers = ['Roll', 'Name', 'Generate']
            header_fill = PatternFill("solid", fgColor="1F3864")
            header_font = Font(bold=True, color="FFFFFF", size=11)
            for col, hdr in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=hdr)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center')

            dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=False)
            dv.sqref = f"C2:C{len(df_stu) + 1}"
            ws.add_data_validation(dv)

            alt_fill = PatternFill("solid", fgColor="EEF2FF")
            for i, (_, row) in enumerate(df_stu.iterrows(), start=2):
                ws.cell(row=i, column=1, value=int(row['Roll'])).alignment = Alignment(horizontal='center')
                ws.cell(row=i, column=2, value=str(row['Name']))
                gen_cell = ws.cell(row=i, column=3, value='Yes')
                gen_cell.alignment = Alignment(horizontal='center')
                if i % 2 == 0:
                    for col in range(1, 4):
                        ws.cell(row=i, column=col).fill = alt_fill

            ws.column_dimensions['A'].width = 10
            ws.column_dimensions['B'].width = 30
            ws.column_dimensions['C'].width = 14
            ws.freeze_panes = "A2"

            wb.save(save_path)
            messagebox.showinfo("Template Saved",
                                f"Template saved with {len(df_stu)} students.\n\n"
                                "Set 'Generate' to 'No' for students to skip,\n"
                                "then use '📂 Upload Excel' to load your selection.")
            try:
                import subprocess
                subprocess.Popen(['start', '', save_path], shell=True)
            except Exception:
                pass
        except Exception as e:
            messagebox.showerror("Error", f"Failed to create template:\n{e}")

    def generate_full_report_card(self):

        thread = threading.Thread(target=self._generate_report_card_process,

                                  args=(False,), daemon=True)

        thread.start()



    def run_dry_run(self):

        thread = threading.Thread(target=self._generate_report_card_process,

                                  args=(True,), daemon=True)

        thread.start()



    def _generate_report_card_process(self, dry_run: bool = False):

        mode_label = "DRY-RUN (validate only)" if dry_run else "FULL GENERATION"

        try:

            self.root.after(0, lambda: self.btn_report_cards.config(

                state=tk.DISABLED, text="Processing..."))

            self.root.after(0, lambda: self.btn_dry_run.config(state=tk.DISABLED))



            self.log("=" * 60)

            self.log(f"STARTING {mode_label}")

            self.log("=" * 60)



            if not FILENAME.exists():

                self.root.after(0, lambda: messagebox.showerror(

                    "Missing Data", "Primary data input file not found!"))

                return



            self._show_progress(5, "Refreshing workbook styling...")

            self.log("Refreshing Excel styling to restore fonts, borders, and banded rows...")

            self.apply_final_styles(self.total_subjects.get())

            self.log("Excel styling refreshed.")



            # Step 1 �" Generate complete data

            self._show_progress(10, "Step 1/2 - Generating data...")

            self.log("\nStep 1/2: Generating Complete Data...")

            try:

                import importlib

                import create_complete_data as ccd

                importlib.reload(ccd)

                generator = ccd.CompleteDataGeneratorCLI()

                success, message = generator.generate_data()

                if not success:

                    self.log(f"FAILED: {message}")

                    self.root.after(0, lambda msg=message: messagebox.showerror(

                        "Data Generation Failed", f"Details:\n\n{msg}"))

                    return

                self.log("Complete data generated.")

            except Exception as e:

                import traceback

                self.log(f"CRITICAL ERROR: {e}\n{traceback.format_exc()}")

                self.root.after(0, lambda: messagebox.showerror(

                    "Critical Error", f"Unexpected error:\n\n{e}"))

                return



            # Step 2 �" Generate HTML reports (with per-student progress)

            self._show_progress(20, "Step 2/2 - Generating HTML reports...")

            self.log("\nStep 2/2: Generating Report Cards...")

            try:

                self._run_generator_with_progress(dry_run)

            except Exception as e:

                self.log(f"Error generating report cards: {e}")

                self.root.after(0, lambda: messagebox.showerror(

                    "Report Generation Error", str(e)))

                return



            self._show_progress(100, "Complete!")

            self.log("\n" + "=" * 60)

            self.log(f"{mode_label} COMPLETED!")

            self.log(f"Reports saved in: {OUTPUT_DIR}")

            self.log("=" * 60)



            self.root.after(0, self.update_output_button_state)



            if not dry_run:

                self.root.after(0, lambda: self.btn_open_browser.config(state=tk.NORMAL))

                self.root.after(0, lambda: messagebox.showinfo(

                    "Success",

                    f"Report cards generated!\n\nLocation: {OUTPUT_DIR}\n\n"

                    "Click 'Open Dashboard in Browser' to preview."

                ))

            else:

                self.root.after(0, lambda: messagebox.showinfo(

                    "Dry Run Complete",

                    "Validation finished. Check 'validation_report.txt' in the output folder."

                ))



        except Exception as e:

            self.log(f"Unexpected error: {e}")

            self.root.after(0, lambda: messagebox.showerror("Error", str(e)))

        finally:

            self._hide_progress()

            self.root.after(0, lambda: self.btn_report_cards.config(

                state=tk.NORMAL, text=GENERATE_REPORTS_LABEL, bg="#673AB7"))

            self.root.after(0, lambda: self.btn_dry_run.config(state=tk.NORMAL))

            self.root.after(0, self.update_report_button_state)



    def _run_generator_with_progress(self, dry_run: bool):

        """

        Call generate_report_card.main() but intercept per-student progress

        by monkey-patching the renderer's render_individual method.

        """

        import importlib

        import report_generator

        import generate_report_card as grc

        importlib.reload(report_generator)

        importlib.reload(grc)



        # Patch to track per-student progress

        original_main = grc.main



        # Run it in a way that we can update the progress bar

        # We hook into the module's print to parse progress

        total_students = [0]

        done_students   = [0]



        original_print = print



        def _patched_print(*args, **kwargs):

            msg = ' '.join(str(a) for a in args)

            original_print(msg)

            self.log(msg)

            if 'Processing' in msg and 'students' in msg:

                try:

                    total_students[0] = int(msg.split()[2])

                except (IndexError, ValueError):

                    pass

            if 'Report_' in msg and '.html' not in msg:

                done_students[0] += 1

                if total_students[0] > 0:

                    pct = 20 + (done_students[0] / total_students[0]) * 70

                    self._show_progress(pct, f"Student {done_students[0]}/{total_students[0]}")



        import builtins

        builtins.print = _patched_print

        try:

            grc.main(dry_run=dry_run, exclude_skill_subject=self.excl_skill.get(),
                     roll_filter=self._get_roll_filter())

        finally:

            builtins.print = original_print



    # �"��"� Open in browser �"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"�



    def open_in_browser(self):

        index = OUTPUT_DIR / 'index.html'

        if not index.exists():

            messagebox.showwarning("Not Found", "index.html not found. Generate reports first.")

            return

        webbrowser.open(index.as_uri())

        self.log(f"Opened dashboard in browser: {index.name}")



    def open_combined_in_browser(self):

        target = OUTPUT_DIR / 'all_students_report.html'

        if not target.exists():

            messagebox.showwarning("Not Found", "Combined report not found. Generate reports first.")

            return

        webbrowser.open(target.as_uri())

        self.log(f"Opened all students report: {target.name}")



    def open_student_picker(self):

        reports = sorted(OUTPUT_DIR.glob("Report_*.html"))

        if not reports:

            messagebox.showwarning("No Reports", "No individual reports found.\nGenerate reports first.")

            return



        win = tk.Toplevel(self.root)

        win.title("Open Student Report")

        win.geometry("500x460")

        win.resizable(True, True)

        win.grab_set()



        tk.Label(win, text="Select a student report to open:",

                 font=("Segoe UI", 11, "bold"), pady=10).pack()



        search_var = tk.StringVar()

        search_entry = tk.Entry(win, textvariable=search_var, font=("Segoe UI", 10))

        search_entry.pack(fill=tk.X, padx=15, pady=(0, 6))



        frame_lb = tk.Frame(win)

        frame_lb.pack(fill=tk.BOTH, expand=True, padx=15)



        lb = tk.Listbox(frame_lb, font=("Consolas", 10), selectmode=tk.SINGLE, activestyle='dotbox')

        sb = ttk.Scrollbar(frame_lb, command=lb.yview)

        lb.config(yscrollcommand=sb.set)

        sb.pack(side=tk.RIGHT, fill=tk.Y)

        lb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)



        all_names = [r.name for r in reports]

        all_paths = {r.name: r for r in reports}



        def _refresh(*_):

            q = search_var.get().lower()

            lb.delete(0, tk.END)

            for name in all_names:

                if q in name.lower():

                    lb.insert(tk.END, name)

            if lb.size() > 0:

                lb.selection_set(0)



        search_var.trace_add("write", _refresh)

        _refresh()



        def _open():

            sel = lb.curselection()

            if not sel:

                return

            chosen = lb.get(sel[0])

            path = all_paths[chosen]

            webbrowser.open(path.as_uri())

            self.log(f"Opened: {chosen}")

            win.destroy()



        lb.bind("<Double-Button-1>", lambda e: _open())



        btn_row = tk.Frame(win)

        btn_row.pack(fill=tk.X, padx=15, pady=10)

        tk.Button(btn_row, text="Open in Browser", command=_open,

                  bg="#2196F3", fg="white", font=("Segoe UI", 10, "bold"),

                  padx=15, pady=6).pack(side=tk.LEFT, padx=(0, 8))

        tk.Button(btn_row, text="Cancel", command=win.destroy,

                  font=("Segoe UI", 10), padx=15, pady=6).pack(side=tk.LEFT)



        search_entry.focus_set()



    def check_existing_file(self):

        self.file_exists = FILENAME.exists()

        if self.file_exists:

            try:

                wb = load_workbook(FILENAME, read_only=True)

                if 'Subject_Master' in wb.sheetnames:

                    ws = wb['Subject_Master']

                    loaded_marks = []

                    loaded_names = []

                    row = 6

                    while ws.cell(row=row, column=3).value is not None and row <= 25:

                        try:

                            val = int(ws.cell(row=row, column=3).value)

                            loaded_marks.append(str(val))

                        except (ValueError, TypeError):

                            loaded_marks.append("80")

                        name_val = ws.cell(row=row, column=2).value

                        loaded_names.append(str(name_val) if name_val else f"Subject {row-5}")

                        row += 1

                    if loaded_marks:

                        self.subject_max_marks  = loaded_marks

                        self.subject_names      = loaded_names

                        self.total_subjects.set(len(loaded_marks))

                        self.original_subject_count = len(loaded_marks)

                        self.log(f"Loaded {len(loaded_marks)} subjects from existing file")

                        # Detect if marks sheets have MORE columns than Subject_Master.
                        # This happens when a previous update changed Subject_Master but
                        # failed to delete the extra columns in the marks sheets.
                        # Use the marks sheet column count as the true original_subject_count
                        # so that "Update All Subjects" correctly triggers column deletion.
                        for _sn in ['Marks in PWT-1', 'Half Yearly Exam', 'Annual Exam']:
                            if _sn in wb.sheetnames:
                                _ws_m = wb[_sn]
                                _actual = _ws_m.max_column - 2  # subtract Roll and Name
                                if _actual > self.original_subject_count:
                                    self.log(f"Note: {_sn} has {_actual} subject columns vs Subject_Master's {self.original_subject_count} — using {_actual} as original count")
                                    self.original_subject_count = _actual
                                break

                if 'STUDENT INFO' in wb.sheetnames:

                    si = wb['STUDENT INFO']

                    count = sum(

                        1 for r in range(2, si.max_row + 1)

                        if si.cell(r, 1).value not in (None, '')

                    )

                    if count > 0:

                        self.total_students.set(count)

                        self.log(f"Loaded {count} student rows from existing file")

                wb.close()

            except Exception as e:

                self.log(f"Warning: Could not read existing file: {e}")

                self.file_exists = False

                self.original_subject_count = 0



    def update_ui_state(self):

        if self.file_exists:

            self.btn_generate.config(state=tk.DISABLED, text=TEMPLATE_EXISTS_LABEL)

            self.btn_open_excel.config(state=tk.NORMAL)

            self.btn_update_all.config(state=tk.NORMAL)

            self.file_status_label.config(

                text=f"Existing file detected: {FILENAME.name}", fg="#FF5722")

            self.log("Existing file loaded. Generate button disabled.")

            # Show Reset/Backup row when template exists

            if hasattr(self, 'backup_frame'):

                self.backup_frame.pack(fill=tk.X, pady=(10, 0))

        else:

            self.btn_generate.config(state=tk.NORMAL, text=GENERATE_TEMPLATE_LABEL)

            self.btn_open_excel.config(state=tk.DISABLED)

            self.btn_update_all.config(state=tk.DISABLED)

            self.file_status_label.config(

                text="No existing file found. Generate a new template.", fg="#4CAF50")

            self.log("No existing file found. Generate button enabled.")

            # Hide Reset/Backup row when no template exists

            if hasattr(self, 'backup_frame'):

                self.backup_frame.pack_forget()



    def update_report_button_state(self):

        if not self.file_exists:

            self.btn_report_cards.config(state=tk.DISABLED, bg="#9E9E9E")

            self.report_status_label.config(

                text="Primary data file not found. Generate template first (Step 3).",

                fg="#FF5722")

        else:

            self.btn_report_cards.config(state=tk.NORMAL, bg="#673AB7")

            if COMPLETE_DATA_FILE.exists():

                self.report_status_label.config(

                    text="Ready! Complete data exists. Click to regenerate.",

                    fg="#4CAF50")

            else:

                self.report_status_label.config(

                    text="Click 'Generate Report Cards' to process data and create reports.",

                    fg="#2196F3")



    def update_output_button_state(self):

        has_output = OUTPUT_DIR.exists() and any(OUTPUT_DIR.iterdir())

        self.btn_output_folder.config(state=tk.NORMAL if has_output else tk.DISABLED)

        index_exists = (OUTPUT_DIR / 'index.html').exists()

        self.btn_open_browser.config(state=tk.NORMAL if index_exists else tk.DISABLED)

        combined_exists = (OUTPUT_DIR / 'all_students_report.html').exists()

        self.btn_open_combined.config(state=tk.NORMAL if combined_exists else tk.DISABLED)

        self.btn_open_last.config(state=tk.NORMAL if has_output else tk.DISABLED)



    def log(self, message):

        # Write to GUI log panel

        if hasattr(self, 'log_text') and self.log_text.winfo_exists():

            self.log_text.insert(tk.END, f"> {message}\n")

            self.log_text.see(tk.END)

        else:

            print(f"> {message}")

        if hasattr(self, 'status_text'):

            self.status_text.set(str(message)[:80])

        if hasattr(self, 'root'):

            self.root.update()

        # Also write to rotating log file

        if _file_logger is not None:

            _file_logger.info(str(message))



    def open_excel_file(self):

        if not FILENAME.exists():

            messagebox.showerror("Error", "File does not exist!")

            return

        try:

            if sys.platform == 'win32':

                os.startfile(FILENAME)

            elif sys.platform == 'darwin':

                subprocess.call(['open', str(FILENAME)])

            else:

                subprocess.call(['xdg-open', str(FILENAME)])

        except Exception as e:

            messagebox.showerror("Error", f"Could not open file: {e}")



    def import_excel_file(self):

        """Browse for an existing Excel file and use it as the primary data template."""

        chosen = filedialog.askopenfilename(

            title="Select Primary Data Excel File",

            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],

            initialdir=str(BASE_DIR)

        )

        if not chosen:

            return

        src = Path(chosen)

        # If the chosen file IS already the template file, just open it

        if src.resolve() == FILENAME.resolve():

            messagebox.showinfo("Already Loaded",

                f"That file is already the active template:\n{FILENAME}")

            return

        # Warn and optionally backup before replacing

        msg = (

            f"This will replace the current template with:\n{src.name}\n\n"

        )

        if FILENAME.exists():

            msg += (

                f"A backup of the current file will be saved to:\n{self.backup_dir}\n\n"

            )

        msg += "Continue?"

        if not messagebox.askyesno("Import Excel File", msg, icon='warning'):

            return

        # Backup existing template first

        if FILENAME.exists():

            backup = self.backup_existing_template()

            if backup:

                self.log(f"Backed up existing template to: {backup.name}")

            else:

                if not messagebox.askyesno("Backup Failed",

                        "Could not back up the existing file. Continue anyway?",

                        icon='warning'):

                    return

        # Copy the chosen file as primary_data_input.xlsx

        try:

            shutil.copy2(src, FILENAME)

            self.log(f"Imported '{src.name}' as {FILENAME.name}")

        except Exception as e:

            messagebox.showerror("Import Error", f"Could not copy file:\n{e}")

            return

        # Reload state from the newly imported file

        self.file_exists = False          # reset so check_existing_file runs fresh

        self.check_existing_file()

        if self.file_exists and self.subject_max_marks:

            self.update_subject_fields()

            self.refresh_preview()

        self.update_ui_state()

        self.update_report_button_state()

        messagebox.showinfo("Import Successful",

            f"Template imported successfully!\n\nFile: {FILENAME.name}\n"

            f"Subjects loaded: {self.total_subjects.get()}\n"

            f"Students loaded: {self.total_students.get()}")



    def open_log_file(self):

        from shared.logger import get_log_path

        log_path = get_log_path('XI', BASE_DIR)

        if log_path and log_path.exists():

            try:

                if sys.platform == 'win32':

                    os.startfile(str(log_path))

                elif sys.platform == 'darwin':

                    subprocess.call(['open', str(log_path)])

                else:

                    subprocess.call(['xdg-open', str(log_path)])

            except Exception as e:

                messagebox.showerror("Error", f"Could not open log file:\n{e}")

        else:

            log_path_str = str(log_path) if log_path else "unknown"

            messagebox.showinfo("No Logs Yet",

                f"Log file not found yet.\n\nIt will be created at:\n{log_path_str}\n\nGenerate a report first to create it.")



    def open_output_folder(self):

        try:

            OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

            if sys.platform == 'win32':

                os.startfile(OUTPUT_DIR)

            elif sys.platform == 'darwin':

                subprocess.call(['open', str(OUTPUT_DIR)])

            else:

                subprocess.call(['xdg-open', str(OUTPUT_DIR)])

        except Exception as e:

            messagebox.showerror("Error", f"Could not open folder:\n{e}")



    def upload_photos(self):

        try:

            PHOTOS_DIR.mkdir(parents=True, exist_ok=True)

            files = filedialog.askopenfilenames(

                title="Select Student Photos",

                filetypes=[("Image files", "*.jpg *.jpeg *.png *.gif *.bmp")],

            )

            if not files:

                return

            copied = 0

            for fp in files:

                src = Path(fp)

                dest = PHOTOS_DIR / src.name

                counter = 1

                while dest.exists():

                    dest = PHOTOS_DIR / f"{src.stem}_{counter}{src.suffix}"

                    counter += 1

                shutil.copy2(src, dest)

                copied += 1

                self.log(f"Copied: {src.name}")

            messagebox.showinfo("Upload Complete", f"Copied {copied} photo(s).")

        except Exception as e:

            messagebox.showerror("Error", f"Could not upload photos:\n{e}")



    def calculate_column_width(self, subject_names):

        if not subject_names:

            return 12

        return max(12, min(int(max(len(n) for n in subject_names) * 1.3) + 2, 30))



    def update_subject_fields(self):

        for w in self.subject_entries_frame.winfo_children():

            w.destroy()



        count = self.total_subjects.get()

        self.subject_entries   = []

        self.max_marks_entries = []



        hf = tk.Frame(self.subject_entries_frame, bg="#f0f0f0")

        hf.pack(fill=tk.X, pady=(0, 5))

        tk.Label(hf, text="Subject #",   width=10, anchor=tk.W, font=("Segoe UI", 9, "bold"), bg="#f0f0f0").pack(side=tk.LEFT, padx=(0, 5))

        tk.Label(hf, text="Subject Name",width=28, anchor=tk.W, font=("Segoe UI", 9, "bold"), bg="#f0f0f0").pack(side=tk.LEFT, padx=(0, 5))

        tk.Label(hf, text="Theory Max",  width=12, anchor=tk.CENTER, font=("Segoe UI", 9, "bold"), bg="#f0f0f0").pack(side=tk.LEFT, padx=(0, 5))



        tk.Frame(self.subject_entries_frame, height=2, bg="#cccccc").pack(fill=tk.X, pady=5)



        for i in range(count):
            is_last = (i == count - 1)

            if is_last:
                # ── Skill subject row ─────────────────────────────────────────
                # rf sits directly in subject_entries_frame (same as regular
                # rows) so there is zero x-offset difference. The purple 1-px
                # border comes from highlightbackground, not nested frames.
                row_bg = "#F3F0FA"
                rf = tk.Frame(self.subject_entries_frame, bg=row_bg,
                              highlightbackground="#673AB7", highlightthickness=1)
                rf.pack(fill=tk.X, pady=3)

                tk.Label(rf, text=f"Subject {i+1}:", width=16, anchor=tk.W,
                         bg=row_bg, fg="#4A3080",
                         font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)

                entry = tk.Entry(rf, width=28, font=("Segoe UI", 9),
                                 bg="#EDE9F6", fg="#4A3080",
                                 relief='sunken', state='normal')
                entry.insert(0, "Skill Subject")
                entry.config(state='readonly')
                entry.pack(side=tk.LEFT, padx=5)

            else:
                row_bg = "#f0f0f0"
                rf = tk.Frame(self.subject_entries_frame, bg=row_bg)
                rf.pack(fill=tk.X, pady=2)

                tk.Label(rf, text=f"Subject {i+1}:", width=16, anchor=tk.W,
                         bg=row_bg, fg="black",
                         font=("Segoe UI", 9)).pack(side=tk.LEFT)

                entry = tk.Entry(rf, width=28, font=("Segoe UI", 9),
                                 bg="white", fg="black")
                default_name = self.subject_names[i] if i < len(self.subject_names) and self.subject_names[i] else f"Subject {i+1}"
                entry.insert(0, default_name)
                entry.pack(side=tk.LEFT, padx=5)

            self.subject_entries.append(entry)

            # Theory Max entry — same padx for every row keeps columns aligned
            max_entry = tk.Entry(rf, width=12, font=("Segoe UI", 9), justify='center')
            default_max = self.subject_max_marks[i] if i < len(self.subject_max_marks) else "80"
            max_entry.insert(0, default_max)
            max_entry.pack(side=tk.LEFT, padx=5)
            self.max_marks_entries.append(max_entry)

            if is_last:
                # Badge + lock sit where SUBJ## tags go on regular rows
                badge_outer = tk.Frame(rf, bg="#673AB7", padx=5, pady=2)
                badge_outer.pack(side=tk.LEFT, padx=(0, 4))
                tk.Label(badge_outer, text="SKILL", bg="#673AB7", fg="white",
                         font=("Segoe UI", 8, "bold")).pack()
                tk.Label(rf, text="\U0001F512", bg=row_bg, fg="#673AB7",
                         font=("Segoe UI", 10)).pack(side=tk.LEFT, padx=(0, 4))
            else:
                tk.Label(rf, text=f"SUBJ{i+1:02d}", fg="gray",
                         font=("Segoe UI", 8), bg=row_bg, width=10).pack(side=tk.LEFT, padx=5)



        # Info note about skill subject (styled as a gentle info bar, not a warning)
        info_bar = tk.Frame(self.subject_entries_frame, bg="#EDE9F6")
        info_bar.pack(fill=tk.X, pady=(6, 0))
        tk.Frame(info_bar, width=3, bg="#673AB7").pack(side=tk.LEFT, fill=tk.Y)
        tk.Label(info_bar,
                 text=f"  The last subject (Subject {count}) is fixed as Skill / Optional Subject."
                      "  Its name on each report card comes from the  Skill Subject  sheet in Excel.",
                 font=("Segoe UI", 8), fg="#4A3080", bg="#EDE9F6",
                 anchor=tk.W, justify=tk.LEFT, wraplength=560).pack(
                     side=tk.LEFT, padx=(4, 8), pady=4)

        self.log(f"Updated fields for {count} subjects.")

        self.refresh_preview()



    def refresh_preview(self):

        count   = self.total_subjects.get()

        subjects = [e.get() for e in self.subject_entries]

        marks    = [e.get() for e in self.max_marks_entries]

        col_w    = self.calculate_column_width(subjects)

        subj_str = "\n".join([f"  {i+1}. {subjects[i]} (Theory: {marks[i]})" for i in range(len(subjects))])

        preview  = (

            f"Configuration Preview:\n{'-'*60}\n"

            f"Total Subjects: {count}\n\nSubject List:\n{subj_str}\n\n"

            f"Dynamic Column Width: {col_w} chars\n"

            f"File Status: {'EXISTING FILE' if self.file_exists else 'NEW TEMPLATE'}\n{'-'*60}"

        )

        self.preview_text.delete(1.0, tk.END)

        self.preview_text.insert(1.0, preview)



    def auto_fill_ia(self, term):

        if not FILENAME.exists():

            messagebox.showerror("Error", "Template file not found! Generate the template first.")

            return

        term_label = "1 (Half Yearly)" if term == 1 else "2 (Annual)"

        ia_sheet   = "T1 Practical-IA Marks" if term == 1 else "T2 Practical-IA Marks"

        perf_sheet = "Half Yearly Exam"      if term == 1 else "Annual Exam"

        if not messagebox.askyesno(

            "Confirm Auto-Fill",

            f"Auto-fill Term {term_label} IA marks?\n\n"

            f"Performance source : {perf_sheet}\n"

            f"Target sheet       : {ia_sheet}\n\n"

            "Rules:\n"

            "  \u2022 Range  =  max_IA \u2212 max_IA\u00f76  \u2192  max_IA\n"

            "      30-mark practical \u2192 25 \u2013 30\n"

            "      20-mark practical \u2192 17 \u2013 20\n"

            "  \u2022 Cells that already contain marks are skipped.\n\n"

            "Proceed?"

        ):

            return

        btn = self.btn_ia_t1 if term == 1 else self.btn_ia_t2

        btn.config(state=tk.DISABLED, text="\u23F3 Filling\u2026")

        threading.Thread(target=self._do_auto_fill_ia, args=(term, btn), daemon=True).start()



    def _do_auto_fill_ia(self, term, btn):

        ia_sheet   = "T1 Practical-IA Marks" if term == 1 else "T2 Practical-IA Marks"

        perf_sheet = "Half Yearly Exam"      if term == 1 else "Annual Exam"

        try:

            self._create_backup(f"before_autofill_ia_t{term}")

            self.log(f"Auto-filling \"{ia_sheet}\" from \"{perf_sheet}\"�")

            wb = load_workbook(FILENAME)



            # -- 1. STUDENT INFO: roll -> Excel row index --------------------

            # Only include rows that have BOTH a roll number AND a name.

            si_ws = wb['STUDENT INFO']

            roll_rows = []

            for r in range(2, si_ws.max_row + 1):

                roll_val = si_ws.cell(r, 1).value

                name_val = si_ws.cell(r, 2).value

                if roll_val is None or str(roll_val).strip() == '':

                    continue

                if name_val is None or str(name_val).strip() == '':

                    continue

                try:

                    roll_rows.append((int(roll_val), r))

                except (ValueError, TypeError):

                    pass



            # -- 2. Subject_Master: (name, theory_max, practical_max) -------

            sm_ws = wb['Subject_Master']

            n = self.total_subjects.get()

            subjects = []

            for i in range(n):

                r = 6 + i

                name = str(sm_ws.cell(r, 2).value or f"Subject {i+1}").strip()

                try:

                    theory_max = int(sm_ws.cell(r, 3).value or 80)

                except (ValueError, TypeError):

                    theory_max = 80

                subjects.append((name, theory_max, 100 - theory_max))



            # -- 3. Subject_Combination: opted[roll][subj_idx] -------------

            has_combo = 'Subject_Combination' in wb.sheetnames

            combo_ws  = wb['Subject_Combination'] if has_combo else None

            opted = {}

            for roll, sri in roll_rows:

                opted[roll] = {}

                for si_idx in range(n):

                    if combo_ws is not None:

                        # Subject_Combination data row = STUDENT INFO row + 3

                        v = combo_ws.cell(sri + 3, 3 + si_idx).value

                        opted[roll][si_idx] = (v != NOT_OPTED_MARK)

                    else:

                        opted[roll][si_idx] = True



            # -- 3.5. Sentinel sets � NA / AB mirroring from reference exam --

            # If the reference exam (HY for T1, Annual for T2) shows NA or AB

            # for a subject, write that same sentinel into the IA cell instead

            # of auto-calculating a mark.

            _NA_VALS_IA = {'NA', 'N/A', 'N.A', 'N.A.', 'NOT APPLICABLE'}

            _AB_VALS_IA = {'AB', 'ABSENT'}

            perf_ws = wb[perf_sheet]



            # -- 4. Performance marks from HY / Annual sheet ----------------

            perf = {}

            for roll, sri in roll_rows:

                perf[roll] = {}

                for si_idx in range(n):

                    v = perf_ws.cell(sri, 3 + si_idx).value

                    try:

                        perf[roll][si_idx] = max(0.0, float(v))

                    except (ValueError, TypeError):

                        perf[roll][si_idx] = 0.0



            # -- 5. Write IA marks ------------------------------------------

            ia_ws   = wb[ia_sheet]

            filled  = 0

            skipped = 0

            for roll, sri in roll_rows:

                for si_idx, (name, theory_max, practical_max) in enumerate(subjects):

                    if practical_max <= 0:

                        continue        # pure-theory subject � no IA

                    if not opted[roll].get(si_idx, True):

                        continue        # student did not opt this subject

                    col  = 3 + si_idx

                    cell = ia_ws.cell(sri, col)

                    # Skip cells that already have marks

                    existing = cell.value

                    if existing is not None and str(existing).strip() not in ('', '0'):

                        skipped += 1

                        continue

                    # Mirror NA / AB from the reference exam (HY for T1, Annual for T2)

                    ref_str = str(perf_ws.cell(sri, col).value or '').strip().upper()

                    if ref_str in _NA_VALS_IA:

                        cell.value = 'NA'

                        filled += 1

                        continue

                    if ref_str in _AB_VALS_IA:

                        cell.value = 'AB'

                        filled += 1

                        continue

                    # Scale within [min_ia, practical_max] based on theory performance

                    min_ia = practical_max - practical_max // 6

                    if theory_max > 0:

                        perf_ratio = min(1.0, perf[roll].get(si_idx, 0.0) / theory_max)

                    else:

                        perf_ratio = 1.0   # full practical subject � give full

                    ia_marks = min_ia + round(perf_ratio * (practical_max - min_ia))

                    ia_marks = max(min_ia, min(practical_max, ia_marks))

                    cell.value = int(ia_marks)

                    filled += 1



            wb.save(FILENAME)

            wb.close()



            summary = (

                f"\u2705 Term {term} IA auto-fill complete  \u2014  "

                f"{filled} cells filled, {skipped} skipped (pre-existing)."

            )

            self.root.after(0, lambda: self.log(summary, "ok"))

            self.root.after(0, lambda: messagebox.showinfo(

                "Auto-Fill Complete",

                f"Term {term} IA marks filled!\n\n"

                f"  \u2022 Filled   : {filled} cells\n"

                f"  \u2022 Skipped  : {skipped} cells (already had marks)\n\n"

                "Marking range applied:\n"

                "  30-mark practical  \u2192  25 \u2013 30\n"

                "  20-mark practical  \u2192  17 \u2013 20\n"

                "  (formula: max \u2212 max\u00f76  \u2192  max)"

            ))

        except Exception as e:

            err = str(e)

            self.root.after(0, lambda: self.log(f"\u274C Auto-fill failed: {err}"))

            self.root.after(0, lambda: messagebox.showerror("Error", f"Auto-fill failed:\n{err}"))

        finally:

            lbl = f"\U0001F3AF Auto IA \u2014 Term {term}"

            self.root.after(0, lambda: btn.config(state=tk.NORMAL, text=lbl))



    # -- Auto Grades: Co-Scholastic / Discipline / General Studies ----------

    def auto_fill_grades(self):

        if not FILENAME.exists():

            messagebox.showerror("Error", "Template file not found! Generate the template first.")

            return

        self.btn_auto_grades.config(state=tk.DISABLED, text="\u23F3 Filling\u2026")

        threading.Thread(target=self._do_auto_fill_grades, daemon=True).start()



    def _do_auto_fill_grades(self):

        CS_GRADES = ['A', 'B', 'C', 'D', 'E']          # 5-point, best->worst

        DI_GRADES = ['A', 'B', 'C']                      # 3-point, best->worst

        GS_GRADES = ['A1','A2','B1','B2','C1','C2','D1','D2']  # 8-point, best->worst



        def assign_relative(ratios_by_roll, grade_list):

            """Relative ranking: split N students into len(grade_list) equal buckets.

            Students with identical ratios always receive the better (top) grade

            of their tied group.  Returns {roll: grade}."""

            if not ratios_by_roll:

                return {}

            n  = len(ratios_by_roll)

            ng = len(grade_list)

            # Sort descending; rank 0 = best student

            sorted_rolls = sorted(ratios_by_roll, key=lambda r: -ratios_by_roll[r])

            # Initial bucket assignment by sequential rank

            bucket = {roll: min(rank * ng // n, ng - 1)

                      for rank, roll in enumerate(sorted_rolls)}

            # Tie correction: group students sharing the same ratio and give

            # them all the best (lowest-index) bucket in the group

            from itertools import groupby

            for _, group in groupby(sorted_rolls, key=lambda r: ratios_by_roll[r]):

                group = list(group)

                best  = min(bucket[r] for r in group)

                for r in group:

                    bucket[r] = best

            return {roll: grade_list[bucket[roll]] for roll in ratios_by_roll}



        try:

            self._create_backup("before_autofill_grades")

            self.log("Auto-filling Co-Scholastic / Discipline / General Studies grades\u2026")

            wb = load_workbook(FILENAME)



            # -- 1. STUDENT INFO: roll -> Excel row index -------------------

            si_ws = wb['STUDENT INFO']

            roll_rows = []

            for r in range(2, si_ws.max_row + 1):

                roll_val = si_ws.cell(r, 1).value

                name_val = si_ws.cell(r, 2).value

                if roll_val is None or str(roll_val).strip() == '':

                    continue

                if name_val is None or str(name_val).strip() == '':

                    continue

                try:

                    roll_rows.append((int(roll_val), r))

                except (ValueError, TypeError):

                    pass



            # -- 2. Subjects from Subject_Master --------------------------

            sm_ws = wb['Subject_Master']

            n = self.total_subjects.get()

            subjects = []

            for i in range(n):

                r = 6 + i

                name = str(sm_ws.cell(r, 2).value or f"Subject {i+1}").strip()

                try:

                    theory_max = int(sm_ws.cell(r, 3).value or 80)

                except (ValueError, TypeError):

                    theory_max = 80

                subjects.append((name, theory_max))



            # -- 3. Subject_Combination: opted[roll][si_idx] --------------

            has_combo = 'Subject_Combination' in wb.sheetnames

            combo_ws  = wb['Subject_Combination'] if has_combo else None

            opted = {}

            for roll, sri in roll_rows:

                opted[roll] = {}

                for si_idx in range(n):

                    if combo_ws is not None:

                        v = combo_ws.cell(sri + 3, 3 + si_idx).value

                        opted[roll][si_idx] = (v != NOT_OPTED_MARK)

                    else:

                        opted[roll][si_idx] = True



            # -- 4. Performance ratio per student per term -----------------

            # Sum of first 5 opted subjects' marks / their max marks

            def calc_ratio(ws, roll, sri):

                got, mx, count = 0.0, 0.0, 0

                for si_idx, (_, t_max) in enumerate(subjects):

                    if not opted[roll].get(si_idx, True):

                        continue

                    if count >= 5:

                        break

                    v = ws.cell(sri, 3 + si_idx).value

                    try:

                        got += max(0.0, float(v))

                    except (ValueError, TypeError):

                        pass

                    mx    += t_max

                    count += 1

                return (got / mx) if mx > 0 else 0.0



            hy_ws     = wb['Half Yearly Exam']

            annual_ws = wb['Annual Exam']



            # -- 4.5. Detect per-student term sentinel (NA / AB / normal) --

            # Check all opted subjects in HY/Annual. If every one is NA ->

            # write 'NA' in the term's grade columns. If every one is AB ->

            # write 'AB'. Otherwise the normal relative grade applies.

            _NA_VALS_GR = {'NA', 'N/A', 'N.A', 'N.A.', 'NOT APPLICABLE'}

            _AB_VALS_GR = {'AB', 'ABSENT'}



            def _term_sentinel(ws, sri, roll):

                """Return 'NA', 'AB', or None (normal) for a student in a term."""

                vals = []

                for si_idx in range(n):

                    if not opted.get(roll, {}).get(si_idx, True):

                        continue

                    if len(vals) >= 5:

                        break

                    v = str(ws.cell(sri, 3 + si_idx).value or '').strip().upper()

                    vals.append(v)

                if not vals:

                    return None

                if all(v in _NA_VALS_GR for v in vals):

                    return 'NA'

                if all(v in _AB_VALS_GR for v in vals):

                    return 'AB'

                return None



            t1_sentinel = {roll: _term_sentinel(hy_ws,     sri, roll) for roll, sri in roll_rows}

            t2_sentinel = {roll: _term_sentinel(annual_ws, sri, roll) for roll, sri in roll_rows}



            # -- 5. Compute ratios for all students -----------------------

            t1_ratios = {roll: calc_ratio(hy_ws,     roll, sri) for roll, sri in roll_rows}

            t2_ratios = {roll: calc_ratio(annual_ws, roll, sri) for roll, sri in roll_rows}



            # -- 6. Relative grade maps ------------------------------------

            cs_t1 = assign_relative(t1_ratios, CS_GRADES)

            cs_t2 = assign_relative(t2_ratios, CS_GRADES)

            di_t1 = assign_relative(t1_ratios, DI_GRADES)

            di_t2 = assign_relative(t2_ratios, DI_GRADES)

            gs_t1 = assign_relative(t1_ratios, GS_GRADES)

            gs_t2 = assign_relative(t2_ratios, GS_GRADES)



            # -- 7. Write to sheets ----------------------------------------

            # Co-Scholastic: C=SEWA T1, D=SEWA T2, E=Phy Ed T1, F=Phy Ed T2

            # Discipline:    C=T1, D=T2

            # General Studies: C=Grade T1, D=Grade T2

            # Each entry tuple: (col, grade, term) where term=1 or 2

            cs_ws = wb['Co-Scholastic']

            di_ws = wb['Discipline']

            gs_ws = wb['General Studies']



            filled = skipped = 0



            for roll, sri in roll_rows:

                for ws, entries in [

                    (cs_ws, [(3, cs_t1[roll], 1), (4, cs_t2[roll], 2),

                              (5, cs_t1[roll], 1), (6, cs_t2[roll], 2)]),

                    (di_ws, [(3, di_t1[roll], 1), (4, di_t2[roll], 2)]),

                    (gs_ws, [(3, gs_t1[roll], 1), (4, gs_t2[roll], 2)]),

                ]:

                    for col, grade, grade_term in entries:

                        cell = ws.cell(sri, col)

                        if cell.value is not None and str(cell.value).strip() not in ('', '0'):

                            skipped += 1

                            continue

                        sentinel = t1_sentinel.get(roll) if grade_term == 1 else t2_sentinel.get(roll)

                        if sentinel in ('NA', 'AB'):

                            cell.value = sentinel

                            filled += 1

                            continue

                        cell.value = grade

                        filled += 1



            wb.save(FILENAME)

            wb.close()



            ns = len(roll_rows)

            summary = (

                f"\u2705 Auto-grades complete \u2014 "

                f"{filled} cells filled, {skipped} skipped (pre-existing)."

            )

            self.root.after(0, lambda: self.log(summary, "ok"))

            self.root.after(0, lambda: messagebox.showinfo(

                "Auto-Grades Complete",

                f"Grades filled in Co-Scholastic, Discipline & General Studies!\n\n"

                f"  \u2022 Students   : {ns}\n"

                f"  \u2022 Filled     : {filled} cells\n"

                f"  \u2022 Skipped    : {skipped} cells (already had grades)\n\n"

                "Relative grading applied (rank-based, not fixed cut-offs):\n"

                f"  Co-Scholastic  (5 grades) \u2014 top 1/5 \u2192 A, next \u2192 B \u2026 bottom \u2192 E\n"

                f"  Discipline     (3 grades) \u2014 top 1/3 \u2192 A, next \u2192 B, bottom \u2192 C\n"

                f"  General Studies(8 grades) \u2014 top 1/8 \u2192 A1, next \u2192 A2 \u2026 D2\n"

                "  Tied students always receive the better grade.\n\n"

                "T1 grades \u2190 Half Yearly Exam  |  T2 grades \u2190 Annual Exam"

            ))

        except Exception as e:

            err = str(e)

            self.root.after(0, lambda: self.log(f"\u274C Auto-grades failed: {err}"))

            self.root.after(0, lambda: messagebox.showerror("Error", f"Auto-grades failed:\n{err}"))

        finally:

            self.root.after(0, lambda: self.btn_auto_grades.config(

                state=tk.NORMAL,

                text="\U0001F4CA Auto Grades \u2014 Co-Sch / Discipline / Gen Studies"))



    def update_total_students(self):

        if not FILENAME.exists():

            messagebox.showerror("Error", "Template file not found! Generate the template first.")

            return

        new_total = self.total_students.get()

        self.btn_update_students.config(state=tk.DISABLED, text="⏳ Updating�")

        threading.Thread(target=self._do_update_total_students, args=(new_total,), daemon=True).start()



    def _do_update_total_students(self, new_total):

        try:

            self._create_backup("before_update_students")

            self.log(f"Updating template to {new_total} student rows�")

            wb = load_workbook(FILENAME)

            total_subjects = self.total_subjects.get()



            for sn in wb.sheetnames:

                ws = wb[sn]

                if sn == 'STUDENT INFO':

                    cur = ws.max_row - 1  # row 1 is header

                    if new_total > cur:

                        for i in range(cur + 1, new_total + 1):

                            ws.cell(i + 1, 1).value = i

                    elif new_total < cur:

                        ws.delete_rows(new_total + 2, cur - new_total)

                elif sn == 'Subject_Combination':

                    cur = ws.max_row - 4  # header at row 4, data from row 5

                    if new_total > cur:

                        # Extend data validation to cover new rows

                        dv = DataValidation(type="list",

                                            formula1=f'"{OPTED_MARK},{NOT_OPTED_MARK}"',

                                            allow_blank=False)

                        dv.error = f"Select '{OPTED_MARK}' or '{NOT_OPTED_MARK}'"

                        dv.errorTitle = "Invalid Selection"

                        ws.add_data_validation(dv)

                        brd = Border(left=Side(style='thin'), right=Side(style='thin'),

                                     top=Side(style='thin'), bottom=Side(style='thin'))

                        for i in range(cur + 1, new_total + 1):

                            si_row = i + 1

                            ws.cell(4 + i, 1).value = f"=IF('STUDENT INFO'!A{si_row}<>\"\", 'STUDENT INFO'!A{si_row}, \"\")"

                            ws.cell(4 + i, 2).value = f"=IF('STUDENT INFO'!B{si_row}<>\"\", 'STUDENT INFO'!B{si_row}, \"\")"

                            for j in range(total_subjects):

                                c = ws.cell(4 + i, 3 + j)

                                c.value = OPTED_MARK

                                c.border = brd

                                dv.add(f'{get_column_letter(3 + j)}{4 + i}')

                    elif new_total < cur:

                        ws.delete_rows(5 + new_total, cur - new_total)

                elif sn not in ('SCHOOL INFO', 'Subject_Master'):

                    cur = ws.max_row - 1

                    if new_total > cur:

                        for i in range(cur + 1, new_total + 1):

                            si_row = i + 1

                            ws.cell(i + 1, 1).value = f"=IF('STUDENT INFO'!A{si_row}<>\"\", 'STUDENT INFO'!A{si_row}, \"\")"

                            ws.cell(i + 1, 2).value = f"=IF('STUDENT INFO'!B{si_row}<>\"\", 'STUDENT INFO'!B{si_row}, \"\")"

                    elif new_total < cur:

                        ws.delete_rows(new_total + 2, cur - new_total)



            wb.save(FILENAME)

            wb.close()

            self.log(f"Template updated to {new_total} student rows.")

            # Clear stale CF + re-apply banding for correct row range

            self.apply_final_styles(total_subjects)

            # Re-add subject validation CF on top of banding

            if self.subject_max_marks:

                self.apply_marks_sheet_validations(total_subjects, self.subject_max_marks)

        except Exception as e:

            self.log(f"❌ Update failed: {e}")

            self.root.after(0, lambda: messagebox.showerror("Error", f"Update failed:\n{e}"))

        finally:

            self.root.after(0, lambda: self.btn_update_students.config(

                state=tk.NORMAL, text="👥 Update Total Students"))



    def backup_existing_template(self):

        """Copy FILENAME to the backups folder. Returns dest Path on success, None on failure."""

        if not FILENAME.exists():

            return None

        ts = datetime.now().strftime("%Y%m%d_%H%M%S")

        dest = self.backup_dir / f"primary_data_input_backup_{ts}.xlsx"

        try:

            shutil.copy2(FILENAME, dest)

            self.log(f"Backup created: {dest.name}")

            return dest

        except Exception as e:

            self.log(f"Backup failed: {e}")

            return None



    def _create_backup(self, label="auto"):

        """Binary-copy FILENAME into the backup/ folder before any in-place modification.

        Uses shutil.copy2 so the copy is byte-for-byte identical (all formatting,
        formulas, column widths, banded rows, etc. are preserved exactly as-is).
        Returns the destination Path on success, None on failure (non-fatal)."""

        if not FILENAME.exists():

            return None

        try:

            backup_dir = FILENAME.parent / 'backup'

            backup_dir.mkdir(exist_ok=True)

            ts   = datetime.now().strftime("%Y%m%d_%H%M%S")

            dest = backup_dir / f"{FILENAME.stem}_{label}_{ts}.xlsx"

            shutil.copy2(FILENAME, dest)

            self.log(f"✓ Backup saved: backup/{dest.name}")

            return dest

        except Exception as e:

            self.log(f"⚠️ Auto-backup skipped: {e}")

            return None



    def reset_template_with_backup(self):

        """Create a backup of the current template then generate a fresh one."""

        if not FILENAME.exists():

            # No template yet — just generate one normally

            self.generate_template()

            return



        if not messagebox.askyesno(

            "Confirm Reset",

            "This will create a backup of your current data, then make a fresh template.\n\n"

            f"Backup will be saved to:\n{self.backup_dir}\n\n"

            "Are you sure you want to reset?",

            icon='warning'

        ):

            return



        self.log("Creating backup before reset...")

        backup = self.backup_existing_template()



        if backup:

            messagebox.showinfo(

                "Backup Created",

                f"Your data has been backed up to:\n{backup}")

        else:

            if not messagebox.askyesno(

                "Backup Failed",

                "Could not create backup. Continue anyway?",

                icon='warning'

            ):

                return



        try:

            FILENAME.unlink()

            self.log("Old template removed.")

        except Exception as e:

            messagebox.showerror("Error", f"Could not remove old template:\n{e}")

            return



        # Reset file_exists so generate_template / update_ui_state work correctly

        self.file_exists = False

        self.update_ui_state()

        self.generate_template()



    def rebuild_banded_rows(self):

        if not FILENAME.exists():

            messagebox.showerror("Error", "Template file not found! Generate the template first.")

            return

        self.btn_rebuild_banding.config(state=tk.DISABLED, text="⏳ Rebuilding�")

        threading.Thread(target=self._do_rebuild_banded_rows, daemon=True).start()



    def _do_rebuild_banded_rows(self):

        try:

            self._create_backup("before_rebuild_banding")

            self.log("Rebuilding banded rows on all sheets�")

            # ── Migrate old 'Achievement' column header → 'Achievement or Remarks' ──
            try:
                from openpyxl import load_workbook as _lw
                _wb = _lw(str(FILENAME))
                if 'Achievements' in _wb.sheetnames:
                    _ws = _wb['Achievements']
                    for _cell in _ws[1]:
                        if _cell.value == 'Achievement':
                            _cell.value = 'Achievement or Remarks'
                            self.root.after(0, lambda: self.log(
                                "🔄 Migrated column 'Achievement' → 'Achievement or Remarks'"))
                            break
                _wb.save(str(FILENAME))
                _wb.close()
            except Exception as _me:
                self.root.after(0, lambda: self.log(f"⚠️ Column migration skipped: {_me}"))

            # ── Add 'Skill Subject' sheet for old templates that pre-date it ──
            try:
                from openpyxl import load_workbook as _lw2
                _wb2 = _lw2(str(FILENAME))
                _has_skill = 'Skill Subject' in _wb2.sheetnames
                _wb2.close()
                if not _has_skill:
                    self.add_skill_subject_sheet()
                    self.root.after(0, lambda: self.log(
                        "✅ Added 'Skill Subject' sheet (missing from old template)"))
            except Exception as _se:
                self.root.after(0, lambda: self.log(f"⚠️ Could not add Skill Subject sheet: {_se}"))

            # ── Ensure Subject_Master last row shows 'Skill Subject' ──────────
            # All marks sheets and Subject_Combination reference Subject_Master
            # via formulas, so updating this one cell propagates everywhere.
            try:
                from openpyxl import load_workbook as _lw3
                _wb3 = _lw3(str(FILENAME))
                if 'Subject_Master' in _wb3.sheetnames:
                    _n = self.total_subjects.get()
                    _skill_row = 5 + _n
                    _note_row  = 6 + _n
                    _ws_sm = _wb3['Subject_Master']
                    _changed = False
                    # Set last subject name to 'Skill Subject'
                    if _ws_sm.cell(_skill_row, 2).value != 'Skill Subject':
                        _ws_sm.cell(_skill_row, 2).value = 'Skill Subject'
                        _changed = True
                    # Write/refresh the hint note below the last subject row
                    _note_txt = (
                        "\u24d8  'Skill Subject' name is system-managed and cannot be edited here.  "
                        "To set each student\u2019s actual skill subject name, fill column C of the "
                        "\u2018Skill Subject\u2019 sheet."
                    )
                    _nc = _ws_sm.cell(_note_row, 1, _note_txt)
                    _nc.font      = Font(name='Calibri', size=10, italic=True, color='4A3080')
                    _nc.fill      = PatternFill(start_color='EDE9F6', end_color='EDE9F6', fill_type='solid')
                    _nc.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
                    try:
                        _ws_sm.merge_cells(f'A{_note_row}:C{_note_row}')
                    except Exception:
                        pass  # already merged — safe to ignore
                    _ws_sm.row_dimensions[_note_row].height = 28
                    _wb3.save(str(FILENAME))
                    if _changed:
                        self.root.after(0, lambda: self.log(
                            "🔄 Updated Subject_Master: last subject set to 'Skill Subject'"))
                    else:
                        self.root.after(0, lambda: self.log(
                            "✅ Subject_Master: last subject already 'Skill Subject'"))
                _wb3.close()
            except Exception as _sme:
                self.root.after(0, lambda: self.log(f"⚠️ Could not update Subject_Master: {_sme}"))

            self.apply_final_styles(self.total_subjects.get())

            if self.subject_max_marks:

                self.apply_marks_sheet_validations(self.total_subjects.get(), self.subject_max_marks)

            self.root.after(0, lambda: self.log("✅ Banded rows rebuilt successfully!"))

            self.root.after(0, lambda: messagebox.showinfo(

                "Done", "Banded rows rebuilt!\n\nAlternating row colours have been restored on all sheets."))

        except Exception as e:

            err = str(e)

            self.root.after(0, lambda: self.log(f"❌ Rebuild failed: {err}"))

            self.root.after(0, lambda: messagebox.showerror("Error", f"Rebuild failed:\n{err}"))

        finally:

            self.root.after(0, lambda: self.btn_rebuild_banding.config(

                state=tk.NORMAL, text="🔁 Rebuild Banded Rows"))



    def generate_template(self):

        self.btn_generate.config(state=tk.DISABLED, text="Generating...")

        threading.Thread(target=self._generate_process, daemon=True).start()



    def _generate_process(self):

        try:

            total_subjects     = self.total_subjects.get()

            self.subject_names = [e.get() for e in self.subject_entries]
            # Ensure the last subject is always "Skill Subject" (read-only in GUI)
            if self.subject_names:
                self.subject_names[-1] = "Skill Subject"

            self.subject_max_marks = [e.get() for e in self.max_marks_entries]

            self.subject_col_width = self.calculate_column_width(self.subject_names)



            self.root.after(0, lambda: self.log(f"Starting generation with {total_subjects} subjects..."))

            self.create_base_template(total_subjects, self.subject_names, self.subject_max_marks)

            self.add_subject_master(total_subjects, self.subject_names, self.subject_max_marks)

            self.add_subject_combination(total_subjects)

            self.add_skill_subject_sheet()

            self.update_marks_sheet_headers(total_subjects)

            # apply_final_styles MUST run BEFORE apply_marks_sheet_validations.

            # apply_final_styles clears ALL CF and DV on every sheet (to prevent

            # stale-rule stacking).  If marks validations were applied first, they

            # would be wiped by that clear.  By running final_styles first and

            # marks validations last, the marks CF/DV are preserved in the file.

            self.apply_final_styles(total_subjects)

            self.apply_marks_sheet_validations(total_subjects, self.subject_max_marks)

            self.root.after(0, self.generation_complete)

        except Exception as e:

            self.root.after(0, lambda msg=str(e): self.show_error(msg))



    def show_error(self, message):

        messagebox.showerror("Error", message)

        self.log(f"Error: {message}")

        self.btn_generate.config(state=tk.NORMAL, text=GENERATE_TEMPLATE_LABEL)



    def generation_complete(self):

        self.btn_generate.config(state=tk.NORMAL, text=GENERATE_TEMPLATE_LABEL)

        self.log("Template generated successfully!")

        self.file_exists = True

        self.original_subject_count = self.total_subjects.get()

        self.update_ui_state()

        self.update_subject_fields()

        self.update_report_button_state()

        messagebox.showinfo("Success", f"Template generated!\n\nLocation: {FILENAME}")



    # �"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"�

    # Below: all original template/subject manipulation methods (unchanged)

    # �"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"�



    def update_all_subjects(self):

        if not FILENAME.exists():

            messagebox.showerror("Error", "Template not found! Generate template first.")

            return

        new_count = self.total_subjects.get()

        old_count = self.original_subject_count

        if new_count == old_count:

            self._update_subject_metadata_only()

            return

        has_data = self._check_existing_data()

        if has_data:

            action = "add" if new_count > old_count else "remove"

            diff   = abs(new_count - old_count)

            if new_count > old_count:

                msg = (f"Existing data detected!\n\nChanging from {old_count} to {new_count} subjects "

                       f"will {action} {diff} column(s).\n� Existing marks preserved\n� New columns added empty\n\nProceed?")

            else:

                msg = (f"⚠️ WARNING: Data Loss!\n\nChanging from {old_count} to {new_count} subjects "

                       f"will {action} {diff} column(s).\n� Subjects 1-{new_count} preserved\n"

                       f"� Subjects {new_count+1}-{old_count} DELETED\n\nProceed?")

            if not messagebox.askyesno("Confirm Structural Change", msg, icon='warning'):

                self.total_subjects.set(old_count)

                self.update_subject_fields()

                return

            self._migrate_subject_structure(old_count, new_count)

        else:

            self._regenerate_template(new_count)



    def _check_existing_data(self):

        try:

            wb = load_workbook(FILENAME, read_only=True, data_only=True)

            for sn in ['Marks in PWT-1', 'Marks in PWT-2', 'Half Yearly Exam']:

                if sn in wb.sheetnames:

                    ws = wb[sn]

                    for col in range(3, ws.max_column + 1):

                        if ws.cell(row=2, column=col).value not in (None, ''):

                            wb.close()

                            return True

            wb.close()

            return False

        except Exception:

            return False



    def _migrate_subject_structure(self, old_count, new_count):

        try:

            self.log(f"Migrating structure: {old_count} -> {new_count} subjects...")

            gc.collect()

            backup_dir = FILENAME.parent / 'backup'

            backup_dir.mkdir(exist_ok=True)

            stamp = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S")

            backup_path = backup_dir / f"{FILENAME.stem}_backup_{old_count}to{new_count}_{stamp}.xlsx"

            shutil.copy2(FILENAME, backup_path)

            self.log(f"✓ Backup: backup/{backup_path.name}")



            wb = load_workbook(FILENAME)

            self._update_subject_master_sheet(wb, old_count, new_count)

            for sn in ['Marks in PWT-1','Marks in PWT-2','Marks in PWT-3','Marks in PWT-4',

                       'T1 Practical-IA Marks','T2 Practical-IA Marks','Half Yearly Exam','Annual Exam']:

                if sn in wb.sheetnames:

                    self._migrate_marks_sheet(wb, sn, old_count, new_count)

            self._migrate_subject_combination(wb, old_count, new_count)

            self._rebuild_validations(wb, new_count)

            wb.save(FILENAME)

            wb.close()

            self.apply_final_styles(new_count)

            self.original_subject_count = new_count

            self.update_ui_state()

            self.update_report_button_state()

            self.log("✅ Migration completed!")

            messagebox.showinfo("Success", f"Updated to {new_count} subjects!\nBackup: {backup_path.name}")

        except Exception as e:

            self.log(f"❌ Migration failed: {e}")

            messagebox.showerror("Migration Error", str(e))



    def _update_subject_master_sheet(self, wb, old_count, new_count):

        ws = wb['Subject_Master']

        # Unmerge any merged ranges in the data area (row 6+) before reading
        # or writing cells.  The hint-note row written by a previous run is
        # merged across A:C; openpyxl represents B and C as read-only
        # MergedCell proxy objects, so we must unmerge first.
        for mr in list(ws.merged_cells.ranges):
            if mr.min_row >= 6:
                ws.unmerge_cells(str(mr))

        existing = []

        for i in range(old_count):

            r = 6 + i

            existing.append({

                'name': ws.cell(r, 2).value or f"Subject {i+1}",

                'max':  ws.cell(r, 3).value or 80

            })

        if new_count > old_count:

            for i in range(old_count, new_count):

                name = self.subject_entries[i].get() if i < len(self.subject_entries) else f"Subject {i+1}"

                mx   = self.max_marks_entries[i].get() if i < len(self.max_marks_entries) else '80'

                existing.append({'name': name, 'max': int(mx) if mx.isdigit() else 80})

        else:

            existing = existing[:new_count]

        # Ensure the last subject is always "Skill Subject"
        if existing:
            existing[-1]['name'] = 'Skill Subject'

        brd = Border(left=Side(style='thin',color='B4B4B4'), right=Side(style='thin',color='B4B4B4'),

                     top=Side(style='thin',color='B4B4B4'),  bottom=Side(style='thin',color='B4B4B4'))

        for r in range(6, 26):

            for c in range(1, 4):

                ws.cell(r, c).value  = None

                ws.cell(r, c).border = Border()



        for i, s in enumerate(existing):

            r = 6 + i

            ws.cell(r, 1, f"SUBJ{i+1:02d}")

            ws.cell(r, 2, s['name'])

            ws.cell(r, 3, s['max'])

            for c in range(1, 4):

                ws.cell(r, c).border = brd

                ws.cell(r, c).alignment = Alignment(horizontal='center' if c != 2 else 'left', vertical='center')

                if c == 1: ws.cell(r, c).font = Font(bold=True, color='4472C4')

                if c == 3: ws.cell(r, c).font = Font(bold=True)

        # Re-add the hint note below the new last subject row
        note_row = 6 + new_count
        note_txt = (
            "\u24d8  'Skill Subject' name is system-managed and cannot be edited here.  "
            "To set each student\u2019s actual skill subject name, fill column C of the "
            "\u2018Skill Subject\u2019 sheet."
        )
        nc = ws.cell(note_row, 1, note_txt)
        nc.font      = Font(name='Calibri', size=10, italic=True, color='4A3080')
        nc.fill      = PatternFill(start_color='EDE9F6', end_color='EDE9F6', fill_type='solid')
        nc.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        ws.cell(note_row, 2).value = None
        ws.cell(note_row, 3).value = None
        ws.merge_cells(f'A{note_row}:C{note_row}')
        ws.row_dimensions[note_row].height = 28



    def _migrate_marks_sheet(self, wb, sheet_name, old_count, new_count):

        ws = wb[sheet_name]

        sc = 3

        if new_count > old_count:

            ws.insert_cols(sc + old_count, new_count - old_count)

        elif new_count < old_count:

            ws.delete_cols(sc + new_count, old_count - new_count)



        hf    = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")

        hfont = Font(bold=True, color="FFFFFF", size=11)

        band  = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

        cal   = Alignment(horizontal='center', vertical='center', wrap_text=True)

        brd   = Border(left=Side(style='thin'), right=Side(style='thin'),

                       top=Side(style='thin'), bottom=Side(style='thin'))

        locked   = Protection(locked=True)

        unlocked = Protection(locked=False)



        n = self.total_students.get()

        for i in range(new_count):

            col = sc + i

            c = ws.cell(1, col)

            c.value = f"=Subject_Master!B{6+i}"

            c.font, c.fill, c.alignment, c.border, c.protection = hfont, hf, cal, brd, locked

            for row in range(2, n + 2):

                dc = ws.cell(row, col)

                dc.border, dc.alignment, dc.protection = brd, cal, unlocked

                dc.fill = band if row % 2 == 0 else PatternFill()

            ws.column_dimensions[get_column_letter(col)].width = self.subject_col_width



    def _migrate_subject_combination(self, wb, old_count, new_count):

        ws = wb['Subject_Combination']

        sc = 3

        n = self.total_students.get()

        existing_choices = {}

        if new_count < old_count:

            for row in range(5, 5 + n):

                existing_choices[row] = {

                    ci: self._normalize_choice_mark(ws.cell(row, sc+ci).value)

                    for ci in range(min(old_count, new_count))

                }

        if new_count > old_count:

            ws.insert_cols(sc + old_count, new_count - old_count)

        elif new_count < old_count:

            ws.delete_cols(sc + new_count, old_count - new_count)

        for i in range(new_count):

            col = sc + i

            ws.cell(4, col, f"=Subject_Master!B{6+i}")

            for row in range(5, 5 + n):

                v = existing_choices.get(row, {}).get(i, OPTED_MARK) if new_count < old_count else OPTED_MARK

                ws.cell(row, col, v).alignment = Alignment(horizontal='center')



    def _rebuild_validations(self, wb, total_subjects):

        n = self.total_students.get()

        for ws in wb.worksheets:

            if ws.data_validations:

                ws.data_validations.dataValidation = []

        if 'Subject_Combination' in wb.sheetnames:

            ws_c = wb['Subject_Combination']

            tv = DataValidation(type="list", formula1=f'"{OPTED_MARK},{NOT_OPTED_MARK}"', allow_blank=False)

            tv.error, tv.errorTitle = f"Select '{OPTED_MARK}' or '{NOT_OPTED_MARK}'", "Invalid Selection"

            ws_c.add_data_validation(tv)

            for i in range(total_subjects):

                cl = get_column_letter(3 + i)

                for row in range(5, 5 + n):

                    cell = ws_c.cell(row, 3 + i)

                    normalized = self._normalize_choice_mark(cell.value)

                    if normalized != cell.value:

                        cell.value = normalized

                tv.add(f'{cl}5:{cl}{4+n}')

            lcl = get_column_letter(2 + total_subjects)

            ws_c.conditional_formatting = type(ws_c.conditional_formatting)()

            gf  = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')

            rf  = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')

            ws_c.conditional_formatting.add(f'C5:{lcl}{4+n}',

                CellIsRule(operator='equal', formula=[f'"{OPTED_MARK}"'], fill=gf, font=Font(color='006100', bold=True, size=12)))

            ws_c.conditional_formatting.add(f'C5:{lcl}{4+n}',

                CellIsRule(operator='equal', formula=[f'"{NOT_OPTED_MARK}"'], fill=rf, font=Font(color='9C0006', bold=True, size=12)))

        for i in range(total_subjects):

            mx = wb['Subject_Master'].cell(6+i, 3).value or 80

            self._update_subject_validations(wb, i, int(mx))



    def _update_subject_metadata_only(self):

        try:

            self._create_backup("before_update_subjects")

            wb = load_workbook(FILENAME)

            for i in range(self.total_subjects.get()):

                name = self.subject_entries[i].get().strip()

                mx   = self.max_marks_entries[i].get().strip()

                if not mx.isdigit(): continue

                wb['Subject_Master'].cell(6+i, 2, name)

                wb['Subject_Master'].cell(6+i, 3, int(mx))

                self._update_subject_validations(wb, i, int(mx))

            wb.save(FILENAME)

            wb.close()

            self.apply_final_styles(self.total_subjects.get())

            self.log("✅ Subject details updated!")

            messagebox.showinfo("Success", "All subject details updated!")

        except Exception as e:

            messagebox.showerror("Update Error", str(e))



    def _regenerate_template(self, count):

        self.subject_names     = [e.get() for e in self.subject_entries]

        self.subject_max_marks = [e.get() for e in self.max_marks_entries]

        if FILENAME.exists():

            os.remove(FILENAME)

        self.create_base_template(count, self.subject_names, self.subject_max_marks)

        self.add_subject_master(count, self.subject_names, self.subject_max_marks)

        self.add_subject_combination(count)

        self.update_marks_sheet_headers(count)

        # IMPORTANT: apply_final_styles first (clears all CF/DV),

        # then apply_marks_sheet_validations last (adds marks CF/DV that must persist).

        self.apply_final_styles(count)

        self.apply_marks_sheet_validations(count, self.subject_max_marks)

        self.original_subject_count = count

        self.file_exists = True

        self.update_ui_state()



    def create_base_template(self, total_subjects, subject_names, subject_max_marks):

        if FILENAME.exists():

            os.remove(FILENAME)

        theory_marks = [int(m) if m.isdigit() else 80 for m in subject_max_marks]

        marks_sheets = ['Marks in PWT-1','Marks in PWT-2','Marks in PWT-3','Marks in PWT-4',

                        'T1 Practical-IA Marks','T2 Practical-IA Marks','Half Yearly Exam','Annual Exam']

        for sk in marks_sheets:

            if sk in SHEET_CONFIG:

                SHEET_CONFIG[sk]['cols'] = subject_names



        with pd.ExcelWriter(FILENAME, engine='openpyxl') as writer:

            pd.DataFrame(SCHOOL_DATA).to_excel(writer, sheet_name='SCHOOL INFO', index=False)

            n = self.total_students.get()

            student_rows = SAMPLE_STUDENTS.copy()

            for i in range(SAMPLE_COUNT + 1, n + 1):

                student_rows.append({'Roll':i,'Name':'','FatherName':'','MotherName':'','DOB':'','AparId':''})

            pd.DataFrame(student_rows).to_excel(writer, sheet_name='STUDENT INFO', index=False)



            for sheet_name, rules in SHEET_CONFIG.items():

                roll_col = [f"=IF('STUDENT INFO'!A{i+2}<>\"\", 'STUDENT INFO'!A{i+2}, \"\")" for i in range(n)]

                name_col = [f"=IF('STUDENT INFO'!B{i+2}<>\"\", 'STUDENT INFO'!B{i+2}, \"\")" for i in range(n)]

                data = {'Roll': roll_col, 'Name': name_col}

                for col in rules['cols']:

                    if sheet_name == 'Bagless Days':

                        sample = ['YES'] * 5

                    elif sheet_name == 'Attendance':

                        sample = [200]*5 if 'Total' in col else [180,190,185,170,195]

                    elif sheet_name == 'Achievements':

                        sample = ['Class Monitor\nFirst in Debate','Sports Captain\nNilgiri House Captain','Best Artist\nFirst in Science Quiz','N/A','Choir Leader']

                    elif sheet_name == 'Co-Scholastic':

                        sample = ['A','B','A','B','C']

                    elif sheet_name == 'General Studies':

                        sample = ['A1','B1','A2','B2','C1']

                    elif rules['type'] == 'numeric':

                        if 'PWT' in sheet_name:

                            sample = [random.randint(24, 40) for _ in range(5)]

                        elif 'Half Yearly' in sheet_name or 'Annual' in sheet_name:

                            sample = [random.randint(int(t*0.6), t) for t in theory_marks[:5]]

                        elif 'Practical-IA' in sheet_name:

                            pm = [100-t for t in theory_marks]

                            sample = [random.randint(int(p*0.6), p) if p > 0 else 0 for p in pm[:5]]

                        else:

                            mx = rules.get('max', 100)

                            sample = [random.randint(int(mx*0.6), mx) for _ in range(5)]

                    elif rules['type'] == 'list':

                        sample = ['A','B','A','B','A']

                    else:

                        sample = ['']*5

                    data[col] = sample + [''] * (n - SAMPLE_COUNT)

                pd.DataFrame(data).to_excel(writer, sheet_name=sheet_name, index=False)



    def add_subject_master(self, total_subjects, subject_names, max_marks_list):

        wb = load_workbook(FILENAME)

        ws = wb.create_sheet(title="Subject_Master", index=2)

        colors = {'hb':'1F4E78','hf':'FFFFFF','ac':'4472C4','br':'B4B4B4'}

        ws['A1'] = "SUBJECT MASTER TEMPLATE"

        ws['A1'].font = Font(name='Calibri', size=16, bold=True, color=colors['hb'])

        ws.merge_cells('A1:C1')

        ws['A3'] = "Instructions: Set Theory Max Marks (0-100). Practical Max = 100 - Theory Max."

        ws['A3'].font = Font(name='Calibri', size=11, italic=True, color='666666')

        ws.merge_cells('A3:E3')

        brd = Border(left=Side(style='thin',color=colors['br']),right=Side(style='thin',color=colors['br']),

                     top=Side(style='thin',color=colors['br']),bottom=Side(style='thin',color=colors['br']))

        for ci, h in enumerate(['Subject Code','Subject Name','Theory Max Marks'], 1):

            c = ws.cell(5, ci, h)

            c.font      = Font(name='Calibri',size=11,bold=True,color=colors['hf'])

            c.fill      = PatternFill(start_color=colors['hb'],end_color=colors['hb'],fill_type='solid')

            c.alignment = Alignment(horizontal='center',vertical='center',wrap_text=True)

            c.border    = brd

        for i in range(1, total_subjects+1):

            r = 5 + i

            ws.cell(r,1, f"SUBJ{i:02d}").font = Font(bold=True, color=colors['ac'])

            ws.cell(r,1).alignment = Alignment(horizontal='center')

            ws.cell(r,2, subject_names[i-1])

            ws.cell(r,2).alignment = Alignment(vertical='center', wrap_text=True)

            mx = int(max_marks_list[i-1]) if max_marks_list[i-1].isdigit() else 80

            ws.cell(r,3, mx).font = Font(bold=True)

            ws.cell(r,3).alignment = Alignment(horizontal='center', vertical='center')

            for c in range(1,4): ws.cell(r,c).border = brd

        dv = DataValidation(type="whole",operator="between",formula1=0,formula2=100,allow_blank=False)

        dv.error, dv.errorTitle = "Theory Max must be 0-100", "Invalid"

        ws.add_data_validation(dv)

        dv.add(f'C6:C{5+total_subjects}')

        ws.column_dimensions['A'].width = 15

        ws.column_dimensions['B'].width = max(35, self.subject_col_width)

        ws.column_dimensions['C'].width = 18

        # ── Skill Subject hint note ───────────────────────────────────────────
        note_row = 6 + total_subjects
        note_txt = (
            "\u24d8  'Skill Subject' name is system-managed and cannot be edited here.  "
            "To set each student\u2019s actual skill subject name, fill column C of the "
            "\u2018Skill Subject\u2019 sheet."
        )
        nc = ws.cell(note_row, 1, note_txt)
        nc.font      = Font(name='Calibri', size=10, italic=True, color='4A3080')
        nc.fill      = PatternFill(start_color='EDE9F6', end_color='EDE9F6', fill_type='solid')
        nc.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        ws.merge_cells(f'A{note_row}:C{note_row}')
        ws.row_dimensions[note_row].height = 28

        wb.save(FILENAME)

        wb.close()



    def add_skill_subject_sheet(self):
        """Add the 'Skill Subject' sheet to the template workbook.

        This sheet stores each student's individual skill subject name (e.g.
        'Information Technology', 'AI').  The data in this sheet is used at
        report-card generation time to replace the generic 'Skill Subject'
        label with each student's actual opted skill name.

        Safe to call on old templates that do not yet have this sheet — the
        sheet is simply inserted after Subject_Combination (or at the end).
        If the sheet already exists the method returns immediately.
        """
        wb = load_workbook(FILENAME)

        if 'Skill Subject' in wb.sheetnames:
            wb.close()
            return

        n = self.total_students.get()

        # Position: right after Subject_Combination if it exists
        pos = len(wb.sheetnames)
        if 'Subject_Combination' in wb.sheetnames:
            pos = wb.sheetnames.index('Subject_Combination') + 1

        ws = wb.create_sheet(title='Skill Subject', index=pos)

        hb_color = '1F4E78'
        hf_color = 'FFFFFF'
        hdr_fill = PatternFill(start_color=hb_color, end_color=hb_color, fill_type='solid')
        hdr_font = Font(name='Calibri', bold=True, color=hf_color, size=11)
        hdr_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
        brd = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin'),
        )

        headers = ['Roll', 'Name', 'Skill Subject Name']
        col_widths = [6, 25, 35]
        for ci, (hdr, w) in enumerate(zip(headers, col_widths), start=1):
            c = ws.cell(1, ci, hdr)
            c.font = hdr_font
            c.fill = hdr_fill
            c.alignment = hdr_align
            c.border = brd
            ws.column_dimensions[get_column_letter(ci)].width = w

        # Instruction comment on header
        ws['C1'].comment = Comment(
            'Enter the skill subject name for each student\n'
            'e.g. Information Technology, AI, Data Science',
            'ReportCard'
        )

        samples = ['IT', 'AI', 'Data Science', 'IT', 'AI']
        band = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
        no_fill = PatternFill(fill_type=None)
        data_font = Font(name='Calibri', size=11)
        cal = Alignment(horizontal='center', vertical='center')
        left_align = Alignment(horizontal='left', vertical='center')

        for i in range(1, n + 1):
            r = i + 1
            row_fill = band if r % 2 == 0 else no_fill
            # Roll (formula-linked)
            c_roll = ws.cell(r, 1, f"=IF('STUDENT INFO'!A{i+1}<>\"\", 'STUDENT INFO'!A{i+1}, \"\")")
            c_roll.alignment = cal
            c_roll.fill = row_fill
            c_roll.font = data_font
            c_roll.border = brd
            # Name (formula-linked)
            c_name = ws.cell(r, 2, f"=IF('STUDENT INFO'!B{i+1}<>\"\", 'STUDENT INFO'!B{i+1}, \"\")")
            c_name.alignment = left_align
            c_name.fill = row_fill
            c_name.font = data_font
            c_name.border = brd
            # Skill Subject Name (editable)
            skill_val = samples[i - 1] if i <= len(samples) else ''
            c_skill = ws.cell(r, 3, skill_val)
            c_skill.alignment = left_align
            c_skill.fill = row_fill
            c_skill.font = data_font
            c_skill.border = brd

        wb.save(FILENAME)
        wb.close()



    def add_subject_combination(self, total_subjects):

        wb = load_workbook(FILENAME)

        TICK, CROSS = OPTED_MARK, NOT_OPTED_MARK

        ws = wb.create_sheet(title="Subject_Combination", index=3)

        colors = {'hb':'1F4E78','hf':'FFFFFF','br':'B4B4B4'}

        ws['A1'] = "STUDENT SUBJECT COMBINATION SHEET"

        ws['A1'].font = Font(name='Calibri',size=16,bold=True,color=colors['hb'])

        ws.merge_cells('A1:B1')

        ws['A2'] = f"Instructions: Select '{TICK}' (Opted) or '{CROSS}' (Not Opted)"

        ws['A2'].font = Font(name='Calibri',size=11,italic=True,color='666666')

        ws.merge_cells('A2:C2')

        ws.cell(4,1,"Roll No"); ws.cell(4,2,"Student Name")

        brd = Border(left=Side(style='thin',color=colors['br']),right=Side(style='thin',color=colors['br']),

                     top=Side(style='thin',color=colors['br']),bottom=Side(style='thin',color=colors['br']))

        for i in range(1,total_subjects+1):

            c = ws.cell(4, 2+i, f"=Subject_Master!B{5+i}")

            c.font, c.alignment = Font(bold=True,size=10), Alignment(horizontal='center',vertical='center',wrap_text=True)

        for col in range(1, 3+total_subjects):

            c = ws.cell(4, col)

            c.fill   = PatternFill(start_color=colors['hb'],end_color=colors['hb'],fill_type='solid')

            c.font   = Font(color='FFFFFF',bold=True)

            c.border = brd

        tv = DataValidation(type="list",formula1=f'"{TICK},{CROSS}"',allow_blank=False)

        tv.error, tv.errorTitle = f"Select '{TICK}' or '{CROSS}'", "Invalid"

        ws.add_data_validation(tv)

        n = self.total_students.get()

        for i in range(1, n+1):

            r = 4 + i

            ws.cell(r,1, f"=IF('STUDENT INFO'!A{i+1}<>\"\", 'STUDENT INFO'!A{i+1}, \"\")").alignment = Alignment(horizontal='center')

            ws.cell(r,2, f"=IF('STUDENT INFO'!B{i+1}<>\"\", 'STUDENT INFO'!B{i+1}, \"\")")

            for si in range(1,total_subjects+1):

                sc = 2 + si

                ws.cell(r,sc, TICK).alignment = Alignment(horizontal='center')

                ws.cell(r,sc).border = brd

                tv.add(f'{get_column_letter(sc)}{r}')

        gf = PatternFill(start_color='C6EFCE',end_color='C6EFCE',fill_type='solid')

        rf = PatternFill(start_color='FFC7CE',end_color='FFC7CE',fill_type='solid')

        lc = get_column_letter(2+total_subjects)

        ws.conditional_formatting.add(f'C5:{lc}{4+n}',

            CellIsRule(operator='equal',formula=[f'"{TICK}"'],fill=gf,font=Font(color='006100',bold=True,size=12)))

        ws.conditional_formatting.add(f'C5:{lc}{4+n}',

            CellIsRule(operator='equal',formula=[f'"{CROSS}"'],fill=rf,font=Font(color='9C0006',bold=True,size=12)))

        locked, unlocked = Protection(locked=True), Protection(locked=False)

        for ri in range(5, 5+n):

            ws.cell(ri,1).protection = locked

            ws.cell(ri,2).protection = locked

            for si in range(1,total_subjects+1):

                ws.cell(ri, 2+si).protection = unlocked

        ws.protection.sheet = True

        ws.protection.password = '1234'

        ws.column_dimensions['A'].width = 12

        ws.column_dimensions['B'].width = 25

        for i in range(1, total_subjects+1):

            ws.column_dimensions[get_column_letter(2+i)].width = self.subject_col_width

        ws.freeze_panes = 'C5'

        wb.save(FILENAME)

        wb.close()



    def update_marks_sheet_headers(self, total_subjects):

        wb = load_workbook(FILENAME)

        for sn in ['Marks in PWT-1','Marks in PWT-2','Marks in PWT-3','Marks in PWT-4',

                   'T1 Practical-IA Marks','T2 Practical-IA Marks','Half Yearly Exam','Annual Exam']:

            if sn not in wb.sheetnames: continue

            ws = wb[sn]

            for i in range(1, total_subjects+1):

                c = ws.cell(1, 2+i, f"=Subject_Master!B{5+i}")

                c.font      = Font(bold=True,color="FFFFFF")

                c.alignment = Alignment(horizontal='center',vertical='center',wrap_text=True)

        wb.save(FILENAME)

        wb.close()



    def apply_marks_sheet_validations(self, total_subjects, subject_max_marks):

        wb = load_workbook(FILENAME)

        theory_marks = [int(m) if m.isdigit() else 80 for m in subject_max_marks]

        for i in range(total_subjects):

            self._update_subject_validations(wb, i, theory_marks[i])

        wb.save(FILENAME)

        wb.close()



    def _update_subject_validations(self, wb, subject_idx, theory_max):

        TICK, CROSS = OPTED_MARK, NOT_OPTED_MARK

        colors = {'dc':'D9D9D9','df':'808080','br':'B4B4B4','wn':'FFFF00'}

        theory_sheets    = ['Half Yearly Exam', 'Annual Exam']

        practical_sheets = ['T1 Practical-IA Marks', 'T2 Practical-IA Marks']

        fixed_max        = {

            'Marks in PWT-1': 40, 'Marks in PWT-2': 40,

            'Marks in PWT-3': 40, 'Marks in PWT-4': 40,

        }

        col  = 2 + (subject_idx + 1)

        cl   = get_column_letter(col)

        prac = 100 - theory_max



        for sn in list(fixed_max.keys()) + theory_sheets + practical_sheets:

            if sn not in wb.sheetnames:

                continue

            ws  = wb[sn]

            rng = f'{cl}2:{cl}{self.total_students.get()+1}'

            is_t = sn in theory_sheets

            is_p = sn in practical_sheets



            # �"��"� Range limit for this sheet �"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"�

            if is_t:

                mx_ref    = f'Subject_Master!$C${6 + subject_idx}'

                range_txt = f"0-{theory_max}"

                type_lbl  = "Theory"

            elif is_p:

                mx_ref    = f'(100-Subject_Master!$C${6 + subject_idx})'

                range_txt = f"0-{prac}"

                type_lbl  = "Practical"

            else:

                mx_ref    = str(fixed_max[sn])

                range_txt = f"0-{fixed_max[sn]}"

                type_lbl  = "PWT"



            # ── CF PRIORITY ORDER (first added = highest priority in Excel) ──
            #   1. Invalid value highlight (red)  <- FIRST = HIGHEST PRIORITY
            #   2. Not-opted cell warning (orange) <- second
            #   3. Not-opted cell grey layout     <- third
            #   4. Banded rows (blue)             <- LAST = LOWEST (added after DV below)
            # This ensures paste-invalid values are always RED on every row.

            # ── Step 1: Invalid-value CF (HIGHEST PRIORITY — added first) ──

            iv_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')

            iv_font = Font(color='9C0006', bold=True)

            cf_inv_f = (

                f'=AND(NOT(ISBLANK({cl}2)),'

                f'UPPER({cl}2)<>"NA",UPPER({cl}2)<>"AB",'

                f'OR(NOT(ISNUMBER({cl}2)),{cl}2<0,{cl}2>{mx_ref}))'

            )

            if len(cf_inv_f) <= 255:

                ws.conditional_formatting.add(

                    rng,

                    FormulaRule(formula=[cf_inv_f], fill=iv_fill, font=iv_font, stopIfTrue=True)

                )

            # ── Step 2: Not-opted CFs (medium priority) ──

            ws.conditional_formatting.add(rng, FormulaRule(

                formula=[f'AND(Subject_Combination!{cl}5="{CROSS}",{cl}2<>"")'],

                fill=PatternFill(start_color=colors['wn'], end_color=colors['wn'], fill_type='solid'),

                font=Font(color='FF0000', bold=True), stopIfTrue=True))

            ws.conditional_formatting.add(rng, FormulaRule(

                formula=[f'Subject_Combination!{cl}5="{CROSS}"'],

                fill=PatternFill(start_color=colors['dc'], end_color=colors['dc'], fill_type='solid'),

                font=Font(color=colors['df'], italic=True),

                border=Border(

                    left=Side(style='thin', color=colors['br']),

                    right=Side(style='thin', color=colors['br']),

                    top=Side(style='thin', color=colors['br']),

                    bottom=Side(style='thin', color=colors['br'])),

                stopIfTrue=False))

            # ── Step 3: Remove any old DV on this column ──
            # �"��"� Remove any old DV on this column �"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"�

            if ws.data_validations:

                ws.data_validations.dataValidation = [

                    dv for dv in ws.data_validations.dataValidation

                    if cl not in str(dv.sqref)]



            # �"��"� Validation formula �"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"��"�

            # Accepts: numeric mark in range  OR  "NA"  OR  "AB"

            # (only when subject is opted ✓; blank always allowed)

            #

            # Excel hard limits kept strictly:

            #   formula1  ≤ 255 chars

            #   promptTitle ≤ 32 chars  |  prompt ≤ 255 chars

            #   errorTitle  ≤ 32 chars  |  error  ≤ 255 chars

            #   NO newline characters anywhere in DV strings

            # FIX (Issue 1 & 3): The '=' prefix is REQUIRED by Excel for the custom

            # formula to be evaluated on both typed AND pasted values.

            # Without it, pasted content bypasses validation silently.

            formula = (

                f'=AND('

                  f'Subject_Combination!{cl}5="{TICK}",'

                  f'OR('

                    f'AND(ISNUMBER({cl}2),{cl}2>=0,{cl}2<={mx_ref}),'

                    f'UPPER({cl}2)="NA",'

                    f'UPPER({cl}2)="AB"'

                  f')'

                f')'

            )



            # promptTitle ≤ 32 chars

            p_title = f"{type_lbl} Marks Entry"           # max 22 chars



            # prompt ≤ 255 chars, no \n

            p_body  = (

                f"Enter {type_lbl} marks ({range_txt}). "

                f"Special: NA = Not Applicable; AB = Absent (0 marks). "

                f"Type directly - do NOT paste values."

            )                                              # ~120 chars



            # errorTitle ≤ 32 chars

            e_title = "Invalid Entry"                      # 13 chars



            # error ≤ 255 chars, no \n

            e_body  = (

                f"Allowed: a number {range_txt}, "

                f"NA (Not Applicable, excluded from %), "

                f"or AB (Absent, scores 0). "

                f"Do NOT paste - type the value directly. "

                f"Also check subject is opted (tick) in Subject_Combination."

            )                                              # ~190 chars



            dv = DataValidation(type="custom", formula1=formula, allow_blank=True)

            dv.showInputMessage = True

            dv.showErrorMessage = True

            dv.promptTitle = p_title

            dv.prompt      = p_body

            dv.errorTitle  = e_title

            dv.error       = e_body



            ws.add_data_validation(dv)

            dv.add(rng)

            # \u2500\u2500 Step 4: Banding CF (LOWEST PRIORITY \u2014 added last) \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500

            # Banding is added here AFTER invalid+not-opted CFs so it has lowest

            # priority. Invalid red fill will override banding blue on every row.

            n_rows  = self.total_students.get()

            last_col = get_column_letter(ws.max_column)

            # Banding is applied as direct cell fill (in apply_final_styles loop above).

            # CF invalid-highlight always overrides direct cell fill in Excel,

            # so red will always win on blue banded rows.



    def apply_final_styles(self, total_subjects):

        wb    = load_workbook(FILENAME)

        locked, unlocked = Protection(locked=True), Protection(locked=False)

        hf        = PatternFill(start_color="4472C4",end_color="4472C4",fill_type="solid")

        hfont     = Font(bold=True,color="FFFFFF",size=11)

        band      = PatternFill(start_color="D9E1F2",end_color="D9E1F2",fill_type="solid")

        no_fill   = PatternFill(fill_type=None)   # clears any stale cell colour on odd rows

        data_font = Font(name='Calibri', size=11) # clears any stale bold/colour on data cells

        cal        = Alignment(horizontal='center', vertical='center', wrap_text=True)

        left_align = Alignment(horizontal='left',   vertical='center', wrap_text=True)

        top_left_align = Alignment(horizontal='left', vertical='top', wrap_text=True)

        brd   = Border(left=Side(style='thin'),right=Side(style='thin'),

                       top=Side(style='thin'),bottom=Side(style='thin'))

        from openpyxl.cell.cell import MergedCell as _MergedCell



        def _configure_sheet_protection(ws, protect_sheet):

            ws.protection.sheet = False

            if not protect_sheet:

                return



            ws.protection.sheet = True

            ws.protection.password = '1234'

            ws.protection.enable()

            ws.protection.objects = True

            ws.protection.scenarios = True

            ws.protection.formatCells = True

            ws.protection.formatColumns = True

            ws.protection.formatRows = True

            ws.protection.insertColumns = True

            ws.protection.insertRows = True

            ws.protection.insertHyperlinks = True

            ws.protection.deleteColumns = True

            ws.protection.deleteRows = True

            ws.protection.sort = True

            ws.protection.autoFilter = True

            ws.protection.pivotTables = True

            ws.protection.selectLockedCells = False

            ws.protection.selectUnlockedCells = False



        for ws_name in wb.sheetnames:

            ws = wb[ws_name]

            mc, mr = ws.max_column, ws.max_row

            header_rows = [1]

            if ws_name == 'Subject_Combination': header_rows = [1,4]

            elif ws_name == 'Subject_Master':    header_rows = [1,5]

            left_align_columns = set()



            for ci in range(1, mc+1):

                cl = get_column_letter(ci)

                hv = str(ws.cell(1,ci).value or "")

                cv = str(ws.cell(2,ci).value or "")

                w  = max(max(len(hv),len(cv))+5, 15)

                if ws_name == 'SCHOOL INFO':
                    w = 50

                elif ws_name == 'STUDENT INFO':
                    # A=Roll, B=Name, C=FatherName, D=MotherName, E=DOB, F=AparId
                    si_widths = {1: 8, 2: 30, 3: 28, 4: 28, 5: 15, 6: 22}
                    w = si_widths.get(ci, 15)

                elif ws_name == 'Subject_Master':
                    w = 15 if ci==1 else (max(35,self.subject_col_width) if ci==2 else 18)

                elif ws_name == 'Subject_Combination':
                    w = 12 if ci==1 else (25 if ci==2 else self.subject_col_width)

                elif ws_name == 'Achievements':
                    # Achievement column (col 3) needs wide width for multi-line entries
                    w = 8 if ci==1 else (30 if ci==2 else 60)

                elif ws_name == 'Skill Subject':
                    w = 6 if ci==1 else (25 if ci==2 else 35)

                else:
                    w = 30 if ci==2 else self.subject_col_width

                ws.column_dimensions[cl].width = w



            for header_row in header_rows:

                for ci in range(1, mc + 1):

                    header_text = str(ws.cell(header_row, ci).value or "").strip().lower()

                    if header_text in {

                        "name",

                        "student name",

                        "fathername",

                        "mothername",

                        "father name",

                        "mother name",

                        "father's name",

                        "mother's name",

                    }:

                        left_align_columns.add(ci)



            for ri, row in enumerate(ws.iter_rows(min_row=1,max_row=mr,min_col=1,max_col=mc), start=1):

                for cell in row:

                    # MergedCell proxy objects (non-top-left cells of a merged
                    # range) are read-only — skip them entirely.
                    if isinstance(cell, _MergedCell):
                        continue

                    cell.border = brd

                    if ws_name == 'Subject_Combination' and ri >= 5 and cell.column > 2:

                        normalized = self._normalize_choice_mark(cell.value)

                        if normalized != cell.value:

                            cell.value = normalized

                    # Achievement data cells use top-left so multi-line entries read from the top.
                    if ws_name == 'Achievements' and ri not in header_rows and cell.column >= 3:
                        cell.alignment = top_left_align
                    else:
                        cell.alignment = left_align if ri not in header_rows and cell.column in left_align_columns else cal

                    if ri in header_rows:

                        cell.fill, cell.font, cell.protection = hf, hfont, locked

                    else:

                        # Apply band fill as DIRECT cell fill (even rows = blue, odd = white).
                        # Odd rows are explicitly set to no_fill so ANY stale colour
                        # (yellow highlight, custom paint, etc.) is completely removed.
                        # CF invalid-highlight ALWAYS overrides cell-level fill in Excel,
                        # so red invalid CF will always win regardless of row colour.

                        cell.fill = band if ri % 2 == 0 else no_fill

                        # Reset font on every data cell so stale bold / coloured fonts are cleared.

                        cell.font = data_font

                        if ws_name == 'Subject_Combination':

                            cell.protection = unlocked if cell.column > 2 else locked

                        elif ws_name in ['SCHOOL INFO', 'STUDENT INFO']:

                            cell.protection = unlocked

                        elif ws_name == 'Subject_Master':
                            # Lock only the last subject's name cell (col B) so
                            # users cannot rename the Skill Subject in Excel.
                            _skill_name_row = 5 + total_subjects
                            if ri == _skill_name_row and cell.column == 2:
                                cell.protection = locked
                                cell.fill = PatternFill(
                                    start_color='EDE9F6', end_color='EDE9F6',
                                    fill_type='solid')
                                cell.font = Font(
                                    name='Calibri', size=11,
                                    color='4A3080', italic=True)
                            else:
                                cell.protection = unlocked

                        else:

                            cell.protection = locked if cell.column <= 2 else unlocked



            # FIX (Issue 2): Clear ALL stale CF rules AND Data Validations before re-adding.

            # Without clearing DVs, every call to apply_final_styles() (via Rebuild

            # Banded Rows or auto-fill) stacks duplicate DV rules that cause

            # validation to stop working or behave inconsistently.

            ws.conditional_formatting = type(ws.conditional_formatting)()

            ws.data_validations.dataValidation = []

            # ═ CF Priority: invalid-value highlight (Rule 1, high) then banding (Rule 2, low) ═

            # Rule 1: STUDENT INFO field-level invalid highlight (DOB + APAAR)

            if ws_name == 'STUDENT INFO':

                n  = self.total_students.get()

                iv = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')

                if_ = Font(color='9C0006', bold=True)

                # DOB (col E): invalid if not blank AND not valid DD.MM.YYYY

                dob_cf = (

                    '=AND(NOT(ISBLANK(E2)),'

                    'NOT(AND(LEN(E2)=10,MID(E2,3,1)=".",MID(E2,6,1)=".",'

                    'IFERROR(DAY(DATE(RIGHT(E2,4),MID(E2,4,2),LEFT(E2,2)))=--LEFT(E2,2),FALSE),'

                    'IFERROR(MONTH(DATE(RIGHT(E2,4),MID(E2,4,2),LEFT(E2,2)))=--MID(E2,4,2),FALSE))))'

                )

                ws.conditional_formatting.add(

                    f'E2:E{n+1}',

                    FormulaRule(formula=[dob_cf], fill=iv, font=if_, stopIfTrue=True)

                )

                # APAAR (col F): invalid if not blank AND not exactly 12 numeric digits

                apar_cf = f'=AND(NOT(ISBLANK(F2)),OR(LEN(F2&"")<>12,ISERROR(VALUE(F2&""))))'

                ws.conditional_formatting.add(

                    f'F2:F{n+1}',

                    FormulaRule(formula=[apar_cf], fill=iv, font=if_, stopIfTrue=True)

                )

            # Rule 2: Banded rows

            # MARKS SHEETS (PWT, Half Yearly, etc.) get their banding added LAST

            # inside _update_subject_validations (after per-column invalid/not-opted CFs)

            # so that banding has the LOWEST CF priority and invalid red shows through.

            marks_sheets = {

                'Marks in PWT-1','Marks in PWT-2','Marks in PWT-3','Marks in PWT-4',

                'Half Yearly Exam','Annual Exam',

                'T1 Practical-IA Marks','T2 Practical-IA Marks',

            }

            # CF: Invalid-value highlight ONLY for non-marks sheets

            # Banding is applied as direct cell fill in the loop above.

            # Excel: CF always overrides cell-level fill, so red invalid

            # CF will always win over the static blue band fill.

            if ws_name == 'Subject_Combination':

                lc = get_column_letter(mc)

                ws.conditional_formatting = type(ws.conditional_formatting)()

                gf = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')

                rf = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')

                ws.conditional_formatting.add(

                    f'C5:{lc}{mr}',

                    CellIsRule(operator='equal', formula=[f'"{OPTED_MARK}"'],

                               fill=gf, font=Font(color='006100', bold=True, size=12)))

                ws.conditional_formatting.add(

                    f'C5:{lc}{mr}',

                    CellIsRule(operator='equal', formula=[f'"{NOT_OPTED_MARK}"'],

                               fill=rf, font=Font(color='9C0006', bold=True, size=12)))

                # Re-add tick/cross dropdown DV for Subject_Combination.

                # apply_final_styles clears ALL DV at the top of this loop, so

                # we must rebuild it here for Subject_Combination too.

                # type=list + allow_blank=False → ONLY the two tick chars are accepted;

                # any free-text entry is blocked by Excel.

                n_sc = self.total_students.get()

                tv = DataValidation(

                    type='list',

                    formula1=f'"{OPTED_MARK},{NOT_OPTED_MARK}"',

                    allow_blank=False

                )

                tv.showDropDown   = False   # False = show the dropdown arrow

                tv.showErrorMessage = True

                tv.errorTitle = 'Invalid Selection'

                tv.error      = (f"Only '{OPTED_MARK}' (Opted) or "

                                 f"'{NOT_OPTED_MARK}' (Not Opted) allowed. "

                                 f"Select from the dropdown \u2014 do NOT type freely.")

                tv.showInputMessage = True

                tv.promptTitle = 'Subject Status'

                tv.prompt      = (f"Select '{OPTED_MARK}' if student opted this subject, "

                                  f"or '{NOT_OPTED_MARK}' if not opted.")

                ws.add_data_validation(tv)

                for _si in range(total_subjects):

                    _cl = get_column_letter(3 + _si)

                    tv.add(f'{_cl}5:{_cl}{4 + n_sc}')



            if ws_name == 'STUDENT INFO':

                def _dv(type_,op,f1,f2=None,allow=True,title="",msg="",etitle="",emsg=""):

                    d = DataValidation(type=type_,operator=op,formula1=f1,

                                       formula2=f2,allow_blank=allow)

                    d.showInputMessage=d.showErrorMessage=True

                    d.promptTitle,d.prompt,d.errorTitle,d.error = title,msg,etitle,emsg

                    return d

                dv_r = _dv("whole","greaterThan","0",title="Roll Number",msg="Enter numeric roll > 0",

                            etitle="Invalid Roll",emsg="Must be whole number > 0.")

                n = self.total_students.get()

                dv_r.add(f"A2:A{n+1}"); ws.add_data_validation(dv_r)

                dv_n = _dv("textLength","between","1","50",title="Student Name",msg="Max 50 chars.",

                            etitle="Invalid Name",emsg="Name 1-50 chars.")

                dv_n.add(f"B2:B{n+1}"); ws.add_data_validation(dv_n)

                for col_r, col_t in [("C","Father's Name"),("D","Mother's Name")]:

                    dv = _dv("textLength","lessThanOrEqual","50",title=col_t,

                             msg="Max 50 chars.",etitle="Invalid",emsg="Max 50 chars.")

                    dv.add(f"{col_r}2:{col_r}{n+1}"); ws.add_data_validation(dv)

                dob_f = ('=OR(ISBLANK(E2),AND(LEN(E2)=10,MID(E2,3,1)=".",MID(E2,6,1)=".",'

                         'IFERROR(DAY(DATE(RIGHT(E2,4),MID(E2,4,2),LEFT(E2,2)))=--LEFT(E2,2),FALSE),'

                         'IFERROR(MONTH(DATE(RIGHT(E2,4),MID(E2,4,2),LEFT(E2,2)))=--MID(E2,4,2),FALSE)))')

                dv_d = DataValidation(type="custom",formula1=dob_f,allow_blank=True)

                dv_d.showInputMessage=dv_d.showErrorMessage=True

                dv_d.promptTitle,dv_d.prompt = "DOB","Format: DD.MM.YYYY e.g. 12.04.2013"

                dv_d.errorTitle,dv_d.error   = "Invalid Date","Must be DD.MM.YYYY"

                dv_d.add(f"E2:E{n+1}"); ws.add_data_validation(dv_d)

                dv_a = DataValidation(type="custom",

                    formula1='=OR(ISBLANK(F2),AND(LEN(F2)=12,ISNUMBER(VALUE(F2))))',

                    allow_blank=True)

                dv_a.showInputMessage=dv_a.showErrorMessage=True

                dv_a.promptTitle,dv_a.prompt = "APAAR ID","Exactly 12 digits"

                dv_a.errorTitle,dv_a.error   = "Invalid APAAR ID","Must be exactly 12 digits"

                dv_a.add(f"F2:F{n+1}"); ws.add_data_validation(dv_a)



            # ── Achievements: auto-height + visible Alt+Enter helper ──────────
            # apply_final_styles clears ALL DV (line above). For Achievements,
            # re-add the textLength rule and add a permanent Alt+Enter tip.

            if ws_name == 'Achievements':

                # Remove any fixed row height so Excel auto-sizes each row to
                # fit the wrapped multi-line achievement text entered by the user.

                for r in range(2, mr + 1):

                    ws.row_dimensions[r].height = None

                # Comment on the "Achievement or Remarks" header = always-visible tip.

                _ach_cell = ws.cell(1, 3)

                _cmt = Comment(

                    "Tip: Use Alt+Enter to write each achievement\n"

                    "on a separate line.\n\n"

                    "Example:\n"

                    "First in Class\n"

                    "Sports Captain\n"

                    "Best Artist in School",

                    "Tip"

                )

                _cmt.width, _cmt.height = 220, 110

                _ach_cell.comment = _cmt

                # Re-add textLength DV (was cleared above) with Alt+Enter prompt.

                n_ach = self.total_students.get()

                dv_ach = DataValidation(

                    type="textLength", operator="lessThanOrEqual",

                    formula1="500", allow_blank=True

                )

                dv_ach.showInputMessage = True

                dv_ach.promptTitle = "Alt+Enter = New Line"

                dv_ach.prompt = ("Write each achievement on a new line. "

                                 "Press Alt+Enter for a new line. Max 500 chars.")

                dv_ach.showErrorMessage = True

                dv_ach.errorTitle = "Too Long"

                dv_ach.error = "Max 500 characters allowed. Do NOT paste."

                dv_ach.add(f"C2:C{n_ach + 1}")

                ws.add_data_validation(dv_ach)



            _configure_sheet_protection(ws, ws_name != 'SCHOOL INFO')



        if wb.security is None:
            wb.security = WorkbookProtection()
        wb.security.lockStructure = True

        wb.save(FILENAME)

        wb.close()





if __name__ == '__main__':

    try:

        import pandas

        import openpyxl

    except ImportError as e:

        root = tk.Tk()

        root.withdraw()

        messagebox.showerror("Missing Dependencies", f"pip install pandas openpyxl\n\nError: {e}")

        sys.exit(1)



    root = tk.Tk()

    app  = PrimaryDataGenerator(root)

    root.mainloop()



