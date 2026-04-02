import tkinter as tk

from tkinter import ttk, filedialog, messagebox, scrolledtext

import os

import sys

import threading

import subprocess

import webbrowser

import importlib

from pathlib import Path

import shutil

import json

from datetime import datetime

import queue

import logging

# -- Shared file logger (optional: graceful fallback if shared/ unavailable) ---

_file_logger = None

try:

    _shared_root = Path(__file__).resolve().parents[2]

    if str(_shared_root) not in sys.path:

        sys.path.insert(0, str(_shared_root))

    from shared.logger import get_logger as _get_logger, get_log_path as _get_log_path

    # base_dir resolved later (after class __init__); use lazy init via _ensure_logger()

except Exception as _le:

    _get_logger = None  # type: ignore

    _get_log_path = None  # type: ignore



def _ensure_logger(base_dir):

    global _file_logger

    if _file_logger is not None:

        return _file_logger

    if _get_logger is None:

        return None

    try:

        _file_logger = _get_logger('IX', base_dir)

    except Exception:

        pass

    return _file_logger



import create_primary_template_ix

import create_complete_data_ix

import generate_report_card_ix



# -- Shared utilities ----------------------------------------------------------

from utils_ix import load_subjects as _load_subjects_util, DEFAULT_SUBJECTS



# Sheets that contain subject columns -- used when updating headers in-place

SUBJECT_SHEETS = [

    'Marks in PWT-1', 'Marks in PWT-2', 'Marks in PWT-3', 'Marks in PWT-4',

    'T1 Multiple Assessment', 'T1 Portfolio Weightage', 'T1 Sub Enrichment',

    'Half Yearly Exam', 'Annual Exam',

    'T2 Multiple Assessment', 'T2 Portfolio Weightage', 'T2 Sub Enrichment'

]



# -- Colour palette ------------------------------------------------------------

CLR = {

    'navy':   '#003366',

    'blue':   '#2196F3',

    'green':  '#4CAF50',

    'orange': '#FF9800',

    'purple': '#9C27B0',

    'red':    '#e53935',

    'gray':   '#666666',

    'light':  '#f5f5f5',

}





class ReportCardGUI:

    def __init__(self, root: tk.Tk):

        self.root = root

        self.root.title("Report Card Generator -- JNV System (IX)")



        # -- Window geometry ---------------------------------------------------

        sw = self.root.winfo_screenwidth()

        sh = self.root.winfo_screenheight()

        self.root.minsize(1024, 768)

        try:

            self.root.state('zoomed')          # Windows

        except Exception:

            try:

                self.root.attributes('-zoomed', True)  # Linux

            except Exception:

                pass

        w, h = int(sw * 0.9), int(sh * 0.9)

        self.root.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")



        # -- Paths -------------------------------------------------------------

        if getattr(sys, 'frozen', False):

            self.base_dir   = Path(sys.executable).parent

            self.python_dir = Path(sys._MEIPASS) / 'python'

        else:

            self.python_dir = Path(__file__).resolve().parent

            self.base_dir   = self.python_dir.parent



        self.config_file    = self.base_dir / 'subjects_config.json'

        self.template_path  = self.base_dir / 'primary_data_input.xlsx'

        self.photos_dir     = self.base_dir / 'photos'

        self.output_dir     = self.base_dir / 'output_reports'

        self.backup_dir     = self.base_dir / 'backups'

        self.dashboard_path = self.output_dir / 'index.html'



        for d in (self.photos_dir, self.output_dir, self.backup_dir):

            d.mkdir(parents=True, exist_ok=True)



        # -- State variables ---------------------------------------------------

        self.data_file_path  = tk.StringVar(value=str(self.template_path))

        self.photos_path     = tk.StringVar(value=str(self.photos_dir))

        self.status_text     = tk.StringVar(value="Ready")

        self.total_students  = tk.IntVar(value=50)

        self.subject_vars    = []

        self._progress_queue: queue.Queue = queue.Queue()



        self._load_subject_vars()

        self._auto_detect_student_count()

        self._setup_ui()

        self.check_system()



        # Keyboard shortcuts

        self.root.bind('<F11>', self.toggle_fullscreen)

        self.root.bind('<Escape>', self.exit_fullscreen)

        self.root.bind('<F5>', lambda e: self.check_system())



    # -- Subject loading -------------------------------------------------------



    def _load_subject_vars(self):

        subjects = _load_subjects_util(self.config_file)

        self.subject_vars = [tk.StringVar(value=s) for s in subjects]



    def _auto_detect_student_count(self):

        """Read student count from existing template file if present."""

        if not self.template_path.exists():

            return

        try:

            from openpyxl import load_workbook

            wb = load_workbook(self.template_path, read_only=True)

            if 'STUDENT INFO' in wb.sheetnames:

                count = wb['STUDENT INFO'].max_row - 1  # subtract header

                if count > 0:

                    self.total_students.set(count)

            wb.close()

        except Exception:

            pass



    # =========================================================================

    # UI SETUP

    # =========================================================================



    def _setup_ui(self):

        self.root.grid_rowconfigure(0, weight=1)

        self.root.grid_columnconfigure(0, weight=1)



        # -- Header ------------------------------------------------------------

        hdr = tk.Frame(self.root, bg=CLR['navy'], height=70)

        hdr.pack(fill=tk.X)

        hdr.pack_propagate(False)

        tk.Label(hdr, text="📋  Report Card Generator  (Class IX)",

                 font=("Segoe UI", 18, "bold"),

                 bg=CLR['navy'], fg="white").pack(expand=True)



        # -- Scrollable body ---------------------------------------------------

        container = tk.Frame(self.root)

        container.pack(fill=tk.BOTH, expand=True)



        canvas = tk.Canvas(container, highlightthickness=0, bg=CLR['light'])

        scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)

        self._scroll_frame = tk.Frame(canvas, bg=CLR['light'])



        self._scroll_frame.bind(

            "<Configure>",

            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))

        )

        win_id = canvas.create_window((0, 0), window=self._scroll_frame, anchor="nw")



        canvas.bind('<Configure>', lambda e: canvas.itemconfig(win_id, width=e.width))

        canvas.bind_all("<MouseWheel>",

                        lambda e: canvas.yview_scroll(int(-1 * e.delta / 120), "units"))

        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)



        main = tk.Frame(self._scroll_frame, padx=40, pady=20, bg=CLR['light'])

        main.pack(fill=tk.BOTH, expand=True)



        # Sections

        self._build_subjects_section(main)

        self._build_template_section(main)

        self._build_input_section(main)

        self._build_generate_section(main)

        self._build_autofill_section(main)

        self._build_output_section(main)



        # Footer

        footer = tk.Frame(self._scroll_frame, bg="#e0e0e0", height=36)

        footer.pack(fill=tk.X, side=tk.BOTTOM, pady=(20, 0))

        tk.Label(footer,

                 text="JNV Report Card System v3.0  |  F5 = Refresh  |  F11 = Full Screen",

                 bg="#e0e0e0", font=("Segoe UI", 9), fg=CLR['gray']).pack(pady=8)



    # -- Subject configuration -------------------------------------------------



    def _build_subjects_section(self, parent):

        frame = tk.LabelFrame(parent, text="⚙  Subject Configuration",

                              font=("Segoe UI", 11, "bold"), padx=20, pady=15,

                              bg=CLR['light'])

        frame.pack(fill=tk.X, pady=(0, 15), padx=10)



        tk.Label(frame, text="Edit subject names (first 6 are editable; Subject 7 is fixed as Skill Subject):",

                 font=("Segoe UI", 10), fg=CLR['gray'], bg=CLR['light']).pack(anchor=tk.W)



        grid = tk.Frame(frame, bg=CLR['light'])

        grid.pack(fill=tk.X, pady=10)



        for i, var in enumerate(self.subject_vars):

            row, col = i // 3, i % 3

            cell = tk.Frame(grid, bg=CLR['light'])

            cell.grid(row=row, column=col, padx=10, pady=5, sticky=tk.W + tk.E)

            grid.grid_columnconfigure(col, weight=1)



            tk.Label(cell, text=f"Subject {i+1}:", font=("Segoe UI", 10),

                     width=12, bg=CLR['light']).pack(side=tk.LEFT)



            if i == 6:   # Skill Subject -- read-only

                e = tk.Entry(cell, textvariable=var, width=25,

                             font=("Segoe UI", 10), state='readonly', bg="#f0f0f0")

                e.pack(side=tk.LEFT, fill=tk.X, expand=True)

                tk.Label(cell, text="🔒", bg=CLR['light']).pack(side=tk.LEFT, padx=(4, 0))

            else:

                tk.Entry(cell, textvariable=var, width=25,

                         font=("Segoe UI", 10)).pack(side=tk.LEFT, fill=tk.X, expand=True)



        btn_row = tk.Frame(frame, bg=CLR['light'])

        btn_row.pack(fill=tk.X, pady=8)



        self.btn_update_subjects = tk.Button(

            btn_row, text="💾  Save Subject Names",

            command=self.update_subject_names,

            bg=CLR['green'], fg="white", font=("Segoe UI", 10, "bold"),

            padx=20, pady=5, state=tk.DISABLED)

        self.btn_update_subjects.pack(side=tk.LEFT, padx=5)



        tk.Label(btn_row,

                 text="(Updates Excel headers without losing student marks)",

                 font=("Segoe UI", 9), fg=CLR['gray'], bg=CLR['light']).pack(

                     side=tk.LEFT, padx=10)



    # -- Template management ---------------------------------------------------



    def _build_template_section(self, parent):

        frame = tk.LabelFrame(parent, text="Step 1 -- Template Management",

                              font=("Segoe UI", 11, "bold"), padx=20, pady=15,

                              bg=CLR['light'])

        frame.pack(fill=tk.X, pady=(0, 15), padx=10)



        self.lbl_template_info = tk.Label(frame, text="", font=("Segoe UI", 10),

                                          fg="blue", wraplength=900, bg=CLR['light'])

        self.lbl_template_info.pack(anchor=tk.W, fill=tk.X)



        btn_row = tk.Frame(frame, bg=CLR['light'])

        btn_row.pack(fill=tk.X, pady=10)



        self.btn_template_action = tk.Button(

            btn_row, text="⬇  Download New Template",

            command=self.create_template,

            bg=CLR['blue'], fg="white", font=("Segoe UI", 11, "bold"),

            width=25, height=2, relief=tk.RAISED)

        self.btn_template_action.pack(side=tk.LEFT, padx=(0, 10))



        self.btn_open_template = tk.Button(

            btn_row, text="📂  Open Template in Excel",

            command=self.open_template,

            bg=CLR['purple'], fg="white", font=("Segoe UI", 11, "bold"),

            width=22, height=2, relief=tk.RAISED, state=tk.DISABLED)

        self.btn_open_template.pack(side=tk.LEFT, padx=5)



        self.lbl_template_status = tk.Label(btn_row, text="Checking...",

                                            fg="orange", font=("Segoe UI", 10),

                                            bg=CLR['light'])

        self.lbl_template_status.pack(side=tk.LEFT, padx=15)



        # Reset / backup row (shown only when template exists)

        self.backup_frame = tk.Frame(frame, bg=CLR['light'])

        self.btn_reset_template = tk.Button(

            self.backup_frame, text="⚠  Reset Template (Backup First)",

            command=self.reset_template_with_backup,

            bg=CLR['orange'], fg="white", font=("Segoe UI", 10, "bold"),

            padx=15, pady=5)

        self.btn_reset_template.pack(side=tk.LEFT, padx=5)

        tk.Label(self.backup_frame,

                 text="Creates backup then makes fresh template. Use only to start over!",

                 font=("Segoe UI", 9), fg=CLR['gray'], bg=CLR['light'],

                 wraplength=400).pack(side=tk.LEFT, padx=10)



        self.btn_rebuild_banding = tk.Button(

            self.backup_frame, text="🔁  Rebuild Banded Rows",

            command=self.rebuild_banded_rows,

            bg=CLR['green'], fg="white", font=("Segoe UI", 10, "bold"),

            padx=15, pady=5)

        self.btn_rebuild_banding.pack(side=tk.LEFT, padx=(20, 5))

        tk.Label(self.backup_frame,

                 text="Restores alternating row colours without touching your data.",

                 font=("Segoe UI", 9), fg=CLR['gray'], bg=CLR['light']).pack(side=tk.LEFT, padx=5)



        # -- Total Students row ------------------------------------------------

        self.students_frame = tk.Frame(frame, bg=CLR['light'])

        tk.Label(self.students_frame, text="Total Students:",

                 font=("Segoe UI", 10), bg=CLR['light']).pack(side=tk.LEFT, padx=(0, 6))

        tk.Spinbox(self.students_frame, from_=5, to=500,

                   textvariable=self.total_students,

                   width=5, font=("Segoe UI", 10)).pack(side=tk.LEFT, padx=(0, 10))

        self.btn_update_students = tk.Button(

            self.students_frame, text="👥  Update Total Students",

            command=self.update_total_students,

            bg=CLR['purple'], fg="white", font=("Segoe UI", 10, "bold"),

            padx=15, pady=5)

        self.btn_update_students.pack(side=tk.LEFT, padx=(0, 10))

        tk.Label(self.students_frame,

                 text="Adds/removes rows in the existing template without losing data.",

                 font=("Segoe UI", 9), fg=CLR['gray'], bg=CLR['light']).pack(side=tk.LEFT, padx=5)



    # -- Input files -----------------------------------------------------------



    def _build_input_section(self, parent):

        frame = tk.LabelFrame(parent, text="Step 2 -- Input Files",

                              font=("Segoe UI", 11, "bold"), padx=20, pady=15,

                              bg=CLR['light'])

        frame.pack(fill=tk.X, pady=(0, 15), padx=10)

        frame.grid_columnconfigure(1, weight=1)



        tk.Label(frame, text=f"Base Directory:  {self.base_dir}",

                 font=("Segoe UI", 9), fg="blue", bg=CLR['light']).grid(

                     row=0, column=0, columnspan=3, sticky=tk.W, pady=(0, 10))



        tk.Label(frame, text="Primary Data Excel:",

                 font=("Segoe UI", 10), bg=CLR['light']).grid(

                     row=1, column=0, sticky=tk.W, pady=8)

        tk.Entry(frame, textvariable=self.data_file_path,

                 font=("Segoe UI", 10)).grid(row=1, column=1, padx=10, sticky=tk.EW)

        tk.Button(frame, text="Browse...", command=self.select_excel,

                  width=12, font=("Segoe UI", 9)).grid(row=1, column=2)



        tk.Label(frame, text="Photos Folder:",

                 font=("Segoe UI", 10), bg=CLR['light']).grid(

                     row=2, column=0, sticky=tk.W, pady=8)

        tk.Entry(frame, textvariable=self.photos_path,

                 font=("Segoe UI", 10)).grid(row=2, column=1, padx=10, sticky=tk.EW)

        tk.Button(frame, text="Browse...", command=self.select_photos,

                  width=12, font=("Segoe UI", 9)).grid(row=2, column=2)



        tk.Label(frame,

                 text="📷  Photos must be named by roll number  (e.g.  1.jpg  or  2.png)",

                 font=("Segoe UI", 9), fg=CLR['gray'], bg=CLR['light']).grid(

                     row=3, column=0, columnspan=3, sticky=tk.W, pady=(5, 0))



        self.lbl_copy_status = tk.Label(frame, text="", fg="orange",

                                        font=("Segoe UI", 9), bg=CLR['light'])

        self.lbl_copy_status.grid(row=4, column=0, columnspan=3, pady=(5, 0), sticky=tk.W)



    # -- Generate --------------------------------------------------------------



    def _build_generate_section(self, parent):

        frame = tk.LabelFrame(parent, text="Step 3 -- Generate Reports",

                              font=("Segoe UI", 11, "bold"), padx=20, pady=15,

                              bg=CLR['light'])

        frame.pack(fill=tk.X, pady=(0, 15), padx=10)



        # -- Exclude Skill Subject checkbox --------------------------------
        self.exclude_skill_subject = tk.BooleanVar(value=True)
        chk_row = tk.Frame(frame, bg=CLR['light'])
        chk_row.pack(anchor=tk.W, pady=(0, 8))
        self.chk_excl_skill = tk.Checkbutton(
            chk_row, variable=self.exclude_skill_subject,
            command=self._on_excl_skill_toggle,
            bg=CLR['light'], activebackground=CLR['light'],
            font=("Segoe UI", 10, "bold"), fg=CLR['navy'])
        self.chk_excl_skill.pack(side=tk.LEFT)
        self.lbl_excl_skill = tk.Label(
            chk_row,
            text="Exclude Skill Subject  (Overall Marks out of 600)",
            font=("Segoe UI", 10), bg=CLR['light'], fg=CLR['navy'])
        self.lbl_excl_skill.pack(side=tk.LEFT, padx=(4, 0))

        # -- Selected Students section ----------------------------------------
        self._roll_mode = tk.StringVar(value='all')
        sel_container = tk.Frame(frame, bg=CLR['light'])
        sel_container.pack(fill=tk.X, pady=(0, 4))

        mode_row = tk.Frame(sel_container, bg=CLR['light'])
        mode_row.pack(anchor=tk.W)
        tk.Label(mode_row, text="Generate for:",
                 font=("Segoe UI", 10, "bold"), bg=CLR['light'], fg=CLR['navy']
                 ).pack(side=tk.LEFT, padx=(0, 8))
        tk.Radiobutton(mode_row, text="All Students", variable=self._roll_mode,
                       value='all', command=self._on_roll_mode_change,
                       bg=CLR['light'], fg=CLR['navy'],
                       font=("Segoe UI", 10)).pack(side=tk.LEFT)
        tk.Radiobutton(mode_row, text="Selected Students", variable=self._roll_mode,
                       value='selected', command=self._on_roll_mode_change,
                       bg=CLR['light'], fg=CLR['navy'],
                       font=("Segoe UI", 10)).pack(side=tk.LEFT, padx=(8, 0))

        self._sel_frame = tk.Frame(sel_container, bg=CLR['light'])
        tk.Label(self._sel_frame,
                 text="Enter Roll Numbers (space-separated)  or use the Excel template below:",
                 font=("Segoe UI", 9), bg=CLR['light'], fg=CLR['gray']
                 ).pack(anchor=tk.W)
        entry_row = tk.Frame(self._sel_frame, bg=CLR['light'])
        entry_row.pack(fill=tk.X)
        self._roll_entry = tk.Entry(entry_row, font=("Segoe UI", 10))
        self._roll_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        tk.Button(entry_row, text="📋 Sample Template",
                  command=self._download_roll_template,
                  font=("Segoe UI", 9), bg=CLR['gray'], fg="white"
                  ).pack(side=tk.LEFT, padx=(6, 0))
        tk.Button(entry_row, text="📂 Upload Excel",
                  command=self._load_rolls_from_excel,
                  font=("Segoe UI", 9), bg=CLR['navy'], fg="white"
                  ).pack(side=tk.LEFT, padx=(4, 0))
        # _sel_frame starts hidden (All Students mode)

        self.btn_generate = tk.Button(

            frame, text="▶  GENERATE REPORT CARDS",

            command=self.start_generation,

            bg=CLR['green'], fg="white", font=("Segoe UI", 16, "bold"),

            height=2, state=tk.DISABLED)

        self.btn_generate.pack(fill=tk.X, pady=5)



        self.progress = ttk.Progressbar(frame, orient=tk.HORIZONTAL,

                                        mode='determinate', length=400)

        self.progress.pack(fill=tk.X, pady=(10, 4))



        self.lbl_progress_detail = tk.Label(frame, text="",

                                            font=("Segoe UI", 9), fg=CLR['gray'],

                                            bg=CLR['light'])

        self.lbl_progress_detail.pack(anchor=tk.W)



        tk.Label(frame, textvariable=self.status_text,

                 font=("Segoe UI", 10, "italic"), fg=CLR['navy'],

                 bg=CLR['light']).pack()



    def _on_excl_skill_toggle(self):
        if self.exclude_skill_subject.get():
            self.lbl_excl_skill.config(text="Exclude Skill Subject  (Overall Marks out of 600)")
        else:
            self.lbl_excl_skill.config(text="Include Skill Subject  (Overall Marks out of 700)")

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
        import pandas as pd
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
                self.log(f"Template loaded: {len(rolls)} student(s) marked 'Yes'.", "info")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load Excel file:\n{e}")

    def _download_roll_template(self):
        """Generate a selection template Excel pre-filled with Roll & Name from primary data."""
        import pandas as pd
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.worksheet.datavalidation import DataValidation

        src = Path(self.data_file_path.get())
        if not src.exists():
            messagebox.showwarning("Warning", "Primary data file not found. Load or create the template first.")
            return
        try:
            df_stu = pd.read_excel(src, sheet_name='STUDENT INFO', keep_default_na=False)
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

    # -- Auto-fill assessments & grades ----------------------------------------



    def _build_autofill_section(self, parent):

        frame = tk.LabelFrame(parent,

                              text="Step 3.5: Auto-Fill Assessments & Grades",

                              font=("Segoe UI", 11, "bold"), padx=20, pady=15,

                              bg=CLR['light'])

        frame.pack(fill=tk.X, pady=(0, 15), padx=10)



        tk.Label(frame,

                 text="Fills empty MA / Portfolio / Sub-Enrichment cells based on T1/T2 performance.\n"

                      "Range: min = 3, max = 5.  Pre-filled cells are never overwritten.",

                 font=("Segoe UI", 10), bg=CLR['light']).pack(anchor=tk.W, pady=(0, 8))



        btn_row1 = tk.Frame(frame, bg=CLR['light'])

        btn_row1.pack(fill=tk.X, pady=(0, 6))



        self.btn_assess_t1 = tk.Button(

            btn_row1, text="\U0001F3AF Auto Assess \u2014 Term 1",

            command=lambda: self.auto_fill_assess(1),

            bg=CLR['blue'], fg="white", font=("Segoe UI", 11, "bold"),

            padx=20, pady=8)

        self.btn_assess_t1.pack(side=tk.LEFT, padx=(0, 10))



        self.btn_assess_t2 = tk.Button(

            btn_row1, text="\U0001F3AF Auto Assess \u2014 Term 2",

            command=lambda: self.auto_fill_assess(2),

            bg=CLR['navy'], fg="white", font=("Segoe UI", 11, "bold"),

            padx=20, pady=8)

        self.btn_assess_t2.pack(side=tk.LEFT, padx=(0, 10))



        tk.Label(btn_row1,

                 text="Term 1 uses Half Yearly Exam  |  Term 2 uses Annual Exam",

                 font=("Segoe UI", 9), fg=CLR['gray'], bg=CLR['light']).pack(

                     side=tk.LEFT, padx=10)



        btn_row2 = tk.Frame(frame, bg=CLR['light'])

        btn_row2.pack(fill=tk.X, pady=(4, 0))



        self.btn_auto_grades = tk.Button(

            btn_row2, text="\U0001F3C5 Auto Grades \u2014 Co-Sch / Discipline",

            command=self.auto_fill_grades,

            bg=CLR['green'], fg="white", font=("Segoe UI", 11, "bold"),

            padx=20, pady=8)

        self.btn_auto_grades.pack(side=tk.LEFT, padx=(0, 10))



        tk.Label(btn_row2,

                 text="T1 \u2190 Half Yearly Exam  |  T2 \u2190 Annual Exam  |  Skips pre-filled cells",

                 font=("Segoe UI", 9), fg=CLR['gray'], bg=CLR['light']).pack(

                     side=tk.LEFT, padx=10)



    # -- Auto-fill: MA / Portfolio / Sub-Enrichment -----------------------------



    def auto_fill_assess(self, term):

        if not self.template_path.exists():

            messagebox.showerror("Error", "Template file not found! Generate the template first.")

            return

        perf_sheet    = "Half Yearly Exam" if term == 1 else "Annual Exam"

        target_sheets = [f"T{term} Multiple Assessment",

                         f"T{term} Portfolio Weightage",

                         f"T{term} Sub Enrichment"]

        if not messagebox.askyesno(

            "Confirm Auto-Fill",

            f"Auto-fill Term {term} assessments?\n\n"

            f"Performance source : {perf_sheet}\n"

            f"Target sheets      : {', '.join(target_sheets)}\n\n"

            "Rules:\n"

            "  \u2022 Range = 3 \u2013 5  (scaled to class performance)\n"

            "  \u2022 NA / AB in reference \u2192 same written to cell\n"

            "  \u2022 Pre-filled cells are never overwritten.\n\n"

            "Proceed?"

        ):

            return

        btn = self.btn_assess_t1 if term == 1 else self.btn_assess_t2

        btn.config(state=tk.DISABLED, text="\u23F3 Filling\u2026")

        threading.Thread(target=self._do_auto_fill_assess,

                         args=(term, btn), daemon=True).start()



    def _do_auto_fill_assess(self, term, btn):

        ASSESS_MAX    = 5

        ASSESS_MIN    = 3

        target_sheets = [f"T{term} Multiple Assessment",

                         f"T{term} Portfolio Weightage",

                         f"T{term} Sub Enrichment"]

        perf_sheet    = "Half Yearly Exam" if term == 1 else "Annual Exam"

        _NA_VALS = {'NA', 'N/A', 'N.A', 'N.A.', 'NOT APPLICABLE'}

        _AB_VALS = {'AB', 'ABSENT'}

        try:

            from openpyxl import load_workbook

            self.log(f"Auto-filling Term {term} assessments from \"{perf_sheet}\"\u2026")

            wb = load_workbook(self.template_path)



            # -- 1. Roll -> Excel row ----------------------------------------

            si_ws = wb['STUDENT INFO']

            roll_rows = []

            for r in range(2, si_ws.max_row + 1):

                rv = si_ws.cell(r, 1).value

                nv = si_ws.cell(r, 2).value

                if rv is None or str(rv).strip() == '':

                    continue

                if nv is None or str(nv).strip() == '':

                    continue

                try:

                    roll_rows.append((int(rv), r))

                except (ValueError, TypeError):

                    pass



            # -- 2. Number of subjects --------------------------------------

            n = len(self.subject_vars)

            perf_ws = wb[perf_sheet]



            # -- 3. Collect per-subject marks for relative ranking ----------

            # For each subject column, build {roll: raw_mark} (skipping NA/AB)

            subj_marks = {}

            for si_idx in range(n):

                col = 3 + si_idx

                marks = {}

                for roll, sri in roll_rows:

                    v = perf_ws.cell(sri, col).value

                    ref_str = str(v or '').strip().upper()

                    if ref_str in _NA_VALS or ref_str in _AB_VALS:

                        continue

                    try:

                        marks[roll] = max(0.0, float(v))

                    except (ValueError, TypeError):

                        marks[roll] = 0.0

                subj_marks[si_idx] = marks



            # -- 4. Write marks ---------------------------------------------

            filled = skipped = 0

            for sheet_name in target_sheets:

                if sheet_name not in wb.sheetnames:

                    continue

                tgt_ws = wb[sheet_name]

                for si_idx in range(n):

                    col       = 3 + si_idx

                    marks_map = subj_marks.get(si_idx, {})

                    max_val   = max(marks_map.values()) if marks_map else 1.0



                    for roll, sri in roll_rows:

                        cell = tgt_ws.cell(sri, col)

                        existing = cell.value

                        if existing is not None and str(existing).strip() not in ('', '0'):

                            skipped += 1

                            continue

                        ref_str = str(perf_ws.cell(sri, col).value or '').strip().upper()

                        if ref_str in _NA_VALS:

                            cell.value = 'NA'

                            filled += 1

                            continue

                        if ref_str in _AB_VALS:

                            cell.value = 'AB'

                            filled += 1

                            continue

                        raw = marks_map.get(roll, 0.0)

                        ratio = raw / max_val if max_val > 0 else 1.0

                        mark  = ASSESS_MIN + round(ratio * (ASSESS_MAX - ASSESS_MIN))

                        mark  = max(ASSESS_MIN, min(ASSESS_MAX, mark))

                        cell.value = int(mark)

                        filled += 1



            wb.save(self.template_path)

            wb.close()



            msg = (f"\u2705 Term {term} assessment auto-fill complete \u2014 "

                   f"{filled} cells filled, {skipped} skipped (pre-existing).")

            self.root.after(0, lambda: self.log(msg, "ok"))

            self.root.after(0, lambda: messagebox.showinfo(

                "Auto-Fill Complete",

                f"Term {term} assessments filled!\n\n"

                f"  \u2022 Sheets   : {', '.join(target_sheets)}\n"

                f"  \u2022 Filled   : {filled} cells\n"

                f"  \u2022 Skipped  : {skipped} cells (already had marks)\n\n"

                "Range applied: 3 \u2013 5  (scaled to class topper per subject)"

            ))

        except Exception as e:

            err = str(e)

            self.root.after(0, lambda: self.log(f"\u274C Auto-fill failed: {err}", "error"))

            self.root.after(0, lambda: messagebox.showerror("Error", f"Auto-fill failed:\n{err}"))

        finally:

            lbl = f"\U0001F3AF Auto Assess \u2014 Term {term}"

            self.root.after(0, lambda: btn.config(state=tk.NORMAL, text=lbl))



    # -- Auto Grades: Co-Scholastic / Discipline --------------------------------



    def auto_fill_grades(self):

        if not self.template_path.exists():

            messagebox.showerror("Error", "Template file not found! Generate the template first.")

            return

        self.btn_auto_grades.config(state=tk.DISABLED, text="\u23F3 Filling\u2026")

        threading.Thread(target=self._do_auto_fill_grades, daemon=True).start()



    def _do_auto_fill_grades(self):

        # IX: Co-Scholastic 5-point (A-E), Discipline 3-point (A-C)

        CS_GRADES = ['A', 'B', 'C', 'D', 'E']

        DI_GRADES = ['A', 'B', 'C']

        _NA_VALS  = {'NA', 'N/A', 'N.A', 'N.A.', 'NOT APPLICABLE'}

        _AB_VALS  = {'AB', 'ABSENT'}



        def assign_relative(ratios_by_roll, grade_list):

            """Rank-based grading: split students into equal buckets.

            Tied students always get the better grade."""

            if not ratios_by_roll:

                return {}

            from itertools import groupby

            n_s = len(ratios_by_roll)

            ng  = len(grade_list)

            sorted_rolls = sorted(ratios_by_roll, key=lambda r: -ratios_by_roll[r])

            bucket = {roll: min(rank * ng // n_s, ng - 1)

                      for rank, roll in enumerate(sorted_rolls)}

            for _, group in groupby(sorted_rolls, key=lambda r: ratios_by_roll[r]):

                group = list(group)

                best  = min(bucket[r] for r in group)

                for r in group:

                    bucket[r] = best

            return {roll: grade_list[bucket[roll]] for roll in ratios_by_roll}



        try:

            from openpyxl import load_workbook

            self.log("Auto-filling Co-Scholastic / Discipline grades\u2026")

            wb = load_workbook(self.template_path)



            # -- 1. Roll -> Excel row ----------------------------------------

            si_ws = wb['STUDENT INFO']

            roll_rows = []

            for r in range(2, si_ws.max_row + 1):

                rv = si_ws.cell(r, 1).value

                nv = si_ws.cell(r, 2).value

                if rv is None or str(rv).strip() == '':

                    continue

                if nv is None or str(nv).strip() == '':

                    continue

                try:

                    roll_rows.append((int(rv), r))

                except (ValueError, TypeError):

                    pass



            n = len(self.subject_vars)

            hy_ws     = wb['Half Yearly Exam']

            annual_ws = wb['Annual Exam']



            # -- 2. Performance ratio: raw sum of all subjects --------------

            def calc_raw(ws, sri):

                total = 0.0

                for si_idx in range(n):

                    v = ws.cell(sri, 3 + si_idx).value

                    try:

                        total += max(0.0, float(v))

                    except (ValueError, TypeError):

                        pass

                return total



            # -- 3. Term sentinel: NA/AB if ALL subjects are NA/AB ---------

            def term_sentinel(ws, sri):

                vals = [str(ws.cell(sri, 3 + i).value or '').strip().upper()

                        for i in range(n)]

                if all(v in _NA_VALS for v in vals):

                    return 'NA'

                if all(v in _AB_VALS for v in vals):

                    return 'AB'

                return None



            t1_raw      = {roll: calc_raw(hy_ws,     sri) for roll, sri in roll_rows}

            t2_raw      = {roll: calc_raw(annual_ws, sri) for roll, sri in roll_rows}

            t1_sentinel = {roll: term_sentinel(hy_ws,     sri) for roll, sri in roll_rows}

            t2_sentinel = {roll: term_sentinel(annual_ws, sri) for roll, sri in roll_rows}



            # -- 4. Grade maps ----------------------------------------------

            cs_t1 = assign_relative(t1_raw, CS_GRADES)

            cs_t2 = assign_relative(t2_raw, CS_GRADES)

            di_t1 = assign_relative(t1_raw, DI_GRADES)

            di_t2 = assign_relative(t2_raw, DI_GRADES)



            # -- 5. Write ---------------------------------------------------

            # Co-Scholastic cols (A=Roll, B=Name, then C onwards):

            #   SEWA T1(3), SEWA T2(4), Phy Ed T1(5), Phy Ed T2(6),

            #   Art Ed T1(7), Art Ed T2(8), Music T1(9), Music T2(10),

            #   Comp T1(11), Comp T2(12)

            # Discipline cols: T1(3), T2(4)

            cs_ws = wb['Co-Scholastic']

            di_ws = wb['Discipline']

            filled = skipped = 0



            for roll, sri in roll_rows:

                for ws, entries in [

                    (cs_ws, [(3,  cs_t1[roll], 1), (4,  cs_t2[roll], 2),

                              (5,  cs_t1[roll], 1), (6,  cs_t2[roll], 2),

                              (7,  cs_t1[roll], 1), (8,  cs_t2[roll], 2),

                              (9,  cs_t1[roll], 1), (10, cs_t2[roll], 2),

                              (11, cs_t1[roll], 1), (12, cs_t2[roll], 2)]),

                    (di_ws, [(3, di_t1[roll], 1), (4, di_t2[roll], 2)]),

                ]:

                    for col, grade, grade_term in entries:

                        cell = ws.cell(sri, col)

                        if cell.value is not None and str(cell.value).strip() not in ('', '0'):

                            skipped += 1

                            continue

                        sentinel = (t1_sentinel.get(roll) if grade_term == 1

                                    else t2_sentinel.get(roll))

                        if sentinel in ('NA', 'AB'):

                            cell.value = sentinel

                        else:

                            cell.value = grade

                        filled += 1



            wb.save(self.template_path)

            wb.close()



            ns  = len(roll_rows)

            msg = (f"\u2705 Auto-grades complete \u2014 "

                   f"{filled} cells filled, {skipped} skipped (pre-existing).")

            self.root.after(0, lambda: self.log(msg, "ok"))

            self.root.after(0, lambda: messagebox.showinfo(

                "Auto-Grades Complete",

                f"Grades filled in Co-Scholastic & Discipline!\n\n"

                f"  \u2022 Students : {ns}\n"

                f"  \u2022 Filled   : {filled} cells\n"

                f"  \u2022 Skipped  : {skipped} cells (already had grades)\n\n"

                "Relative grading (rank-based, not fixed cut-offs):\n"

                "  Co-Scholastic  (A\u2013E, 5 grades)\n"

                "  Discipline     (A\u2013C, 3 grades)\n"

                "  Tied students always get the better grade.\n\n"

                "T1 grades \u2190 Half Yearly Exam  |  T2 grades \u2190 Annual Exam"

            ))

        except Exception as e:

            err = str(e)

            self.root.after(0, lambda: self.log(f"\u274C Auto-grades failed: {err}", "error"))

            self.root.after(0, lambda: messagebox.showerror("Error", f"Auto-grades failed:\n{err}"))

        finally:

            self.root.after(0, lambda: self.btn_auto_grades.config(

                state=tk.NORMAL,

                text="\U0001F3C5 Auto Grades \u2014 Co-Sch / Discipline"))



    # -- Output & logs ---------------------------------------------------------



    def _build_output_section(self, parent):

        frame = tk.LabelFrame(parent, text="Output & Logs",

                              font=("Segoe UI", 11, "bold"), padx=20, pady=15,

                              bg=CLR['light'])

        frame.pack(fill=tk.BOTH, expand=True, padx=10)



        btn_row = tk.Frame(frame, bg=CLR['light'])

        btn_row.pack(fill=tk.X, pady=(0, 10))



        # -- "Open Output Folder" (existed before) ----------------------------

        self.btn_open_folder = tk.Button(

            btn_row, text="📂  Open Output Folder",

            command=self.open_output_folder,

            bg=CLR['orange'], fg="white",

            font=("Segoe UI", 11, "bold"),

            height=2, width=22, state=tk.DISABLED)

        self.btn_open_folder.pack(side=tk.LEFT, padx=(0, 8))



        # -- NEW: "Open Dashboard in Browser" ---------------------------------

        self.btn_open_browser = tk.Button(

            btn_row, text="🌐  Open Dashboard in Browser",

            command=self.open_in_browser,

            bg=CLR['blue'], fg="white",

            font=("Segoe UI", 11, "bold"),

            height=2, width=26, state=tk.DISABLED)

        self.btn_open_browser.pack(side=tk.LEFT, padx=(0, 8))



        # -- NEW: "Open Combined Report in Browser" ----------------------------

        self.btn_open_combined = tk.Button(

            btn_row, text="📄  All Students Report",

            command=self.open_combined_in_browser,

            bg=CLR['purple'], fg="white",

            font=("Segoe UI", 11, "bold"),

            height=2, width=20, state=tk.DISABLED)

        self.btn_open_combined.pack(side=tk.LEFT, padx=(0, 8))



        # -- NEW: "Open Latest Individual Report" ------------------------------

        self.btn_open_last = tk.Button(

            btn_row, text="👤  Open a Student Report",

            command=self.open_student_picker,

            bg="#00796b", fg="white",

            font=("Segoe UI", 11, "bold"),

            height=2, width=22, state=tk.DISABLED)

        self.btn_open_last.pack(side=tk.LEFT, padx=(0, 8))



        self.btn_view_logs = tk.Button(

            btn_row, text="\U0001F4CB  View Logs",

            command=self.open_log_file,

            bg="#455A64", fg="white",

            font=("Segoe UI", 11, "bold"),

            height=2, width=18)

        self.btn_view_logs.pack(side=tk.LEFT)



        self.log_text = scrolledtext.ScrolledText(

            frame, height=14, font=("Consolas", 10), bg="white")

        self.log_text.pack(fill=tk.BOTH, expand=True)



        # Colour tags for log levels

        self.log_text.tag_config("ok",    foreground="#2e7d32")

        self.log_text.tag_config("warn",  foreground="#e65100")

        self.log_text.tag_config("error", foreground=CLR['red'])

        self.log_text.tag_config("info",  foreground="#1565c0")



    # =========================================================================

    # SYSTEM CHECK

    # =========================================================================



    def check_system(self):

        template_ok = self.template_path.exists()

        if template_ok:

            self.lbl_template_status.config(text="✓ Template exists", fg="green")

            self.lbl_template_info.config(

                text=f"Template found: {self.template_path.name}\n"

                     "You can edit existing data or reset to create a fresh template.")

            self.btn_open_template.config(state=tk.NORMAL)

            self.btn_update_subjects.config(state=tk.NORMAL)

            self.btn_template_action.config(text="Template Ready ✓",

                                            bg=CLR['green'], state=tk.DISABLED)

            self.backup_frame.pack(fill=tk.X, pady=(10, 0))

            self.students_frame.pack(fill=tk.X, pady=(6, 0))

        else:

            self.lbl_template_status.config(text="✗ Template not found", fg="red")

            self.lbl_template_info.config(

                text="No template found. Click 'Download New Template' to create one.")

            self.btn_template_action.config(text="⬇  Download New Template",

                                            bg=CLR['blue'], state=tk.NORMAL)

            self.btn_update_subjects.config(state=tk.DISABLED)

            self.backup_frame.pack_forget()

            self.students_frame.pack_forget()



        # Enable browser / folder buttons if output exists

        has_output = self.output_dir.exists() and any(self.output_dir.iterdir())

        dashboard_ok = self.dashboard_path.exists()



        self.btn_open_folder.config(state=tk.NORMAL if has_output else tk.DISABLED)

        self.btn_open_browser.config(state=tk.NORMAL if dashboard_ok else tk.DISABLED)

        combined = self.output_dir / 'all_students_report.html'

        self.btn_open_combined.config(

            state=tk.NORMAL if combined.exists() else tk.DISABLED)

        self.btn_open_last.config(state=tk.NORMAL if has_output else tk.DISABLED)



        self.validate_inputs()



    # =========================================================================

    # LOGGING

    # =========================================================================



    def log(self, message: str, level: str = ""):

        """Append a line to the log panel with optional colour tag."""

        tag = level  # "ok" | "warn" | "error" | "info" | ""

        self.log_text.insert(tk.END, f"› {message}\n", tag)

        self.log_text.see(tk.END)

        self.status_text.set(message[:120])

        self.root.update_idletasks()

        # Also write to rotating log file
        _logger = _ensure_logger(self.base_dir)
        if _logger is not None:
            if level == 'error':
                _logger.error(str(message))
            elif level == 'warn':
                _logger.warning(str(message))
            else:
                _logger.info(str(message))



    # =========================================================================

    # SUBJECT MANAGEMENT

    # =========================================================================



    def update_subject_names(self):

        subjects = [v.get().strip() for v in self.subject_vars if v.get().strip()]

        if len(subjects) < 5:

            messagebox.showwarning("Warning", "Please enter at least 5 subjects!")

            return



        try:

            with open(self.config_file, 'w') as f:

                json.dump({'subjects': subjects}, f, indent=2)

            self.log(f"Subjects saved: {', '.join(subjects)}", "ok")

        except Exception as e:

            messagebox.showerror("Error", f"Failed to save subjects: {e}")

            return



        if not self.template_path.exists():

            messagebox.showinfo("Saved",

                f"Subjects saved!\n\n{', '.join(subjects)}\n\n"

                "Create a template to apply these names.")

            return



        try:

            self.btn_update_subjects.config(state=tk.DISABLED, text="Updating...")

            self.log("Updating Excel headers...")



            from openpyxl import load_workbook

            wb = load_workbook(self.template_path)

            updated = 0

            for sheet_name in SUBJECT_SHEETS:

                if sheet_name in wb.sheetnames:

                    ws = wb[sheet_name]

                    for idx, subj in enumerate(subjects, start=3):

                        ws.cell(row=1, column=idx).value = subj

                    updated += 1

            wb.save(self.template_path)

            wb.close()



            self.log(f"Updated {updated} sheets", "ok")

            messagebox.showinfo("Success",

                f"✓ {updated} Excel sheets updated.\nAll student data preserved.")

        except PermissionError:

            messagebox.showerror("File Locked",

                "Cannot update Excel -- file may be open.\nClose Excel and try again.")

            self.log("Error: Excel file locked", "error")

        except Exception as e:

            messagebox.showerror("Error", f"Failed to update Excel:\n{e}")

            self.log(f"Error: {e}", "error")

        finally:

            self.btn_update_subjects.config(state=tk.NORMAL, text="💾  Save Subject Names")



    # =========================================================================

    # TEMPLATE MANAGEMENT

    # =========================================================================



    def update_total_students(self):

        if not self.template_path.exists():

            messagebox.showerror("Error", "Template not found! Create it first.")

            return

        new_total = self.total_students.get()

        self.btn_update_students.config(state=tk.DISABLED, text="⏳  Updating...")

        threading.Thread(target=self._do_update_total_students, args=(new_total,), daemon=True).start()



    def _do_update_total_students(self, new_total):

        try:

            self.root.after(0, lambda: self.log(f"Updating template to {new_total} student rows...", "info"))

            from openpyxl import load_workbook

            from openpyxl.utils import get_column_letter

            wb = load_workbook(self.template_path)



            for sn in wb.sheetnames:

                ws = wb[sn]

                if sn == 'STUDENT INFO':

                    cur = ws.max_row - 1

                    if new_total > cur:

                        pass  # New empty rows need no pre-fill; user enters Roll & Name

                    elif new_total < cur:

                        ws.delete_rows(new_total + 2, cur - new_total)

                elif sn == 'SCHOOL INFO':

                    continue

                else:

                    cur = ws.max_row - 1

                    if new_total > cur:

                        for i in range(cur + 1, new_total + 1):

                            si_row = i + 1

                            ws.cell(i + 1, 1).value = f"=IF('STUDENT INFO'!A{si_row}<>\"\", 'STUDENT INFO'!A{si_row}, \"\")"

                            ws.cell(i + 1, 2).value = f"=IF('STUDENT INFO'!B{si_row}<>\"\", 'STUDENT INFO'!B{si_row}, \"\")"

                    elif new_total < cur:

                        ws.delete_rows(new_total + 2, cur - new_total)



            wb.save(self.template_path)

            wb.close()

            self.root.after(0, lambda: self.log(f"Template updated to {new_total} rows.", "ok"))

            # Re-apply banding & validation for the new row range

            template_builder = importlib.reload(create_primary_template_ix)

            template_builder.apply_styles_and_protection(total_rows=new_total)

            self.root.after(0, lambda: self.log("Styles and validation reapplied.", "ok"))

            self.root.after(0, lambda: messagebox.showinfo(

                "Done", f"Template updated to {new_total} student rows.\nAll existing data preserved."))

        except PermissionError:

            self.root.after(0, lambda: messagebox.showerror(

                "File Locked", "Close the Excel file and try again."))

        except Exception as e:

            err = str(e)

            self.root.after(0, lambda: self.log(f"❌ Update failed: {err}", "error"))

            self.root.after(0, lambda: messagebox.showerror("Error", f"Update failed:\n{err}"))

        finally:

            self.root.after(0, lambda: self.btn_update_students.config(

                state=tk.NORMAL, text="👥  Update Total Students"))



    def rebuild_banded_rows(self):

        if not self.template_path.exists():

            messagebox.showerror("Error", "Template file not found! Please create the template first.")

            return

        self.btn_rebuild_banding.config(state=tk.DISABLED, text="⏳  Rebuilding...")

        threading.Thread(target=self._do_rebuild_banded_rows, daemon=True).start()



    def _do_rebuild_banded_rows(self):

        try:

            self._create_backup("before_rebuild_banding")

            self.root.after(0, lambda: self.log("Rebuilding banded rows on all sheets...", "info"))

            # ── Migrate old 'Achievement' column header → 'Achievement or Remarks' ──
            try:
                from openpyxl import load_workbook as _lw
                _wb = _lw(str(self.template_path))
                if 'Achievements' in _wb.sheetnames:
                    _ws = _wb['Achievements']
                    for _cell in _ws[1]:
                        if _cell.value == 'Achievement':
                            _cell.value = 'Achievement or Remarks'
                            self.root.after(0, lambda: self.log(
                                "🔄 Migrated column 'Achievement' → 'Achievement or Remarks'", "info"))
                            break
                _wb.save(str(self.template_path))
                _wb.close()
            except Exception as _me:
                self.root.after(0, lambda: self.log(f"⚠️ Column migration skipped: {_me}", "warn"))

            template_builder = importlib.reload(create_primary_template_ix)

            template_builder.apply_styles_and_protection(total_rows=self.total_students.get())

            self.root.after(0, lambda: self.log("✅ Banded rows rebuilt successfully!", "ok"))

            self.root.after(0, lambda: messagebox.showinfo(

                "Done", "Banded rows rebuilt!\n\nAlternating row colours have been restored on all sheets."))

        except Exception as e:

            err = str(e)

            self.root.after(0, lambda: self.log(f"❌ Rebuild failed: {err}", "error"))

            self.root.after(0, lambda: messagebox.showerror("Error", f"Rebuild failed:\n{err}"))

        finally:

            self.root.after(0, lambda: self.btn_rebuild_banding.config(

                state=tk.NORMAL, text="🔁  Rebuild Banded Rows"))



    def open_template(self):

        if not self.template_path.exists():

            messagebox.showwarning("Not Found",

                f"Template not found at:\n{self.template_path}")

            return

        self.log("Opening template in Excel...")

        self._open_path(self.template_path)



    def backup_existing_template(self):

        if not self.template_path.exists():

            return None

        ts = datetime.now().strftime("%Y%m%d_%H%M%S")

        dest = self.backup_dir / f"primary_data_input_backup_{ts}.xlsx"

        try:

            shutil.copy2(self.template_path, dest)

            self.log(f"Backup created: {dest.name}", "ok")

            return dest

        except Exception as e:

            self.log(f"Backup failed: {e}", "warn")

            return None



    def _create_backup(self, label="auto"):

        """Binary-copy template_path into the backup/ folder before any in-place modification.

        Uses shutil.copy2 so the copy is byte-for-byte identical (all formatting,
        formulas, column widths, banded rows, etc. are preserved exactly as-is).
        Returns the destination Path on success, None on failure (non-fatal)."""

        if not self.template_path.exists():

            return None

        try:

            backup_dir = self.template_path.parent / 'backup'

            backup_dir.mkdir(exist_ok=True)

            ts   = datetime.now().strftime("%Y%m%d_%H%M%S")

            dest = backup_dir / f"{self.template_path.stem}_{label}_{ts}.xlsx"

            shutil.copy2(self.template_path, dest)

            self.log(f"✓ Backup saved: backup/{dest.name}", "ok")

            return dest

        except Exception as e:

            self.log(f"⚠️ Auto-backup skipped: {e}", "warn")

            return None



    def reset_template_with_backup(self):

        if not self.template_path.exists():

            self.create_template()

            return



        if not messagebox.askyesno("Confirm Reset",

            "This will create a backup of your current data, then make a fresh template.\n\n"

            f"Backup will be saved to:\n{self.backup_dir}\n\n"

            "Are you sure you want to reset?", icon='warning'):

            return



        self.log("Creating backup before reset...")

        backup = self.backup_existing_template()



        if backup:

            messagebox.showinfo("Backup Created",

                f"Your data has been backed up to:\n{backup}")

        else:

            if not messagebox.askyesno("Backup Failed",

                "Could not create backup. Continue anyway?", icon='warning'):

                return



        try:

            self.template_path.unlink()

            self.log("Old template removed")

        except Exception as e:

            messagebox.showerror("Error", f"Could not remove old template:\n{e}")

            return



        self.create_template()



    def create_template(self):

        subjects = [v.get().strip() for v in self.subject_vars if v.get().strip()]

        if len(subjects) < 5:

            messagebox.showwarning("Warning", "Enter at least 5 subjects first!")

            return



        try:

            with open(self.config_file, 'w') as f:

                json.dump({'subjects': subjects}, f, indent=2)

        except Exception as e:

            messagebox.showerror("Error", f"Failed to save subjects: {e}")

            return



        self.btn_template_action.config(state=tk.DISABLED, text="Creating...")

        self.log("Creating new template...")



        n = self.total_students.get()



        def run():

            try:

                create_primary_template_ix.main(total_rows=n)

                self.root.after(0, self._template_created_success)

            except Exception as e:

                self.root.after(0, lambda msg=str(e): self._show_error(msg))



        threading.Thread(target=run, daemon=True).start()



    def _template_created_success(self):

        self.log("Template created successfully!", "ok")

        self.check_system()

        self.data_file_path.set(str(self.template_path))

        self.validate_inputs()

        messagebox.showinfo("Success",

            f"Template created!\n{self.template_path}\n\n"

            "Tip: Use 'Save Subject Names' to update headers without losing data.")



    # =========================================================================

    # FILE SELECTION

    # =========================================================================



    def select_excel(self):

        f = filedialog.askopenfilename(

            title="Select Excel", filetypes=[("Excel files", "*.xlsx")],

            initialdir=self.base_dir)

        if not f:

            return

        src = Path(f)

        # If the chosen file is already the active primary data file, just use it
        if src.resolve() == self.template_path.resolve():

            self.data_file_path.set(str(self.template_path))

            self.validate_inputs()

            return

        # Confirm import with backup notice
        msg = f"Import '{src.name}' as primary data?\n\n"

        if self.template_path.exists():

            msg += f"The current primary_data_input.xlsx will be backed up to:\n{self.backup_dir}\n\n"

        msg += "Continue?"

        if not messagebox.askyesno("Import Excel", msg, icon='warning'):

            return

        # Backup existing primary data first
        if self.template_path.exists():

            backup = self.backup_existing_template()

            if backup:

                self.log(f"📦 Backed up old primary data → {backup.name}", "ok")

            else:

                if not messagebox.askyesno("Backup Failed",

                        "Could not back up the existing file. Continue anyway?",

                        icon='warning'):

                    return

        # Copy selected file as primary_data_input.xlsx
        try:

            shutil.copy2(src, self.template_path)

            self.log(f"✅ Imported '{src.name}' as {self.template_path.name}", "ok")

        except Exception as e:

            messagebox.showerror("Import Error", f"Could not copy file:\n{e}")

            return

        self.data_file_path.set(str(self.template_path))

        self.validate_inputs()



    def select_photos(self):

        folder = filedialog.askdirectory(title="Select Photos Folder",

                                         initialdir=self.base_dir)

        if not folder:

            return

        p = Path(folder)

        if p.resolve() != self.photos_dir.resolve():

            if messagebox.askyesno("Copy Photos?", "Copy photos to main directory?"):

                folder = self._copy_photos_to_basedir(folder)

        self.photos_path.set(folder)

        self.validate_inputs()



    def _copy_file_to_basedir(self, src: str, dest_name: str) -> str:

        dest = self.base_dir / dest_name

        try:

            shutil.copy2(src, dest)

            self.log(f"Copied {dest_name}", "ok")

            return str(dest)

        except Exception as e:

            messagebox.showerror("Copy Error", str(e))

            return src



    def _copy_photos_to_basedir(self, src_folder: str) -> str:

        src = Path(src_folder)

        self.photos_dir.mkdir(parents=True, exist_ok=True)

        try:

            copied = 0

            for item in src.iterdir():

                if item.is_file():

                    shutil.copy2(item, self.photos_dir / item.name)

                    copied += 1

            self.log(f"Copied {copied} photos", "ok")

        except Exception as e:

            messagebox.showerror("Copy Error", str(e))

        return str(self.photos_dir)



    def validate_inputs(self):

        excel_ok  = Path(self.data_file_path.get()).exists()

        photos_ok = Path(self.photos_path.get()).exists()

        self.btn_generate.config(

            state=tk.NORMAL if excel_ok and photos_ok else tk.DISABLED)



    # =========================================================================

    # GENERATION

    # =========================================================================



    def start_generation(self):

        subjects = [v.get().strip() for v in self.subject_vars if v.get().strip()]

        if len(subjects) < 5:

            messagebox.showwarning("Warning", "Please enter at least 5 subjects!")

            return



        try:

            with open(self.config_file, 'w') as f:

                json.dump({'subjects': subjects}, f, indent=2)

        except Exception as e:

            messagebox.showerror("Error", f"Failed to save subjects: {e}")

            return



        # Reset UI

        self.btn_generate.config(state=tk.DISABLED, text="Generating...")

        self.progress.config(mode='determinate', value=0, maximum=100)

        self.lbl_progress_detail.config(text="")

        self.log("-" * 60)

        self.log("Starting generation...", "info")



        # Clear the queue

        while not self._progress_queue.empty():

            try:

                self._progress_queue.get_nowait()

            except queue.Empty:

                break



        threading.Thread(target=self._generate_worker, daemon=True).start()

        self._poll_progress()



    def _progress_callback(self, current: int, total: int):

        """Called from generate_report_card_ix -- thread-safe via queue."""

        self._progress_queue.put((current, total))



    def _poll_progress(self):

        """Poll the queue and update the progress bar on the main thread."""

        try:

            while True:

                current, total = self._progress_queue.get_nowait()

                pct = int(current / max(total, 1) * 100)

                self.progress['value'] = pct

                self.lbl_progress_detail.config(

                    text=f"Student {current} of {total}  ({pct}%)")

        except queue.Empty:

            pass



        # Keep polling until generation finishes

        if self.btn_generate['state'] == tk.DISABLED:

            self.root.after(100, self._poll_progress)



    def _generate_worker(self):

        """Background thread -- calls both processing modules."""

        try:

            self.root.after(0, lambda: self.log(

                "Refreshing Excel styling to restore fonts, borders, and banded rows...", "info"))

            template_builder = importlib.reload(create_primary_template_ix)

            template_builder.apply_styles_and_protection(total_rows=self.total_students.get())

            self.root.after(0, lambda: self.log("Excel styling refreshed.", "ok"))



            # Step 1: compute complete data

            self.root.after(0, lambda: self.log("Step 1/2: Processing Excel data...", "info"))

            # FIX (Section 3.4): pass base_dir instead of os.chdir()

            create_complete_data_ix.main(base_dir=self.base_dir, exclude_skill_subject=self.exclude_skill_subject.get())



            # Step 2: render HTML reports

            self.root.after(0, lambda: self.log("Step 2/2: Generating HTML reports...", "info"))

            generate_report_card_ix.main(

                base_dir=self.base_dir,

                progress_callback=self._progress_callback,

                exclude_skill_subject=self.exclude_skill_subject.get(),

                roll_filter=self._get_roll_filter(),

            )



            self.root.after(0, self._generation_complete)

        except Exception as e:

            self.root.after(0, lambda msg=str(e): self._show_error(msg))



    def _generation_complete(self):

        self.progress['value'] = 100

        self.lbl_progress_detail.config(text="Done!")

        self.btn_generate.config(state=tk.NORMAL, text="▶  GENERATE REPORT CARDS")

        self.log("All reports generated successfully! ✓", "ok")

        self.status_text.set("Complete ✓")

        self.check_system()   # re-enables browser buttons

        messagebox.showinfo("Success",

            "Reports generated!\n\nClick:\n"

            "* 🌐 Open Dashboard in Browser  -- to view the interactive dashboard\n"

            "* 📄 All Students Report  -- to view all cards in one page\n"

            "* 📂 Open Output Folder  -- to see the generated files")



    def _show_error(self, msg: str):

        self.progress['value'] = 0

        self.lbl_progress_detail.config(text="")

        self.btn_generate.config(state=tk.NORMAL, text="▶  GENERATE REPORT CARDS")

        self.log(f"ERROR: {msg}", "error")

        messagebox.showerror("Generation Failed", msg)



    # =========================================================================

    # BROWSER / OPEN ACTIONS  (NEW)

    # =========================================================================



    def open_in_browser(self):

        """Open the dashboard index.html in the default browser."""

        target = self.dashboard_path

        if not target.exists():

            messagebox.showwarning("Not Found",

                "Dashboard not found. Generate reports first.")

            return

        self.log(f"Opening dashboard in browser: {target.name}", "info")

        webbrowser.open(target.as_uri())



    def open_combined_in_browser(self):

        """Open all_students_report.html in the default browser."""

        target = self.output_dir / 'all_students_report.html'

        if not target.exists():

            messagebox.showwarning("Not Found",

                "Combined report not found. Generate reports first.")

            return

        self.log(f"Opening combined report in browser: {target.name}", "info")

        webbrowser.open(target.as_uri())



    def open_student_picker(self):

        """

        Pop up a simple dialog listing all individual Report_*.html files

        so the teacher can pick any student and open it in the browser.

        """

        reports = sorted(self.output_dir.glob("Report_*.html"))

        if not reports:

            messagebox.showwarning("No Reports",

                "No individual reports found.\nGenerate reports first.")

            return



        # Build picker window

        win = tk.Toplevel(self.root)

        win.title("Open Student Report")

        win.geometry("500x460")

        win.resizable(True, True)

        win.grab_set()



        tk.Label(win, text="Select a student report to open:",

                 font=("Segoe UI", 11, "bold"), pady=10).pack()



        # Search box

        search_var = tk.StringVar()

        search_entry = tk.Entry(win, textvariable=search_var, font=("Segoe UI", 10))

        search_entry.pack(fill=tk.X, padx=15, pady=(0, 6))



        # Listbox

        frame_lb = tk.Frame(win)

        frame_lb.pack(fill=tk.BOTH, expand=True, padx=15)



        lb = tk.Listbox(frame_lb, font=("Consolas", 10), selectmode=tk.SINGLE,

                        activestyle='dotbox')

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

            self.log(f"Opened: {chosen}", "info")

            win.destroy()



        lb.bind("<Double-Button-1>", lambda e: _open())



        btn_row = tk.Frame(win)

        btn_row.pack(fill=tk.X, padx=15, pady=10)

        tk.Button(btn_row, text="🌐  Open in Browser", command=_open,

                  bg=CLR['blue'], fg="white", font=("Segoe UI", 10, "bold"),

                  padx=15, pady=6).pack(side=tk.LEFT, padx=(0, 8))

        tk.Button(btn_row, text="Cancel", command=win.destroy,

                  font=("Segoe UI", 10), padx=15, pady=6).pack(side=tk.LEFT)



        search_entry.focus_set()



    # =========================================================================

    # FILE-SYSTEM OPEN HELPERS

    # =========================================================================



    @staticmethod

    def _open_path(path: Path):

        """Open a file or folder with the OS default application."""

        if sys.platform == 'win32':

            os.startfile(path)

        elif sys.platform == 'darwin':

            subprocess.Popen(['open', str(path)])

        else:

            subprocess.Popen(['xdg-open', str(path)])



    def open_log_file(self):

        """Open the log file in the system default text editor."""

        if _get_log_path is None:

            messagebox.showinfo("Logging", "Shared logger module not available.")

            return

        log_path = _get_log_path('IX', self.base_dir)

        if log_path and log_path.exists():

            self._open_path(log_path)

        else:

            log_path_str = str(log_path) if log_path else "unknown"

            messagebox.showinfo("No Logs Yet",

                f"Log file not found yet.\n\nIt will be created at:\n{log_path_str}\n\nGenerate a report first.")



    def open_output_folder(self):

        self.output_dir.mkdir(parents=True, exist_ok=True)

        self._open_path(self.output_dir)



    # =========================================================================

    # FULL-SCREEN TOGGLE

    # =========================================================================



    def toggle_fullscreen(self, event=None):

        fs = self.root.attributes('-fullscreen')

        self.root.attributes('-fullscreen', not fs)

        return "break"



    def exit_fullscreen(self, event=None):

        self.root.attributes('-fullscreen', False)

        return "break"





# =============================================================================

# ENTRY POINT

# =============================================================================



if __name__ == "__main__":

    try:

        import pandas, openpyxl, jinja2

    except ImportError as e:

        _r = tk.Tk()

        _r.withdraw()

        messagebox.showerror("Missing Dependencies",

            f"Install required packages first:\n\n"

            f"  pip install pandas openpyxl jinja2\n\nError: {e}")

        sys.exit(1)



    root = tk.Tk()

    app = ReportCardGUI(root)

    root.mainloop()

