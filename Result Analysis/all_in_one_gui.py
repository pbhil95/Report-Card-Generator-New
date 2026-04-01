# -*- coding: utf-8 -*-
"""
JNV Result Analysis Generator  --  ALL IN ONE BATCH
Automatically discovers Class A/B files in a directory and delegates to individual generator logic.
"""

import os
import re
import sys
import threading
import traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd

# Import the core logic functions directly from the standalone modules
import result_analysis_gui as VI_VIII
import result_analysis_gui_ix as IX
import result_analysis_gui_xi as XI

# Colors
APP_VER    = "v1.0"
ACCENT     = "#2E4053"
ACCENT2    = "#5D6D7E"
BTN_GREEN  = "#239B56"
BTN_HOVER  = "#1D8348"
BG         = "#EAECEE"
WHITE      = "#FFFFFF"
FONT_MAIN  = ("Segoe UI", 10)
FONT_BOLD  = ("Segoe UI", 10, "bold")
FONT_SMALL = ("Segoe UI", 9)

class AllInOneApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"JNV All-in-One Batch Report Generator  {APP_VER}")
        self.resizable(False, False)
        self.configure(bg=BG)
        self._center(840, 640)
        self._build_ui()

    def _center(self, w, h):
        self.update_idletasks()
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _build_ui(self):
        self._build_header()
        
        body = tk.Frame(self, bg=BG, padx=20, pady=10)
        body.pack(fill='both', expand=True)

        self._build_config_card(body)
        self._build_log_card(body)
        self._build_footer()

    def _build_header(self):
        hdr = tk.Frame(self, bg=ACCENT, height=72)
        hdr.pack(fill='x')
        hdr.pack_propagate(False)
        tk.Label(hdr, text="JNV Batch Result Analysis  --  All Classes",
                 font=("Segoe UI", 15, "bold"), bg=ACCENT, fg=WHITE).pack(side='left', padx=20)
        tk.Label(hdr, text="Automatic multi-class processor",
                 font=("Segoe UI", 10), bg=ACCENT, fg='#D5DBDB').pack(side='left', padx=6)
        tk.Label(hdr, text=APP_VER,
                 font=("Segoe UI", 9), bg=ACCENT, fg='#ABB2B9').pack(side='right', padx=16)

    def _build_config_card(self, parent):
        fr = tk.LabelFrame(parent, text=" Batch Generation Settings ", font=FONT_BOLD,
                           bg=WHITE, fg=ACCENT, bd=2, relief='groove')
        fr.pack(fill='x', pady=8)

        # Input Directory
        tk.Label(fr, text="Input Directory:", font=FONT_MAIN, bg=WHITE).grid(
            row=0, column=0, padx=10, pady=8, sticky='w')
        self.in_dir = tk.StringVar()
        tk.Entry(fr, textvariable=self.in_dir, width=60, font=FONT_SMALL,
                 state='readonly', readonlybackground='#FDFEFE').grid(
            row=0, column=1, padx=4, pady=8)
        tk.Button(fr, text="Browse...", font=FONT_MAIN, bg=ACCENT2, fg=WHITE,
                  activebackground=ACCENT, activeforeground=WHITE,
                  relief='flat', padx=10, cursor='hand2',
                  command=self._browse_in).grid(row=0, column=2, padx=10, pady=8)

        # Output Directory
        tk.Label(fr, text="Output Folder:", font=FONT_MAIN, bg=WHITE).grid(
            row=1, column=0, padx=10, pady=8, sticky='w')
        self.out_dir = tk.StringVar()
        tk.Entry(fr, textvariable=self.out_dir, width=60, font=FONT_SMALL,
                 state='readonly', readonlybackground='#FDFEFE').grid(
            row=1, column=1, padx=4, pady=8)

        # School Name
        tk.Label(fr, text="School Name:", font=FONT_MAIN, bg=WHITE).grid(
            row=2, column=0, padx=10, pady=8, sticky='w')
        self.school_var = tk.StringVar(value="Jawahar Navodaya Vidyalaya")
        tk.Entry(fr, textvariable=self.school_var, width=64, font=FONT_MAIN).grid(
            row=2, column=1, padx=4, pady=8, sticky='w', columnspan=2)

        # Options
        self.exclude_skills_var = tk.BooleanVar(value=True)
        tk.Checkbutton(fr, text="Exclude Skill Subjects from Total/Percentage (Art/PE/Voc/Automotive)",
                       variable=self.exclude_skills_var, font=FONT_MAIN, bg=WHITE).grid(
            row=3, column=0, columnspan=3, padx=10, pady=8, sticky='w')

        # Action Buttons
        btn_fr = tk.Frame(parent, bg=BG)
        btn_fr.pack(fill='x', pady=4)

        self.gen_btn = tk.Button(
            btn_fr, text="* Start Batch Processing",
            font=("Segoe UI", 12, "bold"), bg=BTN_GREEN, fg=WHITE,
            activebackground=BTN_HOVER, activeforeground=WHITE,
            relief='flat', padx=22, pady=10, cursor='hand2',
            command=self._on_generate)
        self.gen_btn.pack(side='left')

        self.open_btn = tk.Button(
            btn_fr, text="Open Output Folder",
            font=FONT_MAIN, bg='#85929E', fg=WHITE,
            activebackground='#5D6D7E', activeforeground=WHITE,
            relief='flat', padx=12, pady=10, cursor='hand2',
            state='disabled', command=self._open_output)
        self.open_btn.pack(side='left', padx=12)

        self.progress = ttk.Progressbar(btn_fr, mode='indeterminate', length=200)
        self.progress.pack(side='right', padx=10)

    def _build_log_card(self, parent):
        fr = tk.LabelFrame(parent, text=" Application Log ", font=FONT_BOLD,
                           bg=BG, fg=ACCENT, bd=1, relief='groove')
        fr.pack(fill='both', expand=True, pady=(8, 0))

        self.log_text = tk.Text(
            fr, height=12, font=("Consolas", 10),
            bg='#17202A', fg='#EAECEE',
            insertbackground=WHITE, relief='flat',
            state='disabled', wrap='word')
        self.log_text.pack(fill='both', expand=True, padx=4, pady=4)

        sb = ttk.Scrollbar(self.log_text, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')

        self.log_text.tag_configure('ok',    foreground='#2ECC71')
        self.log_text.tag_configure('error', foreground='#E74C3C')
        self.log_text.tag_configure('info',  foreground='#5DADE2')
        self.log_text.tag_configure('dim',   foreground='#808B96')
        self.log_text.tag_configure('head',  foreground='#F1C40F')

    def _build_footer(self):
        ft = tk.Frame(self, bg='#D5DBDB', height=24)
        ft.pack(fill='x', side='bottom')
        ft.pack_propagate(False)
        tk.Label(ft,
                 text="Place files like 'VI-A_primary_...xlsx' and 'VI-B_...', select their folder, and click start.",
                 font=("Segoe UI", 8), bg='#D5DBDB', fg=ACCENT).pack(side='left', padx=10)

    # ---- HELPERS ---------------------------------------------------

    def _browse_in(self):
        d = filedialog.askdirectory(title="Select Folder containing Primary Input Excel Files")
        if d:
            self.in_dir.set(d)
            self.out_dir.set(os.path.join(d, "Combined_Reports"))

    def _log(self, msg, tag='info'):
        self.log_text.configure(state='normal')
        self.log_text.insert('end', msg + '\n', tag)
        self.log_text.see('end')
        self.log_text.configure(state='disabled')
        self.update_idletasks()

    def _open_output(self):
        p = self.out_dir.get()
        if p and os.path.isdir(p):
            os.startfile(p)

    def _validate(self):
        if not self.in_dir.get().strip():
            messagebox.showerror("Error", "Please select an input directory.")
            return False
        return True

    # ---- GENERATOR -------------------------------------------------

    def _on_generate(self):
        if not self._validate():
            return
        self.gen_btn.config(state='disabled')
        self.open_btn.config(state='disabled')
        self.progress.start(15)
        self.log_text.configure(state='normal')
        self.log_text.delete('1.0', 'end')
        self.log_text.configure(state='disabled')
        threading.Thread(target=self._run, daemon=True).start()

    def _run(self):
        input_dir = self.in_dir.get().strip()
        out_root  = self.out_dir.get().strip()
        school    = self.school_var.get().strip()
        exc_skill = self.exclude_skills_var.get()

        if not os.path.isdir(input_dir):
            self._log("? Invalid input directory.", "error")
            self.after(0, self._on_error)
            return

        os.makedirs(out_root, exist_ok=True)
        self._log(f"Output directory initialized at: {out_root}", "dim")

        # Scan folder for class files
        self._log(f"Scanning folder: {input_dir}", "head")
        classes = {}
        for fname in os.listdir(input_dir):
            if not fname.endswith('.xlsx') and not fname.endswith('.xls'):
                continue
            # Match VI-A, IX-B format
            m = re.match(r'^([IVX]+)-([A-Z])_.*\.xlsx?$', fname, re.IGNORECASE)
            if m:
                cls_name = m.group(1).upper()
                sec_name = m.group(2).upper()
                if cls_name not in classes:
                    classes[cls_name] = {}
                classes[cls_name][sec_name] = os.path.join(input_dir, fname)

        if not classes:
            self._log("? No valid class files found (format: [CLASS]-[SEC]_...xlsx)", "error")
            self._log("  e.g., 'VI-A_data.xlsx', 'IX-B_input.xlsx'", "dim")
            self.after(0, self._on_error)
            return

        self._log(f"Found files for {len(classes)} classes: {', '.join(sorted(classes.keys()))}", "ok")

        for cls_name in sorted(classes.keys()):
            self._log(f"\n==========================================", "dim")
            self._log(f"Processing Class: {cls_name}", "head")
            secs = classes[cls_name]
            
            if 'A' not in secs or 'B' not in secs:
                self._log(f"  ? Skipping {cls_name}. Missing paired A and B sections. Found: {list(secs.keys())}", "error")
                continue
            
            pa = secs['A']
            pb = secs['B']
            la = f"{cls_name}-A"
            lb = f"{cls_name}-B"
            out_file = os.path.join(out_root, f"Class_{cls_name}_Result_Analysis.xlsx")

            try:
                if cls_name in ['VI', 'VII', 'VIII']:
                    self._run_vi_viii(cls_name, la, lb, pa, pb, out_file, school, exc_skill)
                elif cls_name in ['IX', 'X']:
                    self._run_ix(cls_name, la, lb, pa, pb, out_file, school, exc_skill)
                elif cls_name in ['XI', 'XII']:
                    self._run_xi(cls_name, la, lb, pa, pb, out_file, school, exc_skill)
                else:
                    self._log(f"  ? Unsupported class format logic for: {cls_name}", "error")
            except Exception as e:
                self._log(f"  ? Exception processing {cls_name}: {e}", "error")
                self._log(traceback.format_exc(), 'dim')

        self._log(f"\n==========================================", "dim")
        self._log(f"v Batch processing execution finished!", "ok")
        self.after(0, self._on_success)


    def _run_vi_viii(self, cls_name, la, lb, pa, pb, out_file, school, exc_skill):
        self._log(f"  -> Initializing VI-VIII logic processor...", "dim")
        log_fn = lambda m: self._log("      " + m, 'dim')
        
        # We need to manually inject class name handling inside write_excel text
        rows_a = VI_VIII.load_section(la, pa, exclude_skills=exc_skill, log_fn=log_fn)
        rows_b = VI_VIII.load_section(lb, pb, exclude_skills=exc_skill, log_fn=log_fn)

        df = pd.DataFrame(rows_a + rows_b)
        df['Rank']  = df['Percentage'].rank(method='min', ascending=False).astype(int)
        df['Grade'] = df['Percentage'].apply(VI_VIII.get_grade)

        sec_order = {la: 0, lb: 1}
        df['_ord'] = df['Section'].map(sec_order)
        df = df.sort_values(['_ord', 'Roll']).reset_index(drop=True)
        df.drop(columns=['_ord'], inplace=True)

        VI_VIII.write_excel(df, la, lb, out_file, school, class_name=cls_name, exclude_skills=exc_skill, log_fn=log_fn)
        self._log(f"  v Successfully saved: {os.path.basename(out_file)}", "ok")


    def _run_ix(self, cls_name, la, lb, pa, pb, out_file, school, exc_skill):
        self._log(f"  -> Initializing IX logic processor...", "dim")
        log_fn = lambda m: self._log("      " + m, 'dim')

        # the ix script has DEFAULT_SUBJECTS
        subjects = IX.DEFAULT_SUBJECTS

        rows_a = IX.load_section_ix(la, pa, subjects, exclude_skills=exc_skill, log_fn=log_fn)
        rows_b = IX.load_section_ix(lb, pb, subjects, exclude_skills=exc_skill, log_fn=log_fn)

        df = pd.DataFrame(rows_a + rows_b)
        df['Rank']   = df['Percentage'].rank(method='min', ascending=False).astype(int)
        df['Grade']  = df['Percentage'].apply(IX.get_grade)
        df['Result'] = df.apply(lambda r: IX.get_result(r, subjects), axis=1)

        sec_order = {la: 0, lb: 1}
        df['_ord'] = df['Section'].map(sec_order)
        df = df.sort_values(['_ord', 'Roll']).reset_index(drop=True)
        df.drop(columns=['_ord'], inplace=True)

        # IX logic hardcodes 'Class IX' in its worksheet, so we can't easily override the class string but it builds fine
        IX.write_excel_ix(df, subjects, la, lb, out_file, school, exclude_skills=exc_skill, log_fn=log_fn)
        self._log(f"  v Successfully saved: {os.path.basename(out_file)}", "ok")


    def _run_xi(self, cls_name, la, lb, pa, pb, out_file, school, exc_skill):
        self._log(f"  -> Initializing XI logic processor...", "dim")
        log_fn = lambda m: self._log("      " + m, 'dim')

        rows_a, subjs_a = XI.load_section_xi(la, pa, exclude_skills=exc_skill, log_fn=log_fn)
        rows_b, subjs_b = XI.load_section_xi(lb, pb, exclude_skills=exc_skill, log_fn=log_fn)

        names_a_lower = {s['name'].lower(): s['name'] for s in subjs_a}
        rename_b = {}
        for s in subjs_b:
            canonical = names_a_lower.get(s['name'].lower())
            if canonical and canonical != s['name']:
                rename_b[s['name']] = canonical

        for row in rows_b:
            for old, new in rename_b.items():
                if old in row:
                    row[new] = row.pop(old)
        for s in subjs_b:
            if s['name'] in rename_b:
                s['name'] = rename_b[s['name']]

        df = pd.DataFrame(rows_a + rows_b)
        df['Rank']  = df['Percentage'].rank(method='min', ascending=False).astype(int)
        df['Grade'] = df['Percentage'].apply(XI.get_grade)

        all_subj_names = [s['name'] for s in subjs_a]
        for s in subjs_b:
            if s['name'] not in all_subj_names:
                all_subj_names.append(s['name'])
        df['Result'] = df.apply(lambda r: XI.get_result(r, all_subj_names), axis=1)

        sec_order = {la: 0, lb: 1}
        df['_ord'] = df['Section'].map(sec_order)
        df = df.sort_values(['_ord', 'Roll']).reset_index(drop=True)
        df.drop(columns=['_ord'], inplace=True)

        XI.write_excel_xi(df, subjs_a, subjs_b, la, lb, out_file, school, exclude_skills=exc_skill, log_fn=log_fn)
        self._log(f"  v Successfully saved: {os.path.basename(out_file)}", "ok")

    def _on_success(self):
        self.progress.stop()
        self.gen_btn.config(state='normal')
        self.open_btn.config(state='normal', bg=BTN_GREEN)
        
    def _on_error(self):
        self.progress.stop()
        self.gen_btn.config(state='normal')

if __name__ == '__main__':
    app = AllInOneApp()
    app.mainloop()
