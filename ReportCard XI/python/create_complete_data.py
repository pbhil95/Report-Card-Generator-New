import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side
import os
import sys
import traceback
from pathlib import Path
import ctypes  # For Windows hidden attribute

OPTED_MARK = "\u2713"
NOT_OPTED_MARK = "\u2717"
LEGACY_OPTED_MARKS = {OPTED_MARK, "\u2714", "✓", "\u2713"}
LEGACY_NOT_OPTED_MARKS = {NOT_OPTED_MARK, "\u2718", "✗", "\u2717"}


def normalize_choice_mark(value):
    if value is None:
        return value

    text = str(value).strip()
    if text in LEGACY_OPTED_MARKS:
        return OPTED_MARK
    if text in LEGACY_NOT_OPTED_MARKS:
        return NOT_OPTED_MARK
    return value

class CompleteDataGeneratorCLI:
    def __init__(self):
        # Determine base directory based on frozen state
        if getattr(sys, 'frozen', False):
            # Running as PyInstaller executable
            base_dir = Path(sys.executable).parent
        else:
            # Running as script: go up from python/ folder to root
            base_dir = Path(__file__).parent.parent
        
        # Create hidden data directory
        self.cache_dir = base_dir / '_data'
        self.cache_dir.mkdir(exist_ok=True)
        
        # Hide the directory on Windows
        if sys.platform == 'win32':
            try:
                ctypes.windll.kernel32.SetFileAttributesW(str(self.cache_dir), 2)  # 2 = FILE_ATTRIBUTE_HIDDEN
            except:
                pass
        
        # Input is in root (visible to user)
        self.input_file = base_dir / "primary_data_input.xlsx"
        
        # Output is in hidden cache (protected from user)
        self.output_file = self.cache_dir / "complete_data.xlsx"
        
    def log(self, message):
        msg = f"> {message}"
        print(msg)
        # GUI apps might have stdout=None but stderr usually works
        if sys.stdout:
            sys.stdout.flush()
        elif sys.stderr:
            sys.stderr.write(msg + "\n")
            sys.stderr.flush()
        
    def generate_data(self):
        """Returns tuple: (success: bool, message: str)"""
        import traceback
        import stat
        try:
            # Check input file exists
            if not self.input_file.exists():
                error_msg = f"Input file not found:\n{self.input_file}\n\nPlease ensure 'primary_data_input.xlsx' is in the main folder."
                print(f"❌ {error_msg}")
                return False, error_msg
            # Check if input file is locked by Excel
            try:
                with open(self.input_file, 'rb') as f:
                    f.read(1)
            except PermissionError:
                return False, "The Excel file is locked!\n\nClose 'primary_data_input.xlsx' in Excel first."
            except Exception as e:
                return False, f"Cannot read input file: {e}"
            
            # Ensure output directory exists
            try:
                self.cache_dir.mkdir(parents=True, exist_ok=True)
            except Exception as e:
                return False, f"Cannot create _data folder: {e}"
            
            # CRITICAL FIX: Remove old file if it exists (prevents Permission Denied)
            if self.output_file.exists():
                try:
                    # Remove read-only/hidden attributes first
                    os.chmod(self.output_file, stat.S_IWRITE)
                    self.output_file.unlink()  # Delete file
                    print(f"DEBUG: Removed old file")
                except PermissionError:
                    # Try to rename it instead of delete (Windows fallback)
                    try:
                        backup_name = self.output_file.with_suffix('.xlsx.old')
                        if backup_name.exists():
                            backup_name.unlink()
                        self.output_file.rename(backup_name)
                        print(f"DEBUG: Renamed locked file to {backup_name}")
                    except Exception as e2:
                        return False, f"The data file is locked by another program (Excel or Antivirus).\n\nClose all Excel windows and try again.\n\nTechnical: {e2}"
                except Exception as e:
                    return False, f"Cannot delete old data file: {e}"
            # Run the processing
            self._full_process()
            # Hide the output file on Windows
            if sys.platform == 'win32' and self.output_file.exists():
                try:
                    import ctypes
                    ctypes.windll.kernel32.SetFileAttributesW(str(self.output_file), 2)
                except:
                    pass
            return True, "Success"
        except Exception as e:
            error_msg = f"{str(e)}\n\n{traceback.format_exc()}"
            print(error_msg)
            return False, error_msg       
                 
    def _full_process(self):
        temp_path = None
        try:
            input_path = self.input_file
            output_path = self.output_file
            output_dir = os.path.dirname(os.path.abspath(output_path))
            temp_path = os.path.join(output_dir, "temp_calc_file.xlsx")
            self.log("="*60)
            self.log("STARTING PROCESS (V6 - Integer Mode)...")
            self.log(f"Input (Parent):  {input_path}")
            self.log(f"Output (Python): {output_path}")
            self.log("="*60)
            
            # Step 1: Create temp file (with Subject_Master cleaning)
            self._create_temp_file(input_path, temp_path)
            
            # Step 2: Generate complete data
            self._generate_complete_data(temp_path, output_path)
            
            # Cleanup
            if os.path.exists(temp_path):
                os.remove(temp_path)
                self.log("Cleaned up temp file")
            
            self.log("="*60)
            self.log("✅ SUCCESS! All marks converted to integers.")
            self.log(f"📁 File saved: {output_path}")
            
        except Exception as e:
            if temp_path and os.path.exists(temp_path):
                try: 
                    os.remove(temp_path)
                except: 
                    pass
            raise e
    
    def _create_temp_file(self, input_path, temp_path):
        """Create temp file with calculated values, cleaning Subject_Master"""
        self.log("Creating temp file (cleaning Subject_Master)...")
        
        wb_source = load_workbook(input_path, data_only=True)
        from openpyxl import Workbook
        wb_temp = Workbook()
        wb_temp.remove(wb_temp.active)
        
        total = len(wb_source.sheetnames)
        for idx, sheet_name in enumerate(wb_source.sheetnames, 1):
            if idx % 3 == 0 or idx == total:
                self.log(f"  Processing sheet {idx}/{total}...")
                
            ws_source = wb_source[sheet_name]
            ws_temp = wb_temp.create_sheet(title=sheet_name)
            
            if sheet_name == 'Subject_Master':
                # FIX: Remove first 4 rows. Header is at row 5.
                # Shift data up by 4 rows so Header becomes Row 1.
                rows_copied = 0
                for row in ws_source.iter_rows(min_row=5): # Start reading from Row 5
                    for cell in row:
                        # Write to Row - 4 (e.g., Row 5 -> Row 1)
                        new_cell = ws_temp.cell(row=cell.row - 4, column=cell.column)
                        new_cell.value = cell.value
                    rows_copied += 1
                self.log(f"  Cleaned Subject_Master: Kept {rows_copied} rows")
            else:
                # Copy other sheets as-is
                for row in ws_source.iter_rows():
                    for cell in row:
                        new_cell = ws_temp[cell.coordinate]
                        if cell.value is not None:
                            new_cell.value = cell.value
            
            # Copy column widths
            for col_letter, col_dim in ws_source.column_dimensions.items():
                ws_temp.column_dimensions[col_letter].width = col_dim.width
        
        wb_source.close()
        wb_temp.save(temp_path)
        wb_temp.close()
        self.log("✓ Temp file created")
    
    def _generate_complete_data(self, temp_path, output_path):
        """Generate final file with proper headers and calculations - ALL INTEGERS"""
        self.log("Reading Subject Master...")
        
        # Read Subject Master - Header is now at Row 0 (Excel Row 1)
        try:
            subj_master = pd.read_excel(temp_path, sheet_name='Subject_Master', header=0, engine='openpyxl')
        except:
            subj_master = pd.read_excel(temp_path, sheet_name='Subject_Master', engine='openpyxl')
        
        subj_master = subj_master.dropna(subset=['Subject Name'])
        subj_master['Subject Name'] = subj_master['Subject Name'].astype(str).str.strip()
        subj_master = subj_master[subj_master['Subject Name'] != '']
        
        subjects = subj_master['Subject Name'].tolist()
        theory_max = {}
        for _, row in subj_master.iterrows():
            subj_name = str(row['Subject Name']).strip()
            max_mark = pd.to_numeric(row['Theory Max Marks'], errors='coerce')
            theory_max[subj_name] = max_mark if not pd.isna(max_mark) else 80
        
        self.log(f"Subjects found: {subjects}")
        
        # Read Student Info and FILTER VALID STUDENTS
        student_info = pd.read_excel(temp_path, sheet_name='STUDENT INFO', engine='openpyxl')
        student_info['_row'] = student_info.index
        students = student_info[['Roll', 'Name', '_row']].copy()

        # Normalize + strict validity filters (match IX/VI-VIII behavior)
        students['Name'] = students['Name'].astype(str).str.strip()
        students['Roll'] = pd.to_numeric(students['Roll'], errors='coerce')
        students = students[
            (students['Roll'].notna()) &
            (students['Roll'] > 0) &
            (students['Name'] != '') &
            (students['Name'].str.lower() != 'nan')
        ].copy()
        valid_row_idx = students['_row'].astype(int).tolist()
        students = students.drop(columns=['_row']).reset_index(drop=True)
        
        student_count = len(students)
        self.log(f"Valid Students found: {student_count}")

        # Per-sheet NA mask: sheet_na_mask[sheet_key][subj] = bool array (student_count,)
        # True  = that cell was explicitly "NA" (Not Applicable)
        #         excluded from BOTH numerator AND the max-marks denominator.
        # AB (Absent) cells store 0 and ARE counted in the denominator.
        _sm_keys = ['pwt1','pwt2','pwt3','pwt4','t1_prac','t2_prac','hy','annual']
        sheet_na_mask = {
            k: {s: np.zeros(student_count, dtype=bool) for s in subjects}
            for k in _sm_keys
        }
        # AB mask mirrors NA mask � tracks which cells had 'AB'/'ABSENT'
        # so we can patch them back to string 'AB' after calculations.
        sheet_ab_mask = {
            k: {s: np.zeros(student_count, dtype=bool) for s in subjects}
            for k in _sm_keys
        }
        na_log = []  # human-readable NA summary shown after processing
        ab_log = []  # human-readable AB summary
        # Track blank cells specifically for HY and Annual sheets.
        # Blank UTs/Practicals are auto-NA'd at read time; HY/Annual blanks are
        # kept as 0 for now but used later to infer NA when all UTs are also NA.
        sheet_blank_mask = {
            k: {s: np.zeros(student_count, dtype=bool) for s in subjects}
            for k in ['hy', 'annual']
        }

        # Read marks sheets
        marks_data = {}
        sheet_map = {
            'pwt1': 'Marks in PWT-1', 'pwt2': 'Marks in PWT-2',
            'pwt3': 'Marks in PWT-3', 'pwt4': 'Marks in PWT-4',
            't1_prac': 'T1 Practical-IA Marks', 't2_prac': 'T2 Practical-IA Marks',
            'hy': 'Half Yearly Exam', 'annual': 'Annual Exam'
        }
        
        _NA_STRINGS = {'NA', 'N/A', 'N.A', 'N.A.', 'NOT APPLICABLE'}
        _AB_STRINGS = {'AB', 'ABSENT'}

        rolls = students['Roll'].astype(int).tolist()

        for key, sheet_name in sheet_map.items():
            try:
                df_raw = pd.read_excel(temp_path, sheet_name=sheet_name, header=None, engine='openpyxl')
                data_start_row = 1
                data_rows = df_raw.iloc[data_start_row:, :].reset_index(drop=True)

                # Build a Roll-indexed table so marks align by Roll (not row order)
                if data_rows.shape[1] < 1:
                    roll_series = pd.Series([], dtype=float)
                else:
                    roll_series = pd.to_numeric(data_rows.iloc[:, 0], errors='coerce')

                if roll_series.dropna().empty:
                    # Roll values not numeric (often formula cells). Fall back to row-order alignment.
                    self.log(f"WARNING: '{sheet_name}' Roll values not numeric � using row order.")
                    df_pos = pd.DataFrame()
                    for i, subj in enumerate(subjects):
                        col_idx = 2 + i  # subjects start from column C
                        if col_idx < data_rows.shape[1]:
                            df_pos[subj] = data_rows.iloc[:, col_idx]
                        else:
                            df_pos[subj] = None
                    df_aligned = df_pos.reindex(valid_row_idx).reset_index(drop=True)
                else:
                    df_marks = pd.DataFrame()
                    df_marks['Roll'] = roll_series
                    for i, subj in enumerate(subjects):
                        col_idx = 2 + i  # subjects start from column C
                        if col_idx < data_rows.shape[1]:
                            df_marks[subj] = data_rows.iloc[:, col_idx]
                        else:
                            df_marks[subj] = None

                    # Drop rows without valid Roll, de-duplicate, then align to student order
                    df_marks = df_marks.dropna(subset=['Roll'])
                    if not df_marks.empty and df_marks['Roll'].duplicated().any():
                        dupes = df_marks.loc[df_marks['Roll'].duplicated(), 'Roll'].tolist()
                        self.log(f"WARNING: Duplicate Roll(s) in '{sheet_name}': {dupes}. Using first occurrence.")
                        df_marks = df_marks.drop_duplicates(subset=['Roll'], keep='first')

                    if not df_marks.empty:
                        df_marks['Roll'] = df_marks['Roll'].astype(int)
                        df_marks = df_marks.set_index('Roll')

                    df_aligned = df_marks.reindex(rolls) if not df_marks.empty else pd.DataFrame(index=rolls, columns=subjects)

                result = students.copy()
                for i, subj in enumerate(subjects):
                    numeric_vals = np.zeros(student_count, dtype=float)
                    if subj in df_aligned.columns:
                        raw_col = df_aligned[subj]
                        # Which sheets hold marks where a blank means "not conducted"
                        # (i.e. UTs, Practicals) vs "student scored 0".
                        # For UT and Practical sheets: blank = NA (not conducted).
                        # For HY / Annual: blank = genuinely missing data (kept as 0 with warning).
                        _blank_is_na_sheets = {'pwt1','pwt2','pwt3','pwt4','t1_prac','t2_prac'}
                        for row_idx in range(student_count):
                            v = raw_col.iloc[row_idx] if row_idx < len(raw_col) else None
                            is_blank = (v is None) or (isinstance(v, float) and pd.isna(v))
                            cell_str = '' if is_blank else str(v).strip().upper()
                            if cell_str in _NA_STRINGS or (is_blank and key in _blank_is_na_sheets):
                                # Explicit NA text, OR blank in a UT/Practical sheet
                                # -> treat as Not Applicable (exclude from denominator)
                                sheet_na_mask[key][subj][row_idx] = True
                                roll_no = students.iloc[row_idx]['Roll'] if row_idx < student_count else '?'
                                if cell_str in _NA_STRINGS:
                                    na_log.append(f"  Roll {int(roll_no):>3} | {subj:<25} | {sheet_name} [NA]")
                                else:
                                    na_log.append(f"  Roll {int(roll_no):>3} | {subj:<25} | {sheet_name} [blank->NA]")
                            elif cell_str in _AB_STRINGS:
                                numeric_vals[row_idx] = 0  # AB = 0 marks, counted in denominator
                                sheet_ab_mask[key][subj][row_idx] = True
                                roll_no = students.iloc[row_idx]['Roll'] if row_idx < student_count else '?'
                                ab_log.append(f"  Roll {int(roll_no):>3} | {subj:<25} | {sheet_name}")
                            elif not is_blank:
                                try:
                                    numeric_vals[row_idx] = float(v)
                                except (ValueError, TypeError):
                                    numeric_vals[row_idx] = 0.0
                            else:
                                # blank in HY/Annual -> stays 0.0 for now, but track it
                                # so the calculation loop can infer NA if both UTs are NA
                                if key in sheet_blank_mask:
                                    sheet_blank_mask[key][subj][row_idx] = True
                    result[subj] = np.round(numeric_vals[:student_count]).astype(int)
                marks_data[key] = result
                self.log(f"✓ Processed: {sheet_name}")
            except Exception as e:
                self.log(f"⚠️ {sheet_name} Error: {e}")
                result = students.copy()
                for subj in subjects:
                    result[subj] = 0
                marks_data[key] = result
        
        self.log("Building output file...")
        
        # Write output file
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            
            # Copy sheets 1-3 (Subject_Master will be the cleaned version from temp)
            copy_sheets = ['SCHOOL INFO', 'STUDENT INFO', 'Subject_Master']
            for sheet in copy_sheets:
                try:
                    pd.read_excel(temp_path, sheet_name=sheet, engine='openpyxl').to_excel(writer, sheet_name=sheet, index=False)
                except: 
                    pass
            
            # Sheet 4: Subject_Combination - Fixed Alignment + Populate
            try:
                df_combo = pd.read_excel(temp_path, sheet_name='Subject_Combination', header=None, engine='openpyxl')
                combo_start_row = 4 # Data starts at row 5 (index 4)
                end_row = min(combo_start_row + student_count, len(df_combo))
                combo_raw = df_combo.iloc[combo_start_row:end_row, 2:2+len(subjects)]
                
                combo_data = students.copy()
                for i, subj in enumerate(subjects):
                    if i < combo_raw.shape[1]:
                        vals = [normalize_choice_mark(v) for v in list(combo_raw.iloc[:, i].values)]
                        while len(vals) < student_count: 
                            vals.append(None)
                        combo_data[subj] = vals[:student_count]
                    else:
                        combo_data[subj] = '✓' 
                
                combo_data.to_excel(writer, sheet_name='Subject_Combination', index=False)
                self.log(f"Fixed & Populated: Subject_Combination")
            except Exception as e:
                self.log(f"Error Subject_Combination: {e}")
            
            # Sheets 5-12: Raw marks sheets are written AFTER calculations
            # so that NA / AB cells are patched to the correct string BEFORE saving.
            marks_list = [
                ('Marks in PWT-1', 'pwt1'), ('Marks in PWT-2', 'pwt2'),
                ('Marks in PWT-3', 'pwt3'), ('Marks in PWT-4', 'pwt4'),
                ('T1 Practical-IA Marks', 't1_prac'), ('T2 Practical-IA Marks', 't2_prac'),
                ('Half Yearly Exam', 'hy'), ('Annual Exam', 'annual')
            ]
            # (Write deferred � see after calculations)
            
            # Sheets 13-18: Other Sheets - Correct Alignment + SMART DEFAULTS
            other_sheets = ['Co-Scholastic', 'Discipline', 'Bagless Days', 'Attendance', 'Achievements', 'General Studies', 'Skill Subject']
            for sheet in other_sheets:
                try:
                    df_raw = pd.read_excel(temp_path, sheet_name=sheet, engine='openpyxl')
                    result = students.copy()
                    
                    cols_to_copy = [c for c in df_raw.columns if c not in ['Roll', 'Name'] and not str(c).startswith('Unnamed')]
                    
                    for col in cols_to_copy:
                        vals = list(df_raw[col].values)
                        while len(vals) < student_count:
                            vals.append(None)
                        
                        # Apply Smart Defaults if missing
                        clean_vals = []
                        for v in vals[:student_count]:
                            if pd.isna(v) or str(v).strip() == '':
                                if 'Grade' in col:
                                    v = 'A1'
                                elif 'SEWA' in col or 'Phy Ed' in col:
                                    v = 'A'
                                elif 'Discipline' in col: 
                                    v = 'A'
                                elif 'Vacation' in col or 'School' in col: 
                                    v = 'YES'
                                elif 'Present' in col: 
                                    v = 180
                                elif 'Total' in col: 
                                    v = 200
                            clean_vals.append(v)
                        
                        result[col] = clean_vals
                        
                    result.to_excel(writer, sheet_name=sheet, index=False)
                    self.log(f"Populated: {sheet} (with defaults)")
                except Exception as e:
                    self.log(f"Error {sheet}: {e}")
                    try: 
                        pd.read_excel(temp_path, sheet_name=sheet, engine='openpyxl').to_excel(writer, sheet_name=sheet, index=False)
                    except: 
                        pass
            
            # -- Calculate results (NA-aware) -----------------------------
            # For each subject and each student, denominators are reduced by
            # the max marks of any component that is explicitly NA:
            #
            #   best_ut12 NA  -> remove 40 from hy_max
            #   best_ut34 NA  -> remove 40 from yearly_max
            #   t1_prac NA    -> use t2_prac directly (no averaging with 0)
            #   both prac NA  -> practical excluded from grand_total
            #   all inputs NA -> grand_total = "NA"
            self.log("Calculating results (NA-aware Integer Mode)...")
            calc = {}
            for name in ['best_ut12', 'best_ut34', 'hy_total', 'hy_conv', 'term1_wt',
                         'yearly_total', 'yearly_conv', 'term2_wt', 'theory_final_100',
                         'theory_final_mm', 'practical_avg', 'grand_total']:
                calc[name] = students.copy()

            def _patch_na(float_arr, na_mask_bool, na_str='NA'):
                """Round to int, then overwrite NA positions with the string 'NA'."""
                out = np.round(float_arr).astype(int).astype(object)
                out[na_mask_bool] = na_str
                return out

            for subj in subjects:
                tm = float(theory_max[subj])   # e.g. 80

                # -- per-student NA flags for each raw input --------------
                na1   = sheet_na_mask['pwt1'][subj]
                na2   = sheet_na_mask['pwt2'][subj]
                na3   = sheet_na_mask['pwt3'][subj]
                na4   = sheet_na_mask['pwt4'][subj]
                nahy  = sheet_na_mask['hy'][subj]
                naan  = sheet_na_mask['annual'][subj]
                natp1 = sheet_na_mask['t1_prac'][subj]
                natp2 = sheet_na_mask['t2_prac'][subj]

                # -- raw numeric values (NA cells were stored as 0) -------
                v1  = marks_data['pwt1'][subj].values.astype(float)
                v2  = marks_data['pwt2'][subj].values.astype(float)
                v3  = marks_data['pwt3'][subj].values.astype(float)
                v4  = marks_data['pwt4'][subj].values.astype(float)
                vhy = marks_data['hy'][subj].values.astype(float)
                van = marks_data['annual'][subj].values.astype(float)
                vp1 = marks_data['t1_prac'][subj].values.astype(float)
                vp2 = marks_data['t2_prac'][subj].values.astype(float)

                # -- Best UT12 ---------------------------------------------
                # If BOTH pwt1 and pwt2 are NA -> best_ut12 is NA (no contribution)
                # If only one is NA -> use the other (single UT still counts)
                na_but12 = na1 & na2
                best12 = np.select(
                    [na_but12, na1, na2],
                    [0.0,      v2,  v1],
                    default=np.maximum(v1, v2)
                )

                # -- Best UT34 ---------------------------------------------
                na_but34 = na3 & na4
                best34 = np.select(
                    [na_but34, na3, na4],
                    [0.0,      v4,  v3],
                    default=np.maximum(v3, v4)
                )

                # -- Auto-infer NA for HY / Annual from blank cells -------
                # If both UTs are NA AND the HY cell was blank (not explicitly
                # entered as 0), the student was absent for the whole term ->
                # treat HY as NA too.  Same logic for Annual / T2.
                # "Apply only for NA, not AB" � na_but12 is already NA-only.
                _hy_inferred  = na_but12 & sheet_blank_mask['hy'][subj]
                _ann_inferred = na_but34 & sheet_blank_mask['annual'][subj]
                nahy = nahy | _hy_inferred
                naan = naan | _ann_inferred
                # Update display masks so the output sheet shows 'NA' for these cells
                sheet_na_mask['hy'][subj]     = sheet_na_mask['hy'][subj]     | _hy_inferred
                sheet_na_mask['annual'][subj] = sheet_na_mask['annual'][subj] | _ann_inferred

                # -- HY Total & Conversion ---------------------------------
                # hy_max per student = 40 (if best_ut present) + theory_max (if HY present)
                hy_total = (~na_but12 * best12) + (~nahy * vhy)
                hy_max_s = (~na_but12).astype(float) * 40 + (~nahy).astype(float) * tm
                hy_conv  = np.where(hy_max_s > 0, np.round(hy_total / hy_max_s * 100), 0.0)
                na_t1_all = na_but12 & nahy   # T1 fully NA

                # -- Yearly Total & Conversion -----------------------------
                yr_total  = (~na_but34 * best34) + (~naan * van)
                yr_max_s  = (~na_but34).astype(float) * 40 + (~naan).astype(float) * tm
                yr_conv   = np.where(yr_max_s > 0, np.round(yr_total / yr_max_s * 100), 0.0)
                na_t2_all = na_but34 & naan   # T2 fully NA

                # -- Auto-propagate NA to IA -------------------------------
                # If all T1 theory inputs are NA (student not in school T1),
                # T1 IA cannot have been assessed -> treat it as NA too.
                # Same logic applies symmetrically for T2.
                # Only NA triggers this; AB (absent) does not.
                natp1 = natp1 | na_t1_all
                natp2 = natp2 | na_t2_all
                sheet_na_mask['t1_prac'][subj] = natp1
                sheet_na_mask['t2_prac'][subj] = natp2

                # -- Dynamic weightage -------------------------------------
                # If T1 fully NA (e.g. student joined mid-year) -> T2 gets 100%
                # If T2 fully NA -> T1 gets 100%
                # Otherwise -> normal 40/60 split
                t1_factor = np.where(na_t1_all, 0.0, np.where(na_t2_all, 1.0, 0.4))
                t2_factor = np.where(na_t2_all, 0.0, np.where(na_t1_all, 1.0, 0.6))
                term1_wt  = np.round(hy_conv * t1_factor)
                term2_wt  = np.round(yr_conv * t2_factor)

                # -- Theory Final ------------------------------------------
                th100 = term1_wt + term2_wt
                thmm  = np.round(th100 / 100 * tm)
                na_th_all = na_t1_all & na_t2_all   # both terms fully NA

                # -- Practical Average -------------------------------------
                # Both NA -> practical entirely absent, excluded from grand total
                # One NA  -> use the other directly (do not average with 0)
                # Neither NA -> average of the two
                na_both_prac = natp1 & natp2
                prac_sum = (~natp1).astype(float) * vp1 + (~natp2).astype(float) * vp2
                prac_cnt = (~natp1).astype(float) + (~natp2).astype(float)
                prac_avg = np.where(prac_cnt > 0, np.round(prac_sum / prac_cnt), 0.0)

                # -- Grand Total -------------------------------------------
                grand = thmm + np.where(~na_both_prac, prac_avg, 0.0)
                na_grand = na_th_all & na_both_prac   # every input was NA

                # -- Store results (patch NA positions with "NA" string) ---
                calc['best_ut12'][subj]        = _patch_na(best12,    na_but12)
                calc['best_ut34'][subj]        = _patch_na(best34,    na_but34)
                calc['hy_total'][subj]         = _patch_na(hy_total,  na_t1_all)
                calc['hy_conv'][subj]          = _patch_na(hy_conv,   na_t1_all)
                calc['term1_wt'][subj]         = _patch_na(term1_wt,  na_t1_all)
                calc['yearly_total'][subj]     = _patch_na(yr_total,  na_t2_all)
                calc['yearly_conv'][subj]      = _patch_na(yr_conv,   na_t2_all)
                calc['term2_wt'][subj]         = _patch_na(term2_wt,  na_t2_all)
                calc['theory_final_100'][subj] = _patch_na(th100,     na_th_all)
                calc['theory_final_mm'][subj]  = _patch_na(thmm,      na_th_all)
                calc['practical_avg'][subj]    = _patch_na(prac_avg,  na_both_prac)
                calc['grand_total'][subj]      = _patch_na(grand,     na_grand)

            # -- Patch raw marks_data: NA->'NA', AB->'AB', then write ----
            # Calculations above used numeric 0 for both NA and AB cells.
            # Now restore the correct sentinel strings before saving to
            # Excel so data_loader / student_builder can display them.
            for _key in sheet_map:
                for _subj in subjects:
                    _na_mask = sheet_na_mask[_key][_subj]
                    _ab_mask = sheet_ab_mask[_key][_subj]
                    if _na_mask.any() or _ab_mask.any():
                        _series = marks_data[_key][_subj].astype(object)
                        if _na_mask.any():
                            _series.iloc[np.where(_na_mask)[0]] = 'NA'
                        if _ab_mask.any():
                            _series.iloc[np.where(_ab_mask)[0]] = 'AB'
                        marks_data[_key] = marks_data[_key].copy()
                        marks_data[_key][_subj] = _series
            # Write raw marks sheets (NA/AB cells now show correct string)
            for sheet_name, key in marks_list:
                marks_data[key].to_excel(writer, sheet_name=sheet_name, index=False)

            calc_sheets = [
                ('Best_UT12', 'best_ut12'), ('Best_UT34', 'best_ut34'),
                ('HY_Theory_Total', 'hy_total'), ('HY_Converted_100', 'hy_conv'),
                ('Term1_Weightage_40', 'term1_wt'), ('Yearly_Theory_Total', 'yearly_total'),
                ('Yearly_Converted_100', 'yearly_conv'), ('Term2_Weightage_60', 'term2_wt'),
                ('Theory_Final_100', 'theory_final_100'), ('Theory_Final_MM', 'theory_final_mm'),
                ('Practical_Avg', 'practical_avg'), ('Grand_Total_100', 'grand_total')
            ]
            for sheet_name, key in calc_sheets:
                calc[key].to_excel(writer, sheet_name=sheet_name, index=False)

            # -- Grades ----------------------------------------------------
            grades = students.copy()
            for subj in subjects:
                grades[subj] = calc['grand_total'][subj].apply(self.get_grade)
            grades.to_excel(writer, sheet_name='Grades', index=False)
            self.log("Calculated: Grades")

            # -- NA / AB summary log ---------------------------------------
            self.log("=" * 60)
            if na_log or ab_log:
                self.log("SPECIAL MARKS ENTRIES FOUND:")
                if na_log:
                    self.log(f"  NA (Not Applicable) � {len(na_log)} cell(s):")
                    self.log("  Excluded from marks total AND max-marks denominator.")
                    for e in na_log: self.log(e)
                if ab_log:
                    self.log(f"  AB (Absent) � {len(ab_log)} cell(s):")
                    self.log("  Counted as 0; subject still included in denominator.")
                    for e in ab_log: self.log(e)
            else:
                self.log("No NA / AB entries � all marks are numeric.")
            self.log("=" * 60)
        
        self._apply_formatting(output_path)
        self.log("Applied formatting to all sheets")
    
    def get_grade(self, mark):
        # Pass "NA" straight through � subject not applicable for this student
        if str(mark).strip().upper() == 'NA':
            return 'NA'
        try:
            m = float(mark)
            if m >= 91:  return 'A1'
            elif m >= 81: return 'A2'
            elif m >= 71: return 'B1'
            elif m >= 61: return 'B2'
            elif m >= 51: return 'C1'
            elif m >= 41: return 'C2'
            elif m >= 33: return 'D'
            else:         return 'E'
        except:
            return ''
    
    def _apply_formatting(self, file_path):
        wb = load_workbook(file_path)
        header_font = Font(bold=True, size=11)
        border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                        top=Side(style='thin'), bottom=Side(style='thin'))
        center_align = Alignment(horizontal='center', vertical='center')
        
        for ws in wb.worksheets:
            for cell in ws[1]:
                cell.font = header_font
                cell.alignment = center_align
                cell.border = border
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.border = border
                    cell.alignment = center_align
        wb.save(file_path)
        wb.close()

if __name__ == "__main__":
    try:
        import pandas
        import numpy
        import openpyxl
    except ImportError as e:
        print("❌ Missing Dependencies!")
        print("Run: pip install pandas numpy openpyxl")
        print(f"\nError: {e}")
        input("\nPress Enter to exit...")
        sys.exit(1)
    
    generator = CompleteDataGeneratorCLI()
    success = generator.generate_data()
    
    if not success:
        input("\nPress Enter to exit...")
        sys.exit(1)
    
    print("\n✨ Processing complete!")
    input("Press Enter to exit...")
