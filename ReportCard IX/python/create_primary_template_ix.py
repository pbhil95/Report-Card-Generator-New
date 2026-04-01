import pandas as pd
import random
from openpyxl import load_workbook
from openpyxl.styles import Protection, PatternFill, Font, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
from openpyxl.workbook.protection import WorkbookProtection
from pathlib import Path
import os
import sys
import json

if getattr(sys, 'frozen', False):
    SCRIPT_DIR = Path(__file__).resolve().parent
    BASE_DIR = Path(sys.executable).parent
else:
    SCRIPT_DIR = Path(__file__).resolve().parent
    BASE_DIR = SCRIPT_DIR.parent

CONFIG_FILE = BASE_DIR / 'subjects_config.json'
DEFAULT_SUBJECTS = ['English', 'Hindi', 'Language 3', 'Mathematics', 'Science', 
                    'Social Science', 'Skill Subject']

def load_subjects():
    if CONFIG_FILE.exists():
        try:
            with open(CONFIG_FILE, 'r') as f:
                config = json.load(f)
                return config.get('subjects', DEFAULT_SUBJECTS)
        except Exception:
            return DEFAULT_SUBJECTS
    return DEFAULT_SUBJECTS

# SUBJECTS is loaded at module level so it is always defined (fixes NameError on
# import).  main() reloads it fresh from disk before doing any real work, so
# changes made via the GUI's "Save Subject Names" button are always picked up.
SUBJECTS = load_subjects()
FILENAME = BASE_DIR / 'primary_data_input.xlsx'

TOTAL_ROWS = 50
SAMPLE_COUNT = 5


def _build_sheet_config(subjects):
    """
    Build SHEET_CONFIG using the supplied subject list.
    Called inside main() so it always reflects the current subjects,
    not the ones that were loaded when the module was first imported.
    """
    return {
        'Marks in PWT-1': {
            'type': 'numeric',
            'max': 40,
            'desc': '0-40 marks (Best of 2 converted to 5)',
            'cols': subjects
        },
        'Marks in PWT-2': {
            'type': 'numeric',
            'max': 40,
            'desc': '0-40 marks (Best of 2 converted to 5)',
            'cols': subjects
        },
        'Marks in PWT-3': {
            'type': 'numeric',
            'max': 40,
            'desc': '0-40 marks (Best of 2 converted to 5)',
            'cols': subjects
        },
        'Marks in PWT-4': {
            'type': 'numeric',
            'max': 40,
            'desc': '0-40 marks (Best of 2 converted to 5)',
            'cols': subjects
        },
        'T1 Multiple Assessment': {
            'type': 'numeric',
            'max': 5,
            'desc': '0-5 marks per subject',
            'cols': subjects
        },
        'T1 Portfolio Weightage': {
            'type': 'numeric',
            'max': 5,
            'desc': '0-5 marks per subject',
            'cols': subjects
        },
        'T1 Sub Enrichment': {
            'type': 'numeric',
            'max': 5,
            'desc': '0-5 marks per subject',
            'cols': subjects
        },
        'Half Yearly Exam': {
            'type': 'numeric',
            'max': 80,
            'desc': '0-80 marks per subject',
            'cols': subjects
        },
        'T2 Multiple Assessment': {
            'type': 'numeric',
            'max': 5,
            'desc': '0-5 marks per subject',
            'cols': subjects
        },
        'T2 Portfolio Weightage': {
            'type': 'numeric',
            'max': 5,
            'desc': '0-5 marks per subject',
            'cols': subjects
        },
        'T2 Sub Enrichment': {
            'type': 'numeric',
            'max': 5,
            'desc': '0-5 marks per subject',
            'cols': subjects
        },
        'Annual Exam': {
            'type': 'numeric',
            'max': 80,
            'desc': '0-80 marks per subject',
            'cols': subjects
        },
    'Co-Scholastic': {
        'type': 'list',
        'values': '"A,B,C,D,E"',
        'desc': 'Grade A-E',
        'cols': ['SEWA T1', 'SEWA T2', 'Phy Ed T1', 'Phy Ed T2', 'Art Ed T1', 'Art Ed T2', 
                 'Music T1', 'Music T2', 'Comp T1', 'Comp T2']
    },
    'Discipline': {
        'type': 'list', 
        'values': '"A,B,C"', 
        'desc': 'Grade A, B, or C only',
        'cols': ['Discipline T1', 'Discipline T2']
    },
    'Skill Subject': {
        'type': 'text',
        'desc': 'Enter skill subject name (e.g., Information Technology, AI, Data Science)',
        'cols': ['Skill Subject Name']
    },
    'Bagless Days': {
        'type': 'list',
        'values': '"YES,NO"',
        'desc': 'YES or NO only',
        'cols': ['During Vacation', 'During School']
    },
    'Attendance': {
        'type': 'numeric',
        'max': 300,
        'desc': '0-300 attendance days',
        'cols': ['Term 1 Present', 'Term 1 Total', 'Term 2 Present', 'Term 2 Total']
    },
    'Achievements': {
        'type': 'text',
        'desc': 'Text entry allowed (max 100 chars)',
        'cols': ['Achievement or Remarks']
    }
}

# Module-level SHEET_CONFIG uses the module-level SUBJECTS (safe for import).
# create_template() rebuilds it with fresh subjects before use.
SHEET_CONFIG = _build_sheet_config(SUBJECTS)


SAMPLE_STUDENTS = [
    {'Roll': 1, 'Name': 'Aarav Sharma', 'FatherName': 'Rajesh Sharma', 'MotherName': 'Suman Sharma', 'DOB': '12.04.2013', 'AparId': '111222333444'},
    {'Roll': 2, 'Name': 'Vivaan Gupta', 'FatherName': 'Amit Gupta', 'MotherName': 'Priya Gupta', 'DOB': '05.08.2013', 'AparId': '555666777888'},
    {'Roll': 3, 'Name': 'Diya Patel', 'FatherName': 'Suresh Patel', 'MotherName': 'Anita Patel', 'DOB': '22.11.2013', 'AparId': '999000111222'},
    {'Roll': 4, 'Name': 'Ishaan Verma', 'FatherName': 'Vikram Verma', 'MotherName': 'Neha Verma', 'DOB': '15.01.2013', 'AparId': '333444555666'},
    {'Roll': 5, 'Name': 'Ananya Singh', 'FatherName': 'Rakesh Singh', 'MotherName': 'Kavita Singh', 'DOB': '30.06.2013', 'AparId': '777888999000'}
]

SCHOOL_DATA = [{
    'SchoolName': 'PM Shri Jawahar Navodaya Vidyalaya',
    'Address': 'Tarikhet, Almora, Uttarakhand - 263663',
    'Affiliation': 'CBSE Affiliation No. 3540004',
    'Contact': '05966-297230 | jnvalmora123@gmail.com',
    'Session': '2025-26',
    'Class': 'IX',
    'Section': 'A',
    'ReportDate': '31-03-2026'
}]

def create_template(total_rows=None):
    if total_rows is None:
        total_rows = TOTAL_ROWS
    print("Generating Base Data...")
    # Rebuild with the subjects that are current at call time (not import time)
    sheet_cfg = _build_sheet_config(SUBJECTS)

    if FILENAME.exists():
        try:
            os.remove(FILENAME)
        except Exception as e:
            print(f"Error: Close the Excel file and try again. ({e})")
            return False

    with pd.ExcelWriter(FILENAME, engine='openpyxl') as writer:
        pd.DataFrame(SCHOOL_DATA).to_excel(writer, sheet_name='SCHOOL INFO', index=False)
        student_rows = SAMPLE_STUDENTS.copy()
        for i in range(SAMPLE_COUNT + 1, total_rows + 1):
            student_rows.append({'Roll': '', 'Name': '', 'FatherName': '', 'MotherName': '', 'DOB': '', 'AparId': ''})
        pd.DataFrame(student_rows).to_excel(writer, sheet_name='STUDENT INFO', index=False)

        for sheet_name, rules in sheet_cfg.items():
            roll_col = [f"=IF('STUDENT INFO'!A{i+2}<>\"\", 'STUDENT INFO'!A{i+2}, \"\")" for i in range(total_rows)]
            name_col = [f"=IF('STUDENT INFO'!B{i+2}<>\"\", 'STUDENT INFO'!B{i+2}, \"\")" for i in range(total_rows)]
            data = {'Roll': roll_col, 'Name': name_col}
            cols = rules['cols']

            for col in cols:
                if sheet_name == 'Skill Subject':
                    sample = ['IT', 'AI', 'Data Science', 'IT', 'AI']
                elif sheet_name == 'Bagless Days':
                    sample = ['YES']*5
                elif sheet_name == 'Attendance':
                    sample = [200]*5 if 'Total' in col else [180, 190, 185, 170, 195]
                elif sheet_name == 'Achievements':
                    sample = ['Class Monitor\nFirst in Debate', 'Sports Captain\nNilgiri House Captain', 'Best Artist\nFirst in Science Quiz', 'N/A', 'Choir Leader']
                elif rules['type'] == 'numeric':
                    sample = [random.randint(int(rules['max']*0.6), rules['max']) for _ in range(5)]
                elif rules['type'] == 'list':
                    sample = ['A', 'B', 'A', 'B', 'A'] if 'Co-Scholastic' in sheet_name or 'Discipline' in sheet_name else ['Qualified', 'Not Qualified', 'Qualified', 'Qualified', 'Not Qualified']
                else:
                    sample = ['']*5
                data[col] = sample + [''] * (total_rows - SAMPLE_COUNT)
            pd.DataFrame(data).to_excel(writer, sheet_name=sheet_name, index=False)
    return True

def apply_styles_and_protection(sheet_cfg=None, total_rows=None):
    if sheet_cfg is None:
        sheet_cfg = _build_sheet_config(SUBJECTS)
    print("Applying Styles, Data Validation & Protection...")
    wb = load_workbook(FILENAME)
    if total_rows is None:
        try:
            total_rows = wb['STUDENT INFO'].max_row - 1  # subtract header row
        except Exception:
            total_rows = TOTAL_ROWS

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

    locked = Protection(locked=True)
    unlocked = Protection(locked=False)

    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    band_color   = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    no_fill      = PatternFill(fill_type=None)   # clears any stale cell colour on odd rows
    data_font    = Font(name='Calibri', size=11) # clears any stale bold/colour on data cells
    # Light-red fill + dark-red font for CF-based invalid-value highlight.
    # CF is re-evaluated on every edit/paste -- catches pasted invalid values too.
    invalid_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    invalid_font = Font(color="9C0006", bold=True)
    center_align   = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left_align     = Alignment(horizontal='left',   vertical='center', wrap_text=True)
    top_left_align = Alignment(horizontal='left',   vertical='top',    wrap_text=True)
    thin_border = Border(
        left=Side(style='thin'), 
        right=Side(style='thin'), 
        top=Side(style='thin'), 
        bottom=Side(style='thin')
    )

    for ws_name in wb.sheetnames:
        ws = wb[ws_name]
        max_col = ws.max_column
        # Use at least total_rows+1 so new rows added by "Update Total Students"
        # get borders even if STUDENT INFO has no explicit cell values for them yet
        max_row = max(ws.max_row, total_rows + 1) if ws_name != 'SCHOOL INFO' else ws.max_row
        left_align_columns = set()

        # Column Widths
        for col_idx in range(1, max_col + 1):
            col_letter = get_column_letter(col_idx)
            header_val = str(ws.cell(1, col_idx).value or "")
            raw_cell_val = str(ws.cell(2, col_idx).value or "")
            # Ignore formula strings for width -- use only the header length
            cell_val = "" if raw_cell_val.startswith("=") else raw_cell_val
            content_width = max(len(header_val), len(cell_val)) + 5
            width = max(content_width, 15)
            header_label = header_val.strip().lower()

            if header_label in {
                "name",
                "student name",
                "fathername",
                "mothername",
                "father name",
                "mother name",
                "father's name",
                "mother's name",
            }:
                left_align_columns.add(col_idx)

            if ws_name == 'SCHOOL INFO':
                width = 50
            elif ws_name == 'STUDENT INFO':
                # Set fixed widths for all STUDENT INFO columns
                col_widths = {'A': 8, 'B': 30, 'C': 28, 'D': 28, 'E': 15, 'F': 22}
                for clt, cw in col_widths.items():
                    ws.column_dimensions[clt].width = cw
                continue   # skip the trailing ws.column_dimensions assignment below
            else:
                ws.column_dimensions['B'].width = 30
                # Roll column (A) only needs to fit a 2-digit number
                if col_idx == 1 and header_val.strip().lower() == 'roll':
                    width = 8
                # Achievement column needs wide width to show long multi-line text
                elif ws_name == 'Achievements' and header_val.strip().lower() == 'achievement or remarks':
                    width = 60

            ws.column_dimensions[col_letter].width = width

        # Styling & Protection
        for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=max_col), start=1):
            for cell in row:
                cell.border = thin_border
                # Achievement data cells use top-left so multi-line entries read from the top.
                if ws_name == 'Achievements' and row_idx > 1 and cell.column >= 3:
                    cell.alignment = top_left_align
                else:
                    cell.alignment = left_align if row_idx > 1 and cell.column in left_align_columns else center_align

                if row_idx == 1:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.protection = locked
                else:
                    # Apply band fill as DIRECT cell fill (even rows = blue, odd = white).
                    # Odd rows are explicitly set to no_fill so ANY stale colour
                    # (yellow highlight, custom paint, etc.) is completely removed.
                    # CF invalid-highlight always overrides cell-level fill in Excel,
                    # so this banding cannot compete with the red invalid CF.
                    cell.fill = band_color if row_idx % 2 == 0 else no_fill
                    # Reset font on every data cell so stale bold / coloured fonts are cleared.
                    cell.font = data_font
                    if ws_name == 'SCHOOL INFO':
                        cell.protection = unlocked
                    elif ws_name == 'STUDENT INFO':
                        cell.protection = unlocked
                    else:
                        # Lock Roll (col 1) and Name (col 2), unlock data entry columns
                        if cell.column <= 2:
                            cell.protection = locked
                        else:
                            cell.protection = unlocked

        # ── Clear stale CF rules AND Data Validations ─────────────────────────
        # Must happen BEFORE any new CF/DV is added to avoid stacking.
        ws.conditional_formatting._cf_rules = {}
        ws.data_validations.dataValidation  = []

        col_end  = get_column_letter(max_col)
        band_max = total_rows + 1  # +1 for header

        # ══ CF RULE PRIORITY ORDER ════════════════════════════════════════════
        # Excel evaluates CF top-to-bottom; first match with stopIfTrue=True wins.
        #   Rule 1 (highest): Invalid value  → light-red fill + red bold font
        #   Rule 2 (lower  ): Banded row     → blue fill
        # CF is re-evaluated after every edit/paste, so invalid pasted values
        # are always highlighted, even when DV would have been bypassed.

        # ── CF Rule 1: Invalid-value highlight ───────────────────────────────
        if ws_name == 'STUDENT INFO':
            # DOB (Column E)
            dob_cf = (
                '=AND(NOT(ISBLANK(E2)),'
                'NOT(AND(LEN(E2)=10,MID(E2,3,1)=".",MID(E2,6,1)=".",'
                'IFERROR(DAY(DATE(RIGHT(E2,4),MID(E2,4,2),LEFT(E2,2)))=--LEFT(E2,2),FALSE),'
                'IFERROR(MONTH(DATE(RIGHT(E2,4),MID(E2,4,2),LEFT(E2,2)))=--MID(E2,4,2),FALSE))))'
            )
            ws.conditional_formatting.add(
                f"E2:E{band_max}",
                FormulaRule(formula=[dob_cf], fill=invalid_fill, font=invalid_font, stopIfTrue=True)
            )
            # APAAR ID (Column F)
            apar_cf = f'=AND(NOT(ISBLANK(F2)),OR(LEN(F2&"")<>12,ISERROR(VALUE(F2&""))))'
            ws.conditional_formatting.add(
                f"F2:F{band_max}",
                FormulaRule(formula=[apar_cf], fill=invalid_fill, font=invalid_font, stopIfTrue=True)
            )
            print(f"   Added invalid-highlight CF to STUDENT INFO (DOB=col E, APAAR=col F)")

        elif ws_name not in ('SCHOOL INFO',) and ws_name in sheet_cfg:
            rule_cf = sheet_cfg[ws_name]
            cs  = get_column_letter(3)  # Column C onwards
            ce  = get_column_letter(max_col)
            cfr = f"{cs}2:{ce}{band_max}"

            if rule_cf['type'] == 'numeric':
                mv = rule_cf['max']
                inv_f = (
                    f'=AND(NOT(ISBLANK({cs}2)),'
                    f'UPPER({cs}2)<>"NA",UPPER({cs}2)<>"AB",'
                    f'OR(NOT(ISNUMBER({cs}2)),{cs}2<0,{cs}2>{mv}))'
                )
                ws.conditional_formatting.add(
                    cfr,
                    FormulaRule(formula=[inv_f], fill=invalid_fill, font=invalid_font, stopIfTrue=True)
                )
                print(f"   Added out-of-range highlight CF to {ws_name}: {cfr}")

            elif rule_cf['type'] == 'list':
                allowed = [v.strip().strip('"') for v in rule_cf['values'].strip('"').split(',')]
                parts   = ','.join([f'UPPER({cs}2)<>"{v.upper()}"' for v in allowed])
                inv_f   = f'=AND(NOT(ISBLANK({cs}2)),{parts})'
                if len(inv_f) <= 255:
                    ws.conditional_formatting.add(
                        cfr,
                        FormulaRule(formula=[inv_f], fill=invalid_fill, font=invalid_font, stopIfTrue=True)
                    )
                    print(f"   Added invalid-list highlight CF to {ws_name}: {cfr}")


        # ── CF: Invalid-value highlight ONLY (no banding CF) ─────────────────
        # Banding is applied as direct cell fill in the loop above.
        # Excel rule: CF always overrides cell-level fill, so invalid CF
        # (red) will ALWAYS win over the static blue band fill.

        # Data Validation with Input Messages (Yellow Tooltips)
        if ws_name not in ['SCHOOL INFO', 'STUDENT INFO'] and ws_name in sheet_cfg:
            rule = sheet_cfg[ws_name]

            # Determine column range for validation
            if ws_name == 'Skill Subject':
                col_start_idx = 3  # Column C onwards (A=Roll, B=Name)
            else:
                col_start_idx = 3  # Column C onwards (A=Roll, B=Name)

            col_end_idx = max_col
            col_start = get_column_letter(col_start_idx)
            col_end = get_column_letter(col_end_idx)
            validation_range = f"{col_start}2:{col_end}{total_rows+1}"

            dv = None

            if rule['type'] == 'numeric':
                max_val = rule['max']
                # FIX (Issue 1 & 3): The '=' prefix is required by Excel so that
                # the custom formula is evaluated correctly for BOTH typed AND
                # pasted values.  Without it, Excel may skip evaluation on paste.
                formula = (
                    f'=OR(ISBLANK({col_start}2),'
                    f'UPPER({col_start}2)="NA",'
                    f'UPPER({col_start}2)="AB",'
                    f'AND(ISNUMBER({col_start}2),'
                    f'{col_start}2>=0,'
                    f'{col_start}2<={max_val}))'
                )

                dv = DataValidation(
                    type="custom",
                    formula1=formula,
                    allow_blank=True
                )
                dv.showErrorMessage = True
                dv.showInputMessage = True
                # FIX (Issue 3): Clearer error message explaining paste is not allowed
                dv.error = (
                    f"Value out of range! Only 0-{max_val}, NA or AB is allowed. "
                    f"Do NOT paste from outside - type the value directly."
                )
                dv.errorTitle = f"Invalid Entry - {ws_name}"
                dv.prompt = (
                    f"{rule['desc']}. "
                    f"Allowed: a number 0-{max_val}, NA (Not Applicable) or AB (Absent). "
                    f"Important: type the value directly; do NOT paste."
                )
                dv.promptTitle = f"{ws_name} Entry"

            elif rule['type'] == 'list':
                dv = DataValidation(
                    type="list",
                    formula1=rule['values'],
                    allow_blank=True
                )
                dv.showDropDown = True
                dv.showErrorMessage = True
                dv.showInputMessage = True
                dv.error = f"Please select from the dropdown list only! Do NOT paste. ({rule['desc']})"
                dv.errorTitle = f"Invalid Entry - {ws_name}"
                dv.prompt = f"{rule['desc']}. Select from dropdown; do NOT paste."
                dv.promptTitle = f"{ws_name} Entry"

            elif rule['type'] == 'text':
                dv = DataValidation(
                    type="textLength",
                    operator="lessThanOrEqual",
                    formula1="500",
                    allow_blank=True
                )
                dv.showErrorMessage = True
                dv.showInputMessage = True
                dv.error = "Max 500 characters. Enter each achievement on a new line (use Alt+Enter for line break in Excel). Do NOT paste."
                dv.errorTitle = "Invalid Entry"
                dv.prompt = "Write each achievement on a new line. Press Alt+Enter for a new line. Max 500 chars."
                dv.promptTitle = "Alt+Enter = New Line"

            if dv:
                dv.add(validation_range)
                ws.add_data_validation(dv)
                print(f"   Applied validation to {ws_name}: {validation_range}")

        # ── Achievements: auto-height + visible Alt+Enter helper ──────────────
        if ws_name == 'Achievements':
            # Remove any fixed row height so Excel auto-sizes each row to fit
            # the wrapped multi-line achievement text entered by the user.
            for r in range(2, max_row + 1):
                ws.row_dimensions[r].height = None
            # Add a comment (red triangle indicator) on the "Achievement or Remarks"
            # header cell as a permanent, always-visible Alt+Enter reminder.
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

        # ── STUDENT INFO: Apply field-level validations ──────────────────────
        if ws_name == 'STUDENT INFO':
            # Roll Number (Column A) -- must be whole number > 0
            dv_roll = DataValidation(
                type="whole",
                operator="greaterThan",
                formula1="0",
                allow_blank=True
            )
            dv_roll.showInputMessage = True
            dv_roll.promptTitle = "Roll Number"
            dv_roll.prompt = "Enter a valid numeric Roll Number. Example: 1, 2, 3..."
            dv_roll.showErrorMessage = True
            dv_roll.errorTitle = "Invalid Roll Number"
            dv_roll.error = "Roll number must be a whole number greater than 0. Do NOT paste values."
            dv_roll.add(f"A2:A{total_rows+1}")
            ws.add_data_validation(dv_roll)

            # Student Name (Column B)
            dv_name = DataValidation(
                type="textLength",
                operator="between",
                formula1="1",
                formula2="50",
                allow_blank=True
            )
            dv_name.showInputMessage = True
            dv_name.promptTitle = "Student Name"
            dv_name.prompt = "Type the student name (max 50 characters). Do NOT paste."
            dv_name.showErrorMessage = True
            dv_name.errorTitle = "Invalid Name"
            dv_name.error = "Name cannot be empty or exceed 50 characters. Type directly; do NOT paste."
            dv_name.add(f"B2:B{total_rows+1}")
            ws.add_data_validation(dv_name)

            # Father's Name (Column C)
            dv_father = DataValidation(
                type="textLength",
                operator="lessThanOrEqual",
                formula1="50",
                allow_blank=True
            )
            dv_father.showInputMessage = True
            dv_father.promptTitle = "Father's Name"
            dv_father.prompt = "Type the father's name (max 50 chars). Do NOT paste."
            dv_father.showErrorMessage = True
            dv_father.errorTitle = "Invalid Entry"
            dv_father.error = "Name cannot exceed 50 characters. Type directly; do NOT paste."
            dv_father.add(f"C2:C{total_rows+1}")
            ws.add_data_validation(dv_father)

            # Mother's Name (Column D)
            dv_mother = DataValidation(
                type="textLength",
                operator="lessThanOrEqual",
                formula1="50",
                allow_blank=True
            )
            dv_mother.showInputMessage = True
            dv_mother.promptTitle = "Mother's Name"
            dv_mother.prompt = "Type the mother's name (max 50 chars). Do NOT paste."
            dv_mother.showErrorMessage = True
            dv_mother.errorTitle = "Invalid Entry"
            dv_mother.error = "Name cannot exceed 50 characters. Type directly; do NOT paste."
            dv_mother.add(f"D2:D{total_rows+1}")
            ws.add_data_validation(dv_mother)

            # DOB (Column E) -- DD.MM.YYYY format with calendar validity check
            dob_formula = (
                '=OR(ISBLANK(E2), AND(LEN(E2)=10, MID(E2,3,1)=".", MID(E2,6,1)=".", '
                'IFERROR(DAY(DATE(RIGHT(E2,4),MID(E2,4,2),LEFT(E2,2)))=--LEFT(E2,2),FALSE), '
                'IFERROR(MONTH(DATE(RIGHT(E2,4),MID(E2,4,2),LEFT(E2,2)))=--MID(E2,4,2),FALSE)))'
            )
            dv_dob = DataValidation(type="custom", formula1=dob_formula, allow_blank=True)
            dv_dob.showInputMessage = True
            dv_dob.promptTitle = "DOB Entry Required"
            dv_dob.prompt = "Format MUST be: DD.MM.YYYY (e.g. 12.04.2013). Type directly; do NOT paste."
            dv_dob.showErrorMessage = True
            dv_dob.errorTitle = "Invalid Date Entry"
            dv_dob.error = "Date invalid or format wrong. Use exactly DD.MM.YYYY. Type directly; do NOT paste."
            dv_dob.add(f"E2:E{total_rows+1}")
            ws.add_data_validation(dv_dob)
            print(f"   Applied DOB validation to STUDENT INFO: E2:E{total_rows+1}")

            # APAAR ID (Column F) -- exactly 12 numeric digits
            apar_formula = '=OR(ISBLANK(F2), AND(LEN(F2)=12, ISNUMBER(VALUE(F2))))'
            dv_apar = DataValidation(type="custom", formula1=apar_formula, allow_blank=True)
            dv_apar.showInputMessage = True
            dv_apar.promptTitle = "APAAR ID Entry"
            dv_apar.prompt = "Enter exactly 12 numeric digits (e.g. 123456789012). Do NOT use spaces or dashes. Do NOT paste."
            dv_apar.showErrorMessage = True
            dv_apar.errorTitle = "Invalid APAAR ID"
            dv_apar.error = "APAAR ID must be exactly 12 numeric digits. Type directly; do NOT paste."
            dv_apar.add(f"F2:F{total_rows+1}")
            ws.add_data_validation(dv_apar)
            print(f"   Applied all STUDENT INFO validations (Roll, Names, DOB, APAAR ID)")

        # Sheet Protection
        _configure_sheet_protection(ws, ws_name != 'SCHOOL INFO')

    if wb.security is None:
        wb.security = WorkbookProtection()
    wb.security.lockStructure = True
    wb.save(FILENAME)
    print(f"Success! File saved: {FILENAME}")
    print(f"   All sheets styled with banded rows and proper widths")
    print("   Sheets Locked (Password: 1234) - Except SCHOOL INFO (editable)")
    print("   Yellow tooltips (input messages) added to data entry cells")

def main(total_rows=None):
    global SUBJECTS, SHEET_CONFIG

    # Reload fresh from disk -- picks up any edits made via the GUI
    # without being frozen to the values present at import time.
    SUBJECTS = load_subjects()
    SHEET_CONFIG = _build_sheet_config(SUBJECTS)

    if total_rows is None:
        total_rows = TOTAL_ROWS

    print(f"File will be saved to: {FILENAME}")
    print(f"Using subjects: {', '.join(SUBJECTS)}")
    print(f"Total student rows: {total_rows}")

    # Seed random so sample marks are reproducible across runs
    random.seed(42)

    sheet_cfg = SHEET_CONFIG
    if create_template(total_rows=total_rows):
        apply_styles_and_protection(sheet_cfg, total_rows=total_rows)

if __name__ == "__main__":
    main()
