"""

Comprehensive QA Test Suite for JNV Report Card Generator

Covers white-box unit tests and black-box integration tests for:

  - ReportCard IX

  - ReportCard VI-VIII

  - Shared utilities



Run:  python "P:/ReportCard All/test_suite.py"

"""



import sys

import os

import tempfile

import traceback

import shutil

from pathlib import Path



import pandas as pd

import numpy as np

import openpyxl



# -- Path setup ----------------------------------------------------------------

BASE = Path(r'P:\ReportCard All')

IX_PY   = BASE / 'ReportCard IX'   / 'python'

VI_PY   = BASE / 'ReportCard VI-VIII' / 'python'

XI_PY   = BASE / 'ReportCard XI'   / 'python'

SHARED  = BASE / 'shared'



sys.path.insert(0, str(SHARED))

sys.path.insert(0, str(IX_PY))

sys.path.insert(0, str(VI_PY))



# -- Shared imports -------------------------------------------------------------

from utils import (

    is_na_mark, is_ab_mark, calculate_grade, check_pass_fail,

    to_proper_case, format_int, format_float, format_apar_id,

    get_next_class, get_grade_from_mark,

)



# -- Test result tracking -------------------------------------------------------

results = []



def record(name, passed, detail=''):

    results.append((name, passed, detail))

    status = 'PASS' if passed else 'FAIL'

    detail_str = f" <- {detail}" if (detail and not passed) else ''

    print(f"  [{status}] {name}{detail_str}")



def section(title):

    print(f"\n{'='*70}")

    print(f"  {title}")

    print(f"{'='*70}")



# ==============================================================================

# SECTION 1 - SHARED UTILS UNIT TESTS

# ==============================================================================

section("1. SHARED UTILS -- is_na_mark / is_ab_mark")



tests_na = [

    ('NA',            True),

    ('na',            True),

    ('N/A',           True),

    ('N.A',           True),

    ('N.A.',          True),

    ('NOT APPLICABLE',True),

    ('AB',            False),

    (35,              False),

    (0,               False),

    (None,            False),

    (float('nan'),    False),

    ('',              False),

    (' NA ',          True),   # whitespace should be stripped

]

for val, expected in tests_na:

    got = is_na_mark(val)

    record(f"is_na_mark({val!r})=={expected}", got == expected,

           f"got {got}")



tests_ab = [

    ('AB',     True),

    ('ab',     True),

    ('Absent', True),

    ('ABSENT', True),

    ('NA',     False),

    (0,        False),

    (None,     False),

    (float('nan'), False),

    (' AB ',   True),

]

for val, expected in tests_ab:

    got = is_ab_mark(val)

    record(f"is_ab_mark({val!r})=={expected}", got == expected,

           f"got {got}")



# ==============================================================================

# SECTION 2 - GRADING FUNCTIONS

# ==============================================================================

section("2. SHARED UTILS -- calculate_grade / get_grade_from_mark")



grade_cases = [

    (95, 'A1'), (85, 'A2'), (75, 'B1'), (65, 'B2'),

    (55, 'C1'), (45, 'C2'), (35, 'D'),  (25, 'E (Needs Improvement)'),

    (33, 'D'),  (91, 'A1'), (81, 'A2'), (71, 'B1'),

    (61, 'B2'), (51, 'C1'), (41, 'C2'),

    ('NA', 'NA'),  # sentinel pass-through

]

for mark, expected in grade_cases:

    got = calculate_grade(mark)

    record(f"calculate_grade({mark!r})=={expected!r}", got == expected,

           f"got {got!r}")



# get_grade_from_mark (no NA handling -- pure numeric)

raw_grade_cases = [(95,'A1'),(85,'A2'),(75,'B1'),(65,'B2'),(55,'C1'),(45,'C2'),(35,'D'),(25,'E')]

for mark, expected in raw_grade_cases:

    got = get_grade_from_mark(mark)

    record(f"get_grade_from_mark({mark})=={expected!r}", got == expected,

           f"got {got!r}")



# ==============================================================================

# SECTION 3 - check_pass_fail

# ==============================================================================

section("3. SHARED UTILS -- check_pass_fail")



subjects = ['English', 'Hindi', 'Maths']



# All above 33 -> Pass

row_pass = {'English': 50, 'Hindi': 40, 'Maths': 60}

record("check_pass_fail all>=33 -> Pass",

       check_pass_fail(row_pass, subjects) == 'Pass')



# One below 33 -> Needs Improvement

row_fail = {'English': 50, 'Hindi': 20, 'Maths': 60}

record("check_pass_fail one<33 -> Needs Improvement",

       check_pass_fail(row_fail, subjects) == 'Needs Improvement')



# AB -> absent = 0 -> Needs Improvement

row_ab = {'English': 50, 'Hindi': 'AB', 'Maths': 60}

record("check_pass_fail AB -> Needs Improvement",

       check_pass_fail(row_ab, subjects) == 'Needs Improvement')



# NA -> skip completely, rest pass

row_na = {'English': 50, 'Hindi': 'NA', 'Maths': 60}

record("check_pass_fail NA skipped, rest pass -> Pass",

       check_pass_fail(row_na, subjects) == 'Pass')



# All NA -> Pass (no subject to fail on)

row_all_na = {'English': 'NA', 'Hindi': 'NA', 'Maths': 'NA'}

record("check_pass_fail all NA -> Pass",

       check_pass_fail(row_all_na, subjects) == 'Pass')



# Exactly 33 -> Pass (boundary)

row_boundary = {'English': 33, 'Hindi': 33, 'Maths': 33}

record("check_pass_fail boundary=33 -> Pass",

       check_pass_fail(row_boundary, subjects) == 'Pass')



# ==============================================================================

# SECTION 4 - format helpers

# ==============================================================================

section("4. SHARED UTILS -- format_int / format_float / format_apar_id / to_proper_case / get_next_class")



format_int_cases = [

    (35.7, '36'), (35, '35'), ('NA', 'NA'), ('AB', 'AB'),

    (None, ''), (float('nan'), ''), ('', ''), (0, '0'),

]

for val, expected in format_int_cases:

    got = format_int(val)

    record(f"format_int({val!r})=={expected!r}", got == expected, f"got {got!r}")



format_float_cases = [

    (3.14159, '3.14'), (100.0, '100.00'), (None, ''), (float('nan'), ''),

]

for val, expected in format_float_cases:

    got = format_float(val)

    record(f"format_float({val!r})=={expected!r}", got == expected, f"got {got!r}")



apar_cases = [

    ('123456789012', ('1234 5678 9012', True)),

    ('',             ('', True)),

    (None,           ('', True)),

    ('12345',        ('12345', False)),    # short -> invalid

    ('123456789012.0', ('1234 5678 9012', True)),  # float-like from Excel (12-digit int part)

]

for val, expected in apar_cases:

    got = format_apar_id(val)

    record(f"format_apar_id({val!r})=={expected}", got == expected, f"got {got}")



proper_cases = [

    ('pm shri jnv almora', 'PM Shri JNV Almora'),

    ('john doe',           'John Doe'),

    ('',                   ''),

    (None,                 ''),

]

for val, expected in proper_cases:

    got = to_proper_case(val)

    record(f"to_proper_case({val!r})=={expected!r}", got == expected, f"got {got!r}")



next_class_cases = [

    ('IX-A',  'X-A'),

    ('XII',   'Graduated'),

    ('XI-B',  'XII-B'),

    ('VIII',  'IX'),

    ('XYZ',   'Next Class'),

]

for val, expected in next_class_cases:

    got = get_next_class(val)

    record(f"get_next_class({val!r})=={expected!r}", got == expected, f"got {got!r}")



# ==============================================================================

# SECTION 5 - IX: _derive_paths

# ==============================================================================

section("5. CLASS IX -- _derive_paths() keys")



# Import IX module carefully (it has module-level side effects -- use a temp dir)

import importlib.util, types



def _import_module_from_file(name, filepath):

    spec = importlib.util.spec_from_file_location(name, filepath)

    mod  = importlib.util.module_from_spec(spec)

    spec.loader.exec_module(mod)

    return mod



ix_data_mod = _import_module_from_file(

    'create_complete_data_ix',

    str(IX_PY / 'create_complete_data_ix.py')

)



required_keys = {'DATA_DIR', 'INPUT_FILE', 'OUTPUT_FILE', 'TEMP_FILE', 'CONFIG_FILE'}

paths = ix_data_mod._derive_paths(Path(r'C:\TestBase'))

record("_derive_paths returns all 5 required keys",

       required_keys == set(paths.keys()),

       f"got {set(paths.keys())}")



record("_derive_paths DATA_DIR ends with _appdata",

       str(paths['DATA_DIR']).endswith('_appdata'))



record("_derive_paths INPUT_FILE is primary_data_input.xlsx",

       paths['INPUT_FILE'].name == 'primary_data_input.xlsx')



record("_derive_paths OUTPUT_FILE is complete_school_data.xlsx",

       paths['OUTPUT_FILE'].name == 'complete_school_data.xlsx')



record("_derive_paths TEMP_FILE is temp_primary_input.xlsx",

       paths['TEMP_FILE'].name == 'temp_primary_input.xlsx')



record("_derive_paths CONFIG_FILE is subjects_config.json",

       paths['CONFIG_FILE'].name == 'subjects_config.json')



# ==============================================================================

# SECTION 6 - IX: _extract_marks_with_masks unit tests

# ==============================================================================

section("6. CLASS IX -- _extract_marks_with_masks()")



subjects_3 = ['Math', 'English', 'Hindi']



def _make_df(rows, cols=subjects_3):

    return pd.DataFrame(rows, columns=cols)



# Test 1: all numeric

df1 = _make_df([[30, 40, 50], [20, 25, 35], [10, 15, 20]])

num, na_m, ab_m = ix_data_mod._extract_marks_with_masks(df1, subjects_3, 3, 'test1')

record("_extract_masks numeric -- no NAs", not na_m.any())

record("_extract_masks numeric -- no ABs", not ab_m.any())

record("_extract_masks numeric -- correct values",

       np.allclose(num, [[30,40,50],[20,25,35],[10,15,20]]))



# Test 2: NA values

df2 = _make_df([['NA', 40, 50], [20, 'N/A', 35], [10, 15, 'NOT APPLICABLE']])

num2, na_m2, ab_m2 = ix_data_mod._extract_marks_with_masks(df2, subjects_3, 3, 'test2')

record("_extract_masks NA (0,0) detected",  na_m2[0,0])

record("_extract_masks NA (1,1) detected",  na_m2[1,1])

record("_extract_masks NA (2,2) detected",  na_m2[2,2])

record("_extract_masks NA numeric stays 0", num2[0,0] == 0.0)



# Test 3: AB values

df3 = _make_df([['AB', 40, 50], [20, 'ABSENT', 35], [10, 15, 20]])

num3, na_m3, ab_m3 = ix_data_mod._extract_marks_with_masks(df3, subjects_3, 3, 'test3')

record("_extract_masks AB (0,0) detected",  ab_m3[0,0])

record("_extract_masks AB (1,1) detected",  ab_m3[1,1])

record("_extract_masks AB numeric=0",       num3[0,0] == 0.0)

record("_extract_masks AB NOT in na_mask",  not na_m3[0,0])



# Test 4: blank values (blank_is_na=False)

df4 = _make_df([['', 40, 50], [None, 25, 35], [10, 15, 20]])

num4, na_m4, ab_m4 = ix_data_mod._extract_marks_with_masks(df4, subjects_3, 3, 'test4', blank_is_na=False)

record("_extract_masks blank(blank_is_na=False) -- NOT in na_mask", not na_m4[0,0])

record("_extract_masks blank(blank_is_na=False) -- stays 0.0",      num4[0,0] == 0.0)



# Test 5: blank values (blank_is_na=True)

df5 = _make_df([['', 40, 50], [None, 25, 35], [10, 15, 20]])

num5, na_m5, ab_m5 = ix_data_mod._extract_marks_with_masks(df5, subjects_3, 3, 'test5', blank_is_na=True)

record("_extract_masks blank(blank_is_na=True) -- IS in na_mask", na_m5[0,0])

record("_extract_masks blank(blank_is_na=True) -- None also NA",  na_m5[1,0])



# Test 6: mixed row (NA, AB, numeric, blank)

df6 = _make_df([['NA', 'AB', 75]])

num6, na_m6, ab_m6 = ix_data_mod._extract_marks_with_masks(df6, subjects_3, 1, 'test6')

record("_extract_masks mixed: NA col0", na_m6[0,0])

record("_extract_masks mixed: AB col1", ab_m6[0,1])

record("_extract_masks mixed: numeric col2=75", num6[0,2] == 75.0)



# Test 7: column missing entirely

df7 = pd.DataFrame([{'English': 50, 'Hindi': 40}])  # Math missing

num7, na_m7, ab_m7 = ix_data_mod._extract_marks_with_masks(df7, subjects_3, 1, 'test7')

record("_extract_masks missing column -> na_mask True", na_m7[0,0])



# ==============================================================================

# SECTION 7 - IX: padding in create_temp_clean_file

# ==============================================================================

section("7. CLASS IX -- create_temp_clean_file padding test")



TMPDIR = Path(tempfile.mkdtemp(prefix='rc_test_ix_'))

try:

    input_path = TMPDIR / 'primary_data_input.xlsx'

    appdata    = TMPDIR / '_appdata'

    appdata.mkdir()

    temp_path  = appdata / 'temp_primary_input.xlsx'



    # Write an input file where one marks sheet has FEWER rows than students

    subjects_test = ['English', 'Hindi']



    with pd.ExcelWriter(input_path, engine='openpyxl') as w:

        # 5 students

        pd.DataFrame({

            'Roll': [1,2,3,4,5],

            'Name': ['Alice','Bob','Carol','Dave','Eve'],

            'FatherName': ['']*5, 'MotherName': ['']*5,

            'DOB': ['']*5, 'AparId': ['']*5,

        }).to_excel(w, sheet_name='STUDENT INFO', index=False)



        pd.DataFrame({'SchoolName':['Test School']}).to_excel(w, sheet_name='SCHOOL INFO', index=False)



        # PWT-1 has only 3 rows (fewer than 5 students) -> must be padded

        pd.DataFrame({

            'Roll': [1,2,3], 'Name': ['Alice','Bob','Carol'],

            'English': [30,35,40], 'Hindi': [25,30,35],

        }).to_excel(w, sheet_name='Marks in PWT-1', index=False)



        # All other required sheets -- 5 rows each

        for sheet in ['Marks in PWT-2','Marks in PWT-3','Marks in PWT-4',

                      'T1 Multiple Assessment','T1 Portfolio Weightage','T1 Sub Enrichment',

                      'Half Yearly Exam','T2 Multiple Assessment','T2 Portfolio Weightage',

                      'T2 Sub Enrichment','Annual Exam']:

            pd.DataFrame({

                'Roll': [1,2,3,4,5], 'Name': ['Alice','Bob','Carol','Dave','Eve'],

                'English': [50]*5, 'Hindi': [45]*5,

            }).to_excel(w, sheet_name=sheet, index=False)



    paths_test = {

        'DATA_DIR':    appdata,

        'INPUT_FILE':  input_path,

        'OUTPUT_FILE': appdata / 'complete_school_data.xlsx',

        'TEMP_FILE':   temp_path,

        'CONFIG_FILE': TMPDIR / 'subjects_config.json',

    }



    result = ix_data_mod.create_temp_clean_file(paths_test, subjects_test)

    record("create_temp_clean_file returns True", result is True, f"got {result}")

    record("temp file created",        temp_path.exists())



    if temp_path.exists():

        xls_check = pd.ExcelFile(temp_path)

        df_pwt1 = pd.read_excel(xls_check, 'Marks in PWT-1', keep_default_na=False)

        xls_check.close()

        record("padded sheet has 5 rows (matching student count)",

               len(df_pwt1) == 5,

               f"got {len(df_pwt1)} rows")

        record("padded rows have correct Roll numbers",

               list(df_pwt1['Roll'].astype(int)) == [1,2,3,4,5])

finally:

    shutil.rmtree(TMPDIR, ignore_errors=True)



# ==============================================================================

# SECTION 8 - IX: generate_complete_data end-to-end

# ==============================================================================

section("8. CLASS IX -- generate_complete_data() end-to-end (3 students)")



TMPDIR2 = Path(tempfile.mkdtemp(prefix='rc_test_ix_e2e_'))

try:

    input_path2  = TMPDIR2 / 'primary_data_input.xlsx'

    appdata2     = TMPDIR2 / '_appdata'

    appdata2.mkdir()

    temp_path2   = appdata2 / 'temp_primary_input.xlsx'

    output_path2 = appdata2 / 'complete_school_data.xlsx'



    subjects2 = ['English', 'Hindi']

    n = 3



    def _all_sheets_df(rolls, names, subj_vals=None):

        """Helper: makes a marks sheet with given values (or 50 defaults)."""

        d = {'Roll': rolls, 'Name': names}

        for s in subjects2:

            d[s] = subj_vals if subj_vals else [50] * n

        return pd.DataFrame(d)



    with pd.ExcelWriter(input_path2, engine='openpyxl') as w:

        pd.DataFrame({

            'Roll': [1,2,3], 'Name': ['Alice','Bob','Carol'],

            'FatherName': ['']*3, 'MotherName': ['']*3,

            'DOB': ['']*3, 'AparId': ['']*3,

        }).to_excel(w, sheet_name='STUDENT INFO', index=False)

        pd.DataFrame({'SchoolName':['Test School']}).to_excel(w, sheet_name='SCHOOL INFO', index=False)



        rolls3 = [1,2,3]; names3 = ['Alice','Bob','Carol']



        # PWT sheets with NA, AB, and numeric mix

        df_pwt1 = _all_sheets_df(rolls3, names3).astype(object)

        df_pwt1.loc[0, 'English'] = 'NA'   # student 1 English NA

        df_pwt1.loc[1, 'Hindi']   = 'AB'   # student 2 Hindi AB

        df_pwt1.to_excel(w, sheet_name='Marks in PWT-1', index=False)



        for sheet in ['Marks in PWT-2','Marks in PWT-3','Marks in PWT-4']:

            _all_sheets_df(rolls3, names3).to_excel(w, sheet_name=sheet, index=False)



        for sheet in ['T1 Multiple Assessment','T1 Portfolio Weightage','T1 Sub Enrichment']:

            d2 = {'Roll':rolls3,'Name':names3}

            for s in subjects2:

                d2[s] = [5]*3

            pd.DataFrame(d2).to_excel(w, sheet_name=sheet, index=False)



        d_hy = {'Roll':rolls3,'Name':names3}

        for s in subjects2:

            d_hy[s] = [70]*3

        pd.DataFrame(d_hy).to_excel(w, sheet_name='Half Yearly Exam', index=False)



        for sheet in ['T2 Multiple Assessment','T2 Portfolio Weightage','T2 Sub Enrichment']:

            d3 = {'Roll':rolls3,'Name':names3}

            for s in subjects2:

                d3[s] = [5]*3

            pd.DataFrame(d3).to_excel(w, sheet_name=sheet, index=False)



        d_ann = {'Roll':rolls3,'Name':names3}

        for s in subjects2:

            d_ann[s] = [70]*3

        pd.DataFrame(d_ann).to_excel(w, sheet_name='Annual Exam', index=False)



    paths2 = {

        'DATA_DIR':    appdata2,

        'INPUT_FILE':  input_path2,

        'OUTPUT_FILE': output_path2,

        'TEMP_FILE':   temp_path2,

        'CONFIG_FILE': TMPDIR2 / 'subjects_config.json',

    }



    ok = ix_data_mod.create_temp_clean_file(paths2, subjects2)

    record("IX e2e: create_temp_clean_file succeeded", ok is True)



    if ok:

        ix_data_mod.generate_complete_data(paths2, subjects2)

        record("IX e2e: output file created", output_path2.exists())



        if output_path2.exists():

            xls_out = pd.ExcelFile(output_path2)

            sheets_out = xls_out.sheet_names

            record("IX e2e: STUDENT SUMMARY sheet present",

                   'STUDENT SUMMARY' in sheets_out)

            record("IX e2e: Overall Marks sheet present",

                   'Overall Marks' in sheets_out)

            record("IX e2e: Overall Grade sheet present",

                   'Overall Grade' in sheets_out)



            df_sum = pd.read_excel(xls_out, 'STUDENT SUMMARY', keep_default_na=False)

            record("IX e2e: summary has 3 rows", len(df_sum) == 3,

                   f"got {len(df_sum)}")

            record("IX e2e: summary has Percentage column",

                   'Percentage' in df_sum.columns)

            record("IX e2e: summary has Grade column",

                   'Grade' in df_sum.columns)

            record("IX e2e: summary has Result column",

                   'Result' in df_sum.columns)

            record("IX e2e: summary has Rank column",

                   'Rank' in df_sum.columns)



            df_overall = pd.read_excel(xls_out, 'Overall Marks', keep_default_na=False)

            record("IX e2e: overall marks has 3 rows", len(df_overall) == 3,

                   f"got {len(df_overall)}")



            xls_out.close()

finally:

    shutil.rmtree(TMPDIR2, ignore_errors=True)



# ==============================================================================

# SECTION 9 - IX: create_primary_template_ix.py

# ==============================================================================

section("9. CLASS IX -- create_primary_template_ix (create_template + apply_styles)")



TMPDIR3 = Path(tempfile.mkdtemp(prefix='rc_test_ix_tmpl_'))

try:

    # We need to monkey-patch module globals since the module uses FILENAME etc.

    ix_tmpl_mod = _import_module_from_file(

        'create_primary_template_ix',

        str(IX_PY / 'create_primary_template_ix.py')

    )



    test_filename = TMPDIR3 / 'primary_data_input.xlsx'

    ix_tmpl_mod.FILENAME = test_filename

    ix_tmpl_mod.BASE_DIR = TMPDIR3



    result_tmpl = ix_tmpl_mod.create_template(total_rows=10)

    record("IX template: create_template(10) returns True",

           result_tmpl is True, f"got {result_tmpl}")

    record("IX template: file created", test_filename.exists())



    if test_filename.exists():

        wb = openpyxl.load_workbook(test_filename)

        expected_sheets = [

            'SCHOOL INFO', 'STUDENT INFO',

            'Marks in PWT-1', 'Marks in PWT-2', 'Marks in PWT-3', 'Marks in PWT-4',

            'T1 Multiple Assessment', 'T1 Portfolio Weightage', 'T1 Sub Enrichment',

            'Half Yearly Exam',

            'T2 Multiple Assessment', 'T2 Portfolio Weightage', 'T2 Sub Enrichment',

            'Annual Exam',

            'Co-Scholastic', 'Discipline', 'Skill Subject',

            'Bagless Days', 'Attendance', 'Achievements',

        ]

        for s in expected_sheets:

            record(f"IX template: sheet '{s}' present", s in wb.sheetnames)



        ws_si = wb['STUDENT INFO']

        record("IX template: STUDENT INFO has 11 rows (1 header + 10 data)",

               ws_si.max_row >= 11,

               f"got max_row={ws_si.max_row}")



        # Roll column for empty rows (rows 7-11) should be blank or formula

        # that resolves to blank when STUDENT INFO!A is blank

        ws_pwt = wb['Marks in PWT-1']

        record("IX template: PWT-1 sheet has Roll column",

               ws_pwt.cell(1, 1).value == 'Roll')



        # Sample rows (rows 2-6) should have formula

        cell_val = ws_pwt.cell(2, 1).value

        record("IX template: PWT-1 row2 Roll cell contains formula",

               str(cell_val).startswith('='), f"got {cell_val!r}")



        wb.close()



        # Now test apply_styles_and_protection

        try:

            ix_tmpl_mod.apply_styles_and_protection(total_rows=10)

            wb2 = openpyxl.load_workbook(test_filename)



            # Check banding conditional formatting exists on STUDENT INFO

            ws_si2 = wb2['STUDENT INFO']

            has_cf = len(list(ws_si2.conditional_formatting)) > 0

            record("IX template: apply_styles adds conditional formatting",

                   has_cf)



            # Check header row fill on PWT-1

            ws_pwt2 = wb2['Marks in PWT-1']

            header_fill = ws_pwt2.cell(1, 1).fill.fgColor.rgb

            record("IX template: header row has blue fill (4472C4)",

                   '4472C4' in header_fill, f"got {header_fill}")



            # Check sheet protection on PWT-1

            record("IX template: PWT-1 sheet is protected",

                   ws_pwt2.protection.sheet is True)



            # Check SCHOOL INFO is NOT protected

            ws_sci2 = wb2['SCHOOL INFO']

            record("IX template: SCHOOL INFO sheet is NOT protected",

                   ws_sci2.protection.sheet is False)



            wb2.close()

            record("IX template: apply_styles completes without exception", True)

        except Exception as e:

            record("IX template: apply_styles completes without exception", False,

                   f"{type(e).__name__}: {e}")

finally:

    shutil.rmtree(TMPDIR3, ignore_errors=True)



# ==============================================================================

# SECTION 10 - IX template: main() end-to-end

# ==============================================================================

section("10. CLASS IX -- create_primary_template_ix main()")



TMPDIR4 = Path(tempfile.mkdtemp(prefix='rc_test_ix_main_'))

try:

    ix_tmpl_mod2 = _import_module_from_file(

        'create_primary_template_ix',

        str(IX_PY / 'create_primary_template_ix.py')

    )

    test_filename2 = TMPDIR4 / 'primary_data_input.xlsx'

    ix_tmpl_mod2.FILENAME = test_filename2

    ix_tmpl_mod2.BASE_DIR = TMPDIR4



    try:

        ix_tmpl_mod2.main(total_rows=10)

        record("IX main(10): runs without exception", True)

        record("IX main(10): output file exists", test_filename2.exists())



        if test_filename2.exists():

            wb_main = openpyxl.load_workbook(test_filename2)

            record("IX main(10): workbook has >5 sheets", len(wb_main.sheetnames) > 5,

                   f"got {len(wb_main.sheetnames)}")

            wb_main.close()

    except Exception as e:

        record("IX main(10): runs without exception", False,

               f"{type(e).__name__}: {e}")

        traceback.print_exc()

finally:

    shutil.rmtree(TMPDIR4, ignore_errors=True)



# ==============================================================================

# SECTION 11 - VI-VIII: _derive_paths

# ==============================================================================

section("11. CLASS VI-VIII -- _derive_paths() keys")



vi_data_mod = _import_module_from_file(

    'create_complete_data_vi',

    str(VI_PY / 'create_complete_data.py')

)

paths_vi = vi_data_mod._derive_paths(Path(r'C:\TestBase'))

record("VI-VIII _derive_paths returns all 5 required keys",

       required_keys == set(paths_vi.keys()),

       f"got {set(paths_vi.keys())}")

record("VI-VIII _derive_paths DATA_DIR ends with _appdata",

       str(paths_vi['DATA_DIR']).endswith('_appdata'))



# ==============================================================================

# SECTION 12 - VI-VIII: _extract_marks_with_masks

# ==============================================================================

section("12. CLASS VI-VIII -- _extract_marks_with_masks()")



subjects_vi = ['English', 'Hindi', 'Math']



# Test NA

df_vi_na = pd.DataFrame([['NA', 40, 50]], columns=subjects_vi)

num_vi, na_vi, ab_vi = vi_data_mod._extract_marks_with_masks(df_vi_na, subjects_vi, 1, 'vi_na')

record("VI-VIII _extract_masks: NA detected",  na_vi[0,0])

record("VI-VIII _extract_masks: NA numeric=0", num_vi[0,0] == 0.0)



# Test AB

df_vi_ab = pd.DataFrame([['AB', 40, 50]], columns=subjects_vi)

num_vi2, na_vi2, ab_vi2 = vi_data_mod._extract_marks_with_masks(df_vi_ab, subjects_vi, 1, 'vi_ab')

record("VI-VIII _extract_masks: AB detected",  ab_vi2[0,0])

record("VI-VIII _extract_masks: AB numeric=0", num_vi2[0,0] == 0.0)



# Test numeric pass-through

df_vi_num = pd.DataFrame([[30, 40, 50]], columns=subjects_vi)

num_vi3, na_vi3, ab_vi3 = vi_data_mod._extract_marks_with_masks(df_vi_num, subjects_vi, 1, 'vi_num')

record("VI-VIII _extract_masks: numeric values correct",

       np.allclose(num_vi3[0], [30.0, 40.0, 50.0]))



# ==============================================================================

# SECTION 13 - VI-VIII: generate_complete_data end-to-end

# ==============================================================================

section("13. CLASS VI-VIII -- generate_complete_data() end-to-end (3 students)")



TMPDIR5 = Path(tempfile.mkdtemp(prefix='rc_test_vi_e2e_'))

try:

    input_path5  = TMPDIR5 / 'primary_data_input.xlsx'

    appdata5     = TMPDIR5 / '_appdata'

    appdata5.mkdir()

    temp_path5   = appdata5 / 'temp_primary_input.xlsx'

    output_path5 = appdata5 / 'complete_school_data.xlsx'



    subjects5 = ['English', 'Hindi']

    rolls5 = [1, 2, 3]

    names5 = ['Alice', 'Bob', 'Carol']



    def _mk(vals_eng=None, vals_hin=None):

        return pd.DataFrame({

            'Roll': rolls5, 'Name': names5,

            'English': vals_eng or [50]*3,

            'Hindi':   vals_hin or [45]*3,

        })



    with pd.ExcelWriter(input_path5, engine='openpyxl') as w:

        pd.DataFrame({

            'Roll': rolls5, 'Name': names5,

            'FatherName': ['']*3, 'MotherName': ['']*3,

            'DOB': ['']*3, 'AparId': ['']*3,

        }).to_excel(w, sheet_name='STUDENT INFO', index=False)

        pd.DataFrame({'SchoolName':['Test VI School']}).to_excel(w, sheet_name='SCHOOL INFO', index=False)



        for sh in ['Marks in PWT-1','Marks in PWT-2','Marks in PWT-3','Marks in PWT-4']:

            _mk().to_excel(w, sheet_name=sh, index=False)

        for sh in ['T1 Multiple Assessment','T1 Portfolio Weightage','T1 Sub Enrichment',

                   'T2 Multiple Assessment','T2 Portfolio Weightage','T2 Sub Enrichment']:

            pd.DataFrame({'Roll':rolls5,'Name':names5,'English':[8]*3,'Hindi':[7]*3}

                         ).to_excel(w, sheet_name=sh, index=False)

        for sh in ['Half Yearly Exam','Annual Exam']:

            _mk([70]*3, [65]*3).to_excel(w, sheet_name=sh, index=False)



    paths5 = {

        'DATA_DIR':    appdata5,

        'INPUT_FILE':  input_path5,

        'OUTPUT_FILE': output_path5,

        'TEMP_FILE':   temp_path5,

        'CONFIG_FILE': TMPDIR5 / 'subjects_config.json',

    }



    ok5 = vi_data_mod.create_temp_clean_file(paths5, subjects5)

    record("VI-VIII e2e: create_temp_clean_file succeeded", ok5 is True)



    if ok5:

        vi_data_mod.generate_complete_data(paths5, subjects5)

        record("VI-VIII e2e: output file created", output_path5.exists())



        if output_path5.exists():

            xls5 = pd.ExcelFile(output_path5)

            record("VI-VIII e2e: STUDENT SUMMARY present",

                   'STUDENT SUMMARY' in xls5.sheet_names)

            record("VI-VIII e2e: Half Yearly_50 sheet present",

                   'Half Yearly_50' in xls5.sheet_names)

            record("VI-VIII e2e: Annual_50 sheet present",

                   'Annual_50' in xls5.sheet_names)



            df_sum5 = pd.read_excel(xls5, 'STUDENT SUMMARY', keep_default_na=False)

            record("VI-VIII e2e: summary has 3 rows", len(df_sum5) == 3,

                   f"got {len(df_sum5)}")



            xls5.close()

finally:

    shutil.rmtree(TMPDIR5, ignore_errors=True)



# ==============================================================================

# SECTION 14 - VI-VIII: create_primary_template.py

# ==============================================================================

section("14. CLASS VI-VIII -- create_primary_template (create_template + apply_styles)")



TMPDIR6 = Path(tempfile.mkdtemp(prefix='rc_test_vi_tmpl_'))

try:

    vi_tmpl_mod = _import_module_from_file(

        'create_primary_template_vi',

        str(VI_PY / 'create_primary_template.py')

    )



    test_filename6 = TMPDIR6 / 'primary_data_input.xlsx'

    vi_tmpl_mod.FILENAME = test_filename6

    vi_tmpl_mod.BASE_DIR = TMPDIR6



    result6 = vi_tmpl_mod.create_template(total_rows=10)

    record("VI-VIII template: create_template(10) returns True",

           result6 is True, f"got {result6}")

    record("VI-VIII template: file created", test_filename6.exists())



    if test_filename6.exists():

        wb6 = openpyxl.load_workbook(test_filename6)

        vi_expected_sheets = [

            'SCHOOL INFO', 'STUDENT INFO',

            'Marks in PWT-1', 'Marks in PWT-2', 'Marks in PWT-3', 'Marks in PWT-4',

            'T1 Multiple Assessment', 'T1 Portfolio Weightage', 'T1 Sub Enrichment',

            'Half Yearly Exam',

            'T2 Multiple Assessment', 'T2 Portfolio Weightage', 'T2 Sub Enrichment',

            'Annual Exam',

            'Co-Scholastic', 'Discipline', 'Skill Subject',

            'Bagless Days', 'Attendance', 'Achievements',

        ]

        for s in vi_expected_sheets:

            record(f"VI template: sheet '{s}' present", s in wb6.sheetnames)



        ws_si6 = wb6['STUDENT INFO']

        record("VI template: STUDENT INFO >=11 rows",

               ws_si6.max_row >= 11, f"got {ws_si6.max_row}")



        # Empty rows (beyond sample) should have blank Roll

        # (header=row1, sample=rows2-6, empty=rows7-11)

        empty_roll = ws_si6.cell(11, 1).value

        record("VI template: empty row Roll is blank",

               empty_roll is None or str(empty_roll).strip() == '',

               f"got {empty_roll!r}")



        wb6.close()



        try:

            vi_tmpl_mod.apply_styles_and_protection(total_rows=10)

            wb6b = openpyxl.load_workbook(test_filename6)



            ws_vi_pwt = wb6b['Marks in PWT-1']

            hdr_fill6 = ws_vi_pwt.cell(1,1).fill.fgColor.rgb

            record("VI template: header has blue fill (4472C4)",

                   '4472C4' in hdr_fill6, f"got {hdr_fill6}")

            record("VI template: PWT-1 is protected",

                   ws_vi_pwt.protection.sheet is True)



            ws_vi_cf = wb6b['STUDENT INFO']

            has_cf6 = len(list(ws_vi_cf.conditional_formatting)) > 0

            record("VI template: conditional formatting present", has_cf6)



            wb6b.close()

            record("VI template: apply_styles completes without exception", True)

        except Exception as e:

            record("VI template: apply_styles completes without exception", False,

                   f"{type(e).__name__}: {e}")

finally:

    shutil.rmtree(TMPDIR6, ignore_errors=True)



# ==============================================================================

# SECTION 15 - EDGE CASES

# ==============================================================================

section("15. EDGE CASES -- NA/AB combinations in IX calculation logic")



TMPDIR7 = Path(tempfile.mkdtemp(prefix='rc_test_edge_'))

try:

    input_e  = TMPDIR7 / 'primary_data_input.xlsx'

    appdata_e = TMPDIR7 / '_appdata'

    appdata_e.mkdir()

    temp_e   = appdata_e / 'temp_primary_input.xlsx'

    output_e = appdata_e / 'complete_school_data.xlsx'



    subjects_e = ['English', 'Hindi']



    def _edge_sheet(rolls, names, eng, hin):

        return pd.DataFrame({'Roll':rolls,'Name':names,'English':eng,'Hindi':hin})



    rolls_e = [1, 2, 3]

    names_e = ['AllNA', 'AllAB', 'Normal']



    with pd.ExcelWriter(input_e, engine='openpyxl') as w:

        pd.DataFrame({

            'Roll': rolls_e, 'Name': names_e,

            'FatherName': ['']*3, 'MotherName': ['']*3,

            'DOB': ['']*3, 'AparId': ['']*3,

        }).to_excel(w, sheet_name='STUDENT INFO', index=False)

        pd.DataFrame({'SchoolName':['Edge School']}).to_excel(w, sheet_name='SCHOOL INFO', index=False)



        # Student 1 (AllNA): all NA for both subjects across all sheets

        # Student 2 (AllAB): all AB for both subjects

        # Student 3 (Normal): regular marks



        for sh in ['Marks in PWT-1','Marks in PWT-2','Marks in PWT-3','Marks in PWT-4']:

            _edge_sheet(rolls_e, names_e,

                        ['NA', 'AB', 35],

                        ['NA', 'AB', 32]).to_excel(w, sheet_name=sh, index=False)



        for sh in ['T1 Multiple Assessment','T1 Portfolio Weightage','T1 Sub Enrichment',

                   'T2 Multiple Assessment','T2 Portfolio Weightage','T2 Sub Enrichment']:

            _edge_sheet(rolls_e, names_e,

                        ['NA', 'AB', 4],

                        ['NA', 'AB', 4]).to_excel(w, sheet_name=sh, index=False)



        for sh in ['Half Yearly Exam','Annual Exam']:

            _edge_sheet(rolls_e, names_e,

                        ['NA', 'AB', 65],

                        ['NA', 'AB', 60]).to_excel(w, sheet_name=sh, index=False)



    paths_e = {

        'DATA_DIR':    appdata_e,

        'INPUT_FILE':  input_e,

        'OUTPUT_FILE': output_e,

        'TEMP_FILE':   temp_e,

        'CONFIG_FILE': TMPDIR7 / 'subjects_config.json',

    }



    ok_e = ix_data_mod.create_temp_clean_file(paths_e, subjects_e)

    record("EDGE: create_temp_clean_file succeeded", ok_e is True)

    if ok_e:

        ix_data_mod.generate_complete_data(paths_e, subjects_e)

        record("EDGE: output file created", output_e.exists())



        if output_e.exists():

            xls_e = pd.ExcelFile(output_e)

            df_overall_e = pd.read_excel(xls_e, 'Overall Marks', keep_default_na=False)

            df_sum_e     = pd.read_excel(xls_e, 'STUDENT SUMMARY', keep_default_na=False)

            xls_e.close()



            # Student 1 (all NA): overall should be NA for both subjects

            row1 = df_overall_e[df_overall_e['Roll'] == 1].iloc[0]

            record("EDGE: all-NA student -- English overall is 'NA'",

                   str(row1['English']).upper() == 'NA',

                   f"got {row1['English']!r}")

            record("EDGE: all-NA student -- Hindi overall is 'NA'",

                   str(row1['Hindi']).upper() == 'NA',

                   f"got {row1['Hindi']!r}")



            # Student 2 (all AB): overall should be numeric (0 or low)

            row2 = df_overall_e[df_overall_e['Roll'] == 2].iloc[0]

            record("EDGE: all-AB student -- English overall is NOT 'NA'",

                   str(row2['English']).upper() != 'NA',

                   f"got {row2['English']!r}")



            # Student 3 (normal): check Result is deterministic

            row3_sum = df_sum_e[df_sum_e['Roll'] == 3].iloc[0]

            record("EDGE: normal student -- Result is Pass or Needs Improvement",

                   row3_sum['Result'] in ('Pass', 'Needs Improvement'),

                   f"got {row3_sum['Result']!r}")



            # All-NA student percentage should be 0

            row1_sum = df_sum_e[df_sum_e['Roll'] == 1].iloc[0]

            record("EDGE: all-NA student -- Percentage is 0",

                   float(row1_sum['Percentage']) == 0.0,

                   f"got {row1_sum['Percentage']!r}")

finally:

    shutil.rmtree(TMPDIR7, ignore_errors=True)



# ==============================================================================

# SECTION 16 - Edge: empty student name / roll number handling

# ==============================================================================

section("16. EDGE CASES -- create_temp_clean_file filters invalid students")



TMPDIR8 = Path(tempfile.mkdtemp(prefix='rc_test_filter_'))

try:

    input_f  = TMPDIR8 / 'primary_data_input.xlsx'

    appdata_f = TMPDIR8 / '_appdata'

    appdata_f.mkdir()

    temp_f   = appdata_f / 'temp_primary_input.xlsx'



    # Mix valid and invalid rows

    with pd.ExcelWriter(input_f, engine='openpyxl') as w:

        pd.DataFrame({

            'Roll': [1, 2, '', 0, 4],          # rows 3,4 are invalid (blank/zero roll)

            'Name': ['Alice','Bob','','Dave',''],# row 5 invalid (blank name)

            'FatherName': ['']*5, 'MotherName': ['']*5,

            'DOB': ['']*5, 'AparId': ['']*5,

        }).to_excel(w, sheet_name='STUDENT INFO', index=False)

        pd.DataFrame({'SchoolName':['Test']}).to_excel(w, sheet_name='SCHOOL INFO', index=False)



    paths_f = {

        'DATA_DIR':    appdata_f,

        'INPUT_FILE':  input_f,

        'OUTPUT_FILE': appdata_f / 'out.xlsx',

        'TEMP_FILE':   temp_f,

        'CONFIG_FILE': TMPDIR8 / 'subjects_config.json',

    }

    subjects_f = ['English']

    ok_f = ix_data_mod.create_temp_clean_file(paths_f, subjects_f)

    record("FILTER: returns True for mixed valid/invalid rows", ok_f is True)



    if ok_f and temp_f.exists():

        xls_f = pd.ExcelFile(temp_f)

        df_si_f = pd.read_excel(xls_f, 'STUDENT INFO', keep_default_na=False)

        xls_f.close()

        record("FILTER: only 2 valid students retained",

               len(df_si_f) == 2,

               f"got {len(df_si_f)} students: {df_si_f['Roll'].tolist()}")

finally:

    shutil.rmtree(TMPDIR8, ignore_errors=True)



# ==============================================================================

# SECTION 17 - Edge: missing INPUT_FILE

# ==============================================================================

section("17. EDGE CASES -- create_temp_clean_file with missing input file")



TMPDIR9 = Path(tempfile.mkdtemp(prefix='rc_test_missing_'))

try:

    appdata9 = TMPDIR9 / '_appdata'

    appdata9.mkdir()

    paths9 = {

        'DATA_DIR':    appdata9,

        'INPUT_FILE':  TMPDIR9 / 'nonexistent.xlsx',

        'OUTPUT_FILE': appdata9 / 'out.xlsx',

        'TEMP_FILE':   appdata9 / 'tmp.xlsx',

        'CONFIG_FILE': TMPDIR9 / 'cfg.json',

    }

    ok9 = ix_data_mod.create_temp_clean_file(paths9, ['English'])

    record("MISSING INPUT: create_temp_clean_file returns False",

           ok9 is False, f"got {ok9}")

finally:

    shutil.rmtree(TMPDIR9, ignore_errors=True)



# ==============================================================================

# SECTION 18 - IX PWT best-of-two logic (unit tests on arrays)

# ==============================================================================

section("18. CLASS IX -- PWT best-of-two scaling logic")



# We can test this directly by building minimal arrays and checking math

# PWT weightage: best_of_two / 8  -> 40-mark test -> 5-mark weightage

# best(40, 35) = 40;  40/8 = 5.0

pwt_a = np.array([[40.0]])

na_a  = np.array([[False]])

pwt_b = np.array([[35.0]])

na_b  = np.array([[False]])



# Replicate IX _best_of_two logic

both_na   = na_a & na_b

only_a_na = na_a & ~na_b

only_b_na = na_b & ~na_a

best = np.where(only_a_na, pwt_b,

       np.where(only_b_na, pwt_a,

       np.where(both_na,  0.0,

       np.maximum(pwt_a, pwt_b))))

wt = np.where(both_na, 0.0, np.round(best / 8, 1))



record("PWT best_of_two: max(40,35)=40", best[0,0] == 40.0)

record("PWT weightage: 40/8=5.0", wt[0,0] == 5.0)



# One NA: use the other

pwt_a2 = np.array([[0.0]])

na_a2  = np.array([[True]])

pwt_b2 = np.array([[32.0]])

na_b2  = np.array([[False]])

both_na2   = na_a2 & na_b2

only_a_na2 = na_a2 & ~na_b2

only_b_na2 = na_b2 & ~na_a2

best2 = np.where(only_a_na2, pwt_b2,

        np.where(only_b_na2, pwt_a2,

        np.where(both_na2,   0.0,

        np.maximum(pwt_a2, pwt_b2))))

record("PWT one NA: use the other (32)", best2[0,0] == 32.0)

wt2 = np.where(both_na2, 0.0, np.round(best2 / 8, 1))

record("PWT one NA weightage: 32/8=4.0", wt2[0,0] == 4.0)



# Both NA: result should be 0, best_na True

both_na3 = np.array([[True]]) & np.array([[True]])

wt3 = np.where(both_na3, 0.0, 99.0)

record("PWT both NA: weightage=0", wt3[0,0] == 0.0)



# ==============================================================================

# SECTION 19 - VI-VIII PWT/HY conversion factors

# ==============================================================================

section("19. CLASS VI-VIII -- PWT/HY conversion factor checks")



# VI-VIII: PWT best/2 (40 -> 20), HY/Annual: * 0.625 (80 -> 50)

pwt_40 = np.array([[40.0]])

na_pwt = np.array([[False]])

pwt_wt_vi = np.where(na_pwt, 0.0, np.round(pwt_40 / 2, 1))

record("VI-VIII PWT: 40/2=20.0", pwt_wt_vi[0,0] == 20.0)



hy_80 = np.array([[80.0]])

na_hy = np.array([[False]])

ab_hy = np.array([[False]])

hy_50_vi = np.where(na_hy, 0.0, np.where(ab_hy, 0.0, np.round(hy_80 * 0.625, 1)))

record("VI-VIII HY: 80*0.625=50.0", hy_50_vi[0,0] == 50.0)



hy_60 = np.array([[60.0]])

hy_37_5 = np.where(na_hy, 0.0, np.where(ab_hy, 0.0, np.round(hy_60 * 0.625, 1)))

record("VI-VIII HY: 60*0.625=37.5", hy_37_5[0,0] == 37.5)



# ==============================================================================

# SECTION 20 - _scale_to_100 proportional scaling

# ==============================================================================

section("20. PROPORTIONAL SCALING -- _scale_to_100 logic")



# Replicate the IX scale function directly

_T1_MAX = {'pwt': 5, 'ma': 5, 'port': 5, 'se': 5, 'hy': 80}

_TERM_FULL_MAX = 100



def _scale_to_100_test(raw_sum, na_components, max_map):

    actual_max = np.full_like(raw_sum, float(_TERM_FULL_MAX))

    for na_m, key in na_components:

        actual_max -= np.where(na_m, float(max_map[key]), 0.0)

    safe_max = np.where(actual_max > 0, actual_max, 1.0)

    return np.round(raw_sum / safe_max * _TERM_FULL_MAX, 1)



# All components present (no NA): max=100, score=91 -> 91

raw1 = np.array([[91.0]])

na_none = [(np.array([[False]]), 'pwt'),(np.array([[False]]),'ma'),

           (np.array([[False]]),'port'),(np.array([[False]]),'se'),

           (np.array([[False]]),'hy')]

scaled1 = _scale_to_100_test(raw1, na_none, _T1_MAX)

record("scale_to_100: no NA, 91/100=91.0", scaled1[0,0] == 91.0)



# PWT is NA: max=95, score=91 -> round(91/95*100,1) = 95.8

raw2 = np.array([[91.0]])

na_pwt_only = [(np.array([[True]]), 'pwt'),(np.array([[False]]),'ma'),

               (np.array([[False]]),'port'),(np.array([[False]]),'se'),

               (np.array([[False]]),'hy')]

scaled2 = _scale_to_100_test(raw2, na_pwt_only, _T1_MAX)

expected_s2 = round(91.0 / 95.0 * 100, 1)

record(f"scale_to_100: PWT NA, 91/95*100={expected_s2}",

       abs(scaled2[0,0] - expected_s2) < 0.01,

       f"got {scaled2[0,0]}")



# All NA: safe_max=1 to avoid div/0

raw3 = np.array([[0.0]])

all_na_comp = [(np.array([[True]]), k) for k in ['pwt','ma','port','se','hy']]

# actual_max = 100 - 5 - 5 - 5 - 5 - 80 = 0 -> safe_max = 1

scaled3 = _scale_to_100_test(raw3, all_na_comp, _T1_MAX)

record("scale_to_100: all NA -> result is 0.0 (safe div)", scaled3[0,0] == 0.0)



# ----------------------------------------------------------------------

# SECTION 21 - CLASS XI roll-based alignment (regression test)

# ----------------------------------------------------------------------

section("21. CLASS XI -- marks align by Roll (row order independent)")



TMPDIR10 = Path(tempfile.mkdtemp(prefix='rc_test_xi_align_'))

try:

    temp_xi = TMPDIR10 / 'temp_calc_file.xlsx'

    out_xi  = TMPDIR10 / 'complete_data.xlsx'



    subjects_xi = ['English', 'Maths']

    rolls_std = [1, 2, 3]

    names_std = ['Alice', 'Bob', 'Carol']



    def _mk_marks(rolls, names, eng_vals, math_vals):

        return pd.DataFrame({

            'Roll': rolls, 'Name': names,

            'English': eng_vals, 'Maths': math_vals,

        })



    # Mis-ordered PWT-1: Roll order 2,1,3 to validate Roll-based alignment

    rolls_m = [2, 1, 3]

    names_m = ['Bob', 'Alice', 'Carol']

    eng_m   = [22, 11, 33]

    math_m  = [2, 1, 3]



    with pd.ExcelWriter(temp_xi, engine='openpyxl') as w:

        pd.DataFrame({

            'Subject Name': subjects_xi,

            'Theory Max Marks': [80, 80],

        }).to_excel(w, sheet_name='Subject_Master', index=False)



        pd.DataFrame({

            'Roll': rolls_std,

            'Name': names_std,

        }).to_excel(w, sheet_name='STUDENT INFO', index=False)



        _mk_marks(rolls_m, names_m, eng_m, math_m).to_excel(

            w, sheet_name='Marks in PWT-1', index=False

        )



        for sh in [

            'Marks in PWT-2', 'Marks in PWT-3', 'Marks in PWT-4',

            'T1 Practical-IA Marks', 'T2 Practical-IA Marks',

            'Half Yearly Exam', 'Annual Exam',

        ]:

            _mk_marks(rolls_std, names_std, [10, 20, 30], [1, 2, 3]).to_excel(

                w, sheet_name=sh, index=False

            )



    xi_mod = _import_module_from_file(

        'create_complete_data_xi',

        str(XI_PY / 'create_complete_data.py')

    )

    xi_gen = xi_mod.CompleteDataGeneratorCLI()

    # Silence Unicode log output in some Windows console encodings

    xi_gen.log = lambda _msg: None

    xi_gen._generate_complete_data(temp_xi, out_xi)



    df_pwt1_out = pd.read_excel(out_xi, 'Marks in PWT-1', keep_default_na=False)

    row_roll1 = df_pwt1_out[df_pwt1_out['Roll'] == 1].iloc[0]

    try:

        v_eng = float(row_roll1['English'])

    except (ValueError, TypeError):

        v_eng = None



    record("XI align by Roll: Roll 1 English == 11",

           v_eng == 11.0,

           f"got {row_roll1['English']!r}")

finally:

    shutil.rmtree(TMPDIR10, ignore_errors=True)



# ----------------------------------------------------------------------

# SECTION 22 - CLASS XI invalid-student filtering (regression test)

# ----------------------------------------------------------------------

section("22. CLASS XI -- filters invalid students (blank/zero Roll/Name)")



TMPDIR11 = Path(tempfile.mkdtemp(prefix='rc_test_xi_filter_'))

try:

    temp_xi = TMPDIR11 / 'temp_calc_file.xlsx'

    out_xi  = TMPDIR11 / 'complete_data.xlsx'



    subjects_xi = ['English', 'Maths']

    rolls_all = [1, 2, 0, '', 3]

    names_all = ['Alice', 'Bob', 'Zero', 'Eve', '   ']



    def _mk_marks2(rolls, names, eng_vals, math_vals):

        return pd.DataFrame({

            'Roll': rolls, 'Name': names,

            'English': eng_vals, 'Maths': math_vals,

        })



    with pd.ExcelWriter(temp_xi, engine='openpyxl') as w:

        pd.DataFrame({

            'Subject Name': subjects_xi,

            'Theory Max Marks': [80, 80],

        }).to_excel(w, sheet_name='Subject_Master', index=False)



        pd.DataFrame({

            'Roll': rolls_all,

            'Name': names_all,

        }).to_excel(w, sheet_name='STUDENT INFO', index=False)



        # Subject_Combination with same rows as STUDENT INFO

        combo = pd.DataFrame({

            'Roll': rolls_all,

            'Name': names_all,

            'English': ['[OK]', '[OK]', '[OK]', '[X]', '[OK]'],

            'Maths':   ['[OK]', '[OK]', '[X]', '[OK]', '[OK]'],

        })

        combo.to_excel(w, sheet_name='Subject_Combination', index=False)



        for sh in [

            'Marks in PWT-1', 'Marks in PWT-2', 'Marks in PWT-3', 'Marks in PWT-4',

            'T1 Practical-IA Marks', 'T2 Practical-IA Marks',

            'Half Yearly Exam', 'Annual Exam',

        ]:

            _mk_marks2(rolls_all, names_all, [10, 20, 0, 40, 50], [1, 2, 0, 4, 5]).to_excel(

                w, sheet_name=sh, index=False

            )



        # Other sheets that should be filtered to valid students

        other_sheets = {

            'Co-Scholastic': {'SEWA T1': ['A', 'B', '', None, 'A']},

            'Discipline': {'Discipline T1': ['A', 'B', '', None, 'A']},

            'Bagless Days': {'During Vacation': ['YES', '', '', None, 'NO']},

            'Attendance': {'Term 1 Present': [180, 170, None, '', 160]},

            'Achievements': {'Achievement or Remarks': ['', '', None, 'Won', '']},

            'General Studies': {'Grade T1': ['A1', 'A2', '', None, 'A1']},

        }

        for sh, extra in other_sheets.items():

            data = {'Roll': rolls_all, 'Name': names_all}

            data.update(extra)

            pd.DataFrame(data).to_excel(w, sheet_name=sh, index=False)



    xi_mod2 = _import_module_from_file(

        'create_complete_data_xi_filter',

        str(XI_PY / 'create_complete_data.py')

    )

    xi_gen2 = xi_mod2.CompleteDataGeneratorCLI()

    xi_gen2.log = lambda _msg: None

    xi_gen2._generate_complete_data(temp_xi, out_xi)



    expected_rolls = [1, 2]

    marks_sheets = [

        'Marks in PWT-1', 'Marks in PWT-2', 'Marks in PWT-3', 'Marks in PWT-4',

        'T1 Practical-IA Marks', 'T2 Practical-IA Marks',

        'Half Yearly Exam', 'Annual Exam',

    ]

    for sh in marks_sheets:

        df_out = pd.read_excel(out_xi, sh, keep_default_na=False)

        rolls_out = df_out['Roll'].astype(int).tolist()

        record(f"XI filter invalid students: {sh} rows==2",

               len(df_out) == 2,

               f"got {len(df_out)} rows")

        record(f"XI filter invalid students: {sh} rolls == [1, 2]",

               rolls_out == expected_rolls,

               f"got {rolls_out}")



    # Name check on one sheet is enough to confirm name filtering

    df_pwt1_out = pd.read_excel(out_xi, 'Marks in PWT-1', keep_default_na=False)

    names_out = df_pwt1_out['Name'].astype(str).tolist()

    record("XI filter invalid students: names == ['Alice', 'Bob']",

           names_out == ['Alice', 'Bob'],

           f"got {names_out}")



    # Subject_Combination should also be filtered to valid rolls

    df_combo_out = pd.read_excel(out_xi, 'Subject_Combination', keep_default_na=False)

    combo_rolls = df_combo_out['Roll'].astype(int).tolist()

    record("XI filter invalid students: Subject_Combination rows==2",

           len(df_combo_out) == 2,

           f"got {len(df_combo_out)} rows")

    record("XI filter invalid students: Subject_Combination rolls == [1, 2]",

           combo_rolls == expected_rolls,

           f"got {combo_rolls}")



    # Other sheets should also be filtered to valid rolls

    other_out_sheets = [

        'Co-Scholastic', 'Discipline', 'Bagless Days',

        'Attendance', 'Achievements', 'General Studies',

    ]

    for sh in other_out_sheets:

        df_out = pd.read_excel(out_xi, sh, keep_default_na=False)

        rolls_out = df_out['Roll'].astype(int).tolist()

        record(f"XI filter invalid students: {sh} rows==2",

               len(df_out) == 2,

               f"got {len(df_out)} rows")

        record(f"XI filter invalid students: {sh} rolls == [1, 2]",

               rolls_out == expected_rolls,

               f"got {rolls_out}")

finally:

    shutil.rmtree(TMPDIR11, ignore_errors=True)



# ----------------------------------------------------------------------

# SECTION 23 - Randomized row-order alignment (IX, VI-VIII, XI)

# ----------------------------------------------------------------------

section("23. RANDOMIZED ROW-ORDER -- Roll alignment stress")



# IX: shuffle PWT-1 rows and verify roll-based alignment survives

TMPDIR12 = Path(tempfile.mkdtemp(prefix='rc_test_ix_shuffle_'))

try:

    input_path12  = TMPDIR12 / 'primary_data_input.xlsx'

    appdata12     = TMPDIR12 / '_appdata'

    appdata12.mkdir()

    temp_path12   = appdata12 / 'temp_primary_input.xlsx'

    output_path12 = appdata12 / 'complete_school_data.xlsx'



    subjects12 = ['English', 'Maths']

    rolls12 = list(range(1, 11))

    names12 = [f"S{r:02d}" for r in rolls12]

    rng12 = np.random.default_rng(12345)

    perm12 = rng12.permutation(len(rolls12))

    rolls12_shuf = [rolls12[i] for i in perm12]

    names12_shuf = [names12[i] for i in perm12]



    def _mk_marks_ix(rolls_list, names_list):

        return pd.DataFrame({

            'Roll': rolls_list,

            'Name': names_list,

            'English': [r * 3 for r in rolls_list],

            'Maths':   [r * 5 for r in rolls_list],

        })



    with pd.ExcelWriter(input_path12, engine='openpyxl') as w:

        pd.DataFrame({

            'Roll': rolls12, 'Name': names12,

            'FatherName': [''] * len(rolls12),

            'MotherName': [''] * len(rolls12),

            'DOB': [''] * len(rolls12),

            'AparId': [''] * len(rolls12),

        }).to_excel(w, sheet_name='STUDENT INFO', index=False)

        pd.DataFrame({'SchoolName': ['Test IX Shuffle']}).to_excel(

            w, sheet_name='SCHOOL INFO', index=False

        )



        # Shuffled only for PWT-1

        _mk_marks_ix(rolls12_shuf, names12_shuf).to_excel(

            w, sheet_name='Marks in PWT-1', index=False

        )

        for sh in ['Marks in PWT-2', 'Marks in PWT-3', 'Marks in PWT-4']:

            _mk_marks_ix(rolls12, names12).to_excel(w, sheet_name=sh, index=False)



        for sh in ['T1 Multiple Assessment', 'T1 Portfolio Weightage', 'T1 Sub Enrichment',

                   'T2 Multiple Assessment', 'T2 Portfolio Weightage', 'T2 Sub Enrichment']:

            pd.DataFrame({

                'Roll': rolls12, 'Name': names12,

                'English': [8] * len(rolls12),

                'Maths': [7] * len(rolls12),

            }).to_excel(w, sheet_name=sh, index=False)



        for sh in ['Half Yearly Exam', 'Annual Exam']:

            _mk_marks_ix(rolls12, names12).to_excel(w, sheet_name=sh, index=False)



    paths12 = {

        'DATA_DIR':    appdata12,

        'INPUT_FILE':  input_path12,

        'OUTPUT_FILE': output_path12,

        'TEMP_FILE':   temp_path12,

        'CONFIG_FILE': TMPDIR12 / 'subjects_config.json',

    }



    ok12 = ix_data_mod.create_temp_clean_file(paths12, subjects12)

    record("IX shuffle: create_temp_clean_file succeeded", ok12 is True)



    if ok12:

        ix_data_mod.generate_complete_data(paths12, subjects12)

        record("IX shuffle: output file created", output_path12.exists())



        if output_path12.exists():

            df_ix_pwt1 = pd.read_excel(output_path12, 'Marks in PWT-1', keep_default_na=False)

            row7 = df_ix_pwt1[df_ix_pwt1['Roll'] == 7].iloc[0]

            try:

                v_eng7 = float(row7['English'])

            except (ValueError, TypeError):

                v_eng7 = None

            record("IX shuffle: Roll 7 English == 21",

                   v_eng7 == 21.0, f"got {row7['English']!r}")

finally:

    shutil.rmtree(TMPDIR12, ignore_errors=True)



# VI-VIII: shuffle PWT-1 rows and verify roll-based alignment survives

TMPDIR13 = Path(tempfile.mkdtemp(prefix='rc_test_vi_shuffle_'))

try:

    input_path13  = TMPDIR13 / 'primary_data_input.xlsx'

    appdata13     = TMPDIR13 / '_appdata'

    appdata13.mkdir()

    temp_path13   = appdata13 / 'temp_primary_input.xlsx'

    output_path13 = appdata13 / 'complete_school_data.xlsx'



    subjects13 = ['English', 'Maths']

    rolls13 = list(range(1, 11))

    names13 = [f"V{r:02d}" for r in rolls13]

    rng13 = np.random.default_rng(54321)

    perm13 = rng13.permutation(len(rolls13))

    rolls13_shuf = [rolls13[i] for i in perm13]

    names13_shuf = [names13[i] for i in perm13]



    def _mk_marks_vi(rolls_list, names_list):

        return pd.DataFrame({

            'Roll': rolls_list,

            'Name': names_list,

            'English': [r * 2 for r in rolls_list],

            'Maths':   [r * 4 for r in rolls_list],

        })



    with pd.ExcelWriter(input_path13, engine='openpyxl') as w:

        pd.DataFrame({

            'Roll': rolls13, 'Name': names13,

            'FatherName': [''] * len(rolls13),

            'MotherName': [''] * len(rolls13),

            'DOB': [''] * len(rolls13),

            'AparId': [''] * len(rolls13),

        }).to_excel(w, sheet_name='STUDENT INFO', index=False)

        pd.DataFrame({'SchoolName': ['Test VI-VIII Shuffle']}).to_excel(

            w, sheet_name='SCHOOL INFO', index=False

        )



        _mk_marks_vi(rolls13_shuf, names13_shuf).to_excel(

            w, sheet_name='Marks in PWT-1', index=False

        )

        for sh in ['Marks in PWT-2', 'Marks in PWT-3', 'Marks in PWT-4']:

            _mk_marks_vi(rolls13, names13).to_excel(w, sheet_name=sh, index=False)



        for sh in ['T1 Multiple Assessment', 'T1 Portfolio Weightage', 'T1 Sub Enrichment',

                   'T2 Multiple Assessment', 'T2 Portfolio Weightage', 'T2 Sub Enrichment']:

            pd.DataFrame({

                'Roll': rolls13, 'Name': names13,

                'English': [8] * len(rolls13),

                'Maths': [7] * len(rolls13),

            }).to_excel(w, sheet_name=sh, index=False)



        for sh in ['Half Yearly Exam', 'Annual Exam']:

            _mk_marks_vi(rolls13, names13).to_excel(w, sheet_name=sh, index=False)



    paths13 = {

        'DATA_DIR':    appdata13,

        'INPUT_FILE':  input_path13,

        'OUTPUT_FILE': output_path13,

        'TEMP_FILE':   temp_path13,

        'CONFIG_FILE': TMPDIR13 / 'subjects_config.json',

    }



    ok13 = vi_data_mod.create_temp_clean_file(paths13, subjects13)

    record("VI-VIII shuffle: create_temp_clean_file succeeded", ok13 is True)



    if ok13:

        vi_data_mod.generate_complete_data(paths13, subjects13)

        record("VI-VIII shuffle: output file created", output_path13.exists())



        if output_path13.exists():

            df_vi_pwt1 = pd.read_excel(output_path13, 'Marks in PWT-1', keep_default_na=False)

            row7 = df_vi_pwt1[df_vi_pwt1['Roll'] == 7].iloc[0]

            try:

                v_eng7 = float(row7['English'])

            except (ValueError, TypeError):

                v_eng7 = None

            record("VI-VIII shuffle: Roll 7 English == 14",

                   v_eng7 == 14.0, f"got {row7['English']!r}")

finally:

    shutil.rmtree(TMPDIR13, ignore_errors=True)



# XI: shuffle PWT-1 rows and verify roll-based alignment survives

TMPDIR14 = Path(tempfile.mkdtemp(prefix='rc_test_xi_shuffle_'))

try:

    temp_xi14 = TMPDIR14 / 'temp_calc_file.xlsx'

    out_xi14  = TMPDIR14 / 'complete_data.xlsx'



    subjects14 = ['English', 'Maths']

    rolls14 = list(range(1, 11))

    names14 = [f"XI{r:02d}" for r in rolls14]

    rng14 = np.random.default_rng(999)

    perm14 = rng14.permutation(len(rolls14))

    rolls14_shuf = [rolls14[i] for i in perm14]

    names14_shuf = [names14[i] for i in perm14]



    def _mk_marks_xi(rolls_list, names_list):

        return pd.DataFrame({

            'Roll': rolls_list,

            'Name': names_list,

            'English': [r * 3 for r in rolls_list],

            'Maths':   [r * 6 for r in rolls_list],

        })



    with pd.ExcelWriter(temp_xi14, engine='openpyxl') as w:

        pd.DataFrame({

            'Subject Name': subjects14,

            'Theory Max Marks': [80, 80],

        }).to_excel(w, sheet_name='Subject_Master', index=False)



        pd.DataFrame({

            'Roll': rolls14,

            'Name': names14,

        }).to_excel(w, sheet_name='STUDENT INFO', index=False)



        _mk_marks_xi(rolls14_shuf, names14_shuf).to_excel(

            w, sheet_name='Marks in PWT-1', index=False

        )



        for sh in [

            'Marks in PWT-2', 'Marks in PWT-3', 'Marks in PWT-4',

            'T1 Practical-IA Marks', 'T2 Practical-IA Marks',

            'Half Yearly Exam', 'Annual Exam',

        ]:

            _mk_marks_xi(rolls14, names14).to_excel(w, sheet_name=sh, index=False)



    xi_mod3 = _import_module_from_file(

        'create_complete_data_xi_shuffle',

        str(XI_PY / 'create_complete_data.py')

    )

    xi_gen3 = xi_mod3.CompleteDataGeneratorCLI()

    xi_gen3.log = lambda _msg: None

    xi_gen3._generate_complete_data(temp_xi14, out_xi14)



    df_xi_pwt1 = pd.read_excel(out_xi14, 'Marks in PWT-1', keep_default_na=False)

    row7 = df_xi_pwt1[df_xi_pwt1['Roll'] == 7].iloc[0]

    try:

        v_eng7 = float(row7['English'])

    except (ValueError, TypeError):

        v_eng7 = None

    record("XI shuffle: Roll 7 English == 21",

           v_eng7 == 21.0, f"got {row7['English']!r}")

finally:

    shutil.rmtree(TMPDIR14, ignore_errors=True)



# ==============================================================================

# FINAL SUMMARY

# ==============================================================================

print(f"\n{'='*70}")

print("  FINAL TEST RESULTS SUMMARY")

print(f"{'='*70}")

print(f"  {'Test Name':<65} {'Result'}")

print(f"  {'-'*65} {'------'}")



passed = 0

failed = 0

failed_tests = []



for name, ok, detail in results:

    status = 'PASS' if ok else 'FAIL'

    marker = '' if ok else f'  <- {detail}' if detail else ''

    print(f"  {name:<65} {status}{marker}")

    if ok:

        passed += 1

    else:

        failed += 1

        failed_tests.append((name, detail))



print(f"\n{'='*70}")

print(f"  TOTAL: {passed + failed}  |  PASS: {passed}  |  FAIL: {failed}")

print(f"{'='*70}")



if failed_tests:

    print("\n  FAILED TESTS:")

    for name, detail in failed_tests:

        print(f"    - {name}")

        if detail:

            print(f"      Detail: {detail}")



sys.exit(0 if failed == 0 else 1)

