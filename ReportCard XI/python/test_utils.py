"""
tests/test_utils.py  -  Unit tests for every function in utils.py

Run with:
    python -m pytest tests/ -v
    # or simply:
    python tests/test_utils.py
"""

import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / 'src'))

import math
import unittest
import pandas as pd

from utils import (
    to_proper_case,
    format_int,
    format_float,
    get_grade_from_mark,
    format_apar_id,
    get_next_class,
    is_na_mark,
    is_ab_mark,
)


class TestToProperCase(unittest.TestCase):
    def test_basic(self):
        self.assertEqual(to_proper_case('john doe'), 'John Doe')

    def test_already_title(self):
        self.assertEqual(to_proper_case('John Doe'), 'John Doe')

    def test_all_caps_normal_word(self):
        self.assertEqual(to_proper_case('JOHN DOE'), 'John Doe')

    def test_strip(self):
        self.assertEqual(to_proper_case('  john  '), 'John')

    def test_empty(self):
        self.assertEqual(to_proper_case(''), '')
        self.assertEqual(to_proper_case('   '), '')

    def test_nan(self):
        self.assertEqual(to_proper_case(float('nan')), '')

    def test_none(self):
        self.assertEqual(to_proper_case(None), '')

    def test_pd_na(self):
        self.assertEqual(to_proper_case(pd.NA), '')

    def test_single_word(self):
        self.assertEqual(to_proper_case('amit'), 'Amit')

    def test_mixed_case_words(self):
        self.assertEqual(to_proper_case('ram kumar SHARMA'), 'Ram Kumar Sharma')

    # -- Abbreviation preservation ------------------------------------------
    def test_pm_stays_uppercase(self):
        self.assertEqual(to_proper_case('pm shri jnv almora'), 'PM Shri JNV Almora')

    def test_pm_all_caps_input(self):
        self.assertEqual(to_proper_case('PM SHRI JNV ALMORA'), 'PM Shri JNV Almora')

    def test_pm_mixed_case_input(self):
        # even 'Pm' should be corrected back to 'PM'
        self.assertEqual(to_proper_case('Pm Shri Jnv Almora'), 'PM Shri JNV Almora')

    def test_cbse_preserved(self):
        self.assertEqual(to_proper_case('cbse affiliation'), 'CBSE Affiliation')

    def test_jnv_preserved(self):
        self.assertEqual(to_proper_case('jawahar navodaya vidyalaya jnv'), 'Jawahar Navodaya Vidyalaya JNV')

    def test_abbreviation_in_middle(self):
        self.assertEqual(to_proper_case('affiliated to cbse board'), 'Affiliated To CBSE Board')

    def test_normal_word_not_uppercased(self):
        # 'to', 'the' etc. should not be uppercased just because PM is
        result = to_proper_case('pm shri school')
        self.assertEqual(result, 'PM Shri School')


class TestFormatInt(unittest.TestCase):
    def test_int(self):
        self.assertEqual(format_int(42), '42')

    def test_float_round_down(self):
        self.assertEqual(format_int(41.4), '41')

    def test_float_round_up(self):
        self.assertEqual(format_int(41.6), '42')

    def test_float_exact_half(self):
        # Python banker's rounding: 0.5 -> rounds to nearest even
        result = format_int(2.5)
        self.assertIn(result, ('2', '3'))  # either is acceptable

    def test_string_number(self):
        self.assertEqual(format_int('78'), '78')

    def test_string_float(self):
        self.assertEqual(format_int('78.9'), '79')

    def test_empty_string(self):
        self.assertEqual(format_int(''), '')

    def test_none(self):
        self.assertEqual(format_int(None), '')

    def test_nan_float(self):
        self.assertEqual(format_int(float('nan')), '')

    def test_zero(self):
        self.assertEqual(format_int(0), '0')

    def test_negative(self):
        self.assertEqual(format_int(-5), '-5')

    def test_pd_na(self):
        self.assertEqual(format_int(pd.NA), '')


class TestFormatFloat(unittest.TestCase):
    def test_two_decimals(self):
        self.assertEqual(format_float(78.5), '78.50')

    def test_zero_decimals(self):
        # Python f-string formatting uses banker's rounding; 78.5 -> '78' or '79'
        result = format_float(78.5, 0)
        self.assertIn(result, ('78', '79'))

    def test_exact(self):
        self.assertEqual(format_float(100.0, 2), '100.00')

    def test_none(self):
        self.assertEqual(format_float(None), '')

    def test_nan(self):
        self.assertEqual(format_float(float('nan')), '')

    def test_empty_string(self):
        self.assertEqual(format_float(''), '')

    def test_string_number(self):
        result = format_float('55.555', 2)
        self.assertIn(result, ('55.55', '55.56'))


class TestGetGradeFromMark(unittest.TestCase):
    def test_a1(self):
        self.assertEqual(get_grade_from_mark(91), 'A1')
        self.assertEqual(get_grade_from_mark(100), 'A1')

    def test_a2(self):
        self.assertEqual(get_grade_from_mark(81), 'A2')
        self.assertEqual(get_grade_from_mark(90), 'A2')

    def test_b1(self):
        self.assertEqual(get_grade_from_mark(71), 'B1')
        self.assertEqual(get_grade_from_mark(80), 'B1')

    def test_b2(self):
        self.assertEqual(get_grade_from_mark(61), 'B2')

    def test_c1(self):
        self.assertEqual(get_grade_from_mark(51), 'C1')

    def test_c2(self):
        self.assertEqual(get_grade_from_mark(41), 'C2')

    def test_d(self):
        self.assertEqual(get_grade_from_mark(33), 'D')
        self.assertEqual(get_grade_from_mark(40), 'D')

    def test_e_fail(self):
        self.assertEqual(get_grade_from_mark(0),  'E')
        self.assertEqual(get_grade_from_mark(32), 'E')

    def test_exact_boundary_91(self):
        self.assertEqual(get_grade_from_mark(91), 'A1')

    def test_string_input(self):
        self.assertEqual(get_grade_from_mark('75'), 'B1')

    def test_invalid(self):
        self.assertEqual(get_grade_from_mark('abc'), '')

    def test_none(self):
        self.assertEqual(get_grade_from_mark(None), '')


class TestFormatAparId(unittest.TestCase):
    def test_valid_12_digits(self):
        result, valid = format_apar_id('123456789012')
        self.assertEqual(result, '1234 5678 9012')
        self.assertTrue(valid)

    def test_excel_float_format(self):
        result, valid = format_apar_id('123456789012.0')
        self.assertEqual(result, '1234 5678 9012')
        self.assertTrue(valid)

    def test_too_short(self):
        result, valid = format_apar_id('12345')
        self.assertEqual(result, '12345')
        self.assertFalse(valid)

    def test_too_long(self):
        result, valid = format_apar_id('1234567890123')
        self.assertFalse(valid)

    def test_non_numeric(self):
        result, valid = format_apar_id('ABCDE1234567')
        self.assertFalse(valid)

    def test_empty(self):
        result, valid = format_apar_id('')
        self.assertEqual(result, '')
        self.assertTrue(valid)  # blank is acceptable

    def test_none(self):
        result, valid = format_apar_id(None)
        self.assertEqual(result, '')
        self.assertTrue(valid)

    def test_pd_na(self):
        result, valid = format_apar_id(pd.NA)
        self.assertEqual(result, '')
        self.assertTrue(valid)

    def test_spaces_stripped(self):
        result, valid = format_apar_id('  123456789012  ')
        self.assertEqual(result, '1234 5678 9012')
        self.assertTrue(valid)


class TestGetNextClass(unittest.TestCase):
    def test_simple_progression(self):
        self.assertEqual(get_next_class('VI'),    'VII')
        self.assertEqual(get_next_class('X'),     'XI')
        self.assertEqual(get_next_class('XI'),    'XII')

    def test_with_section(self):
        self.assertEqual(get_next_class('XI-SC'), 'XII-SC')
        self.assertEqual(get_next_class('IX-A'),  'X-A')

    def test_class_xii_graduates(self):
        self.assertEqual(get_next_class('XII'),    'Graduated')
        self.assertEqual(get_next_class('XII-SC'), 'Graduated')

    def test_unknown_class(self):
        self.assertEqual(get_next_class('XIII'),   'Next Class')
        self.assertEqual(get_next_class('UKG'),    'Next Class')

    def test_class_i(self):
        self.assertEqual(get_next_class('I'),      'II')
        self.assertEqual(get_next_class('I-A'),    'II-A')

    def test_class_viii(self):
        self.assertEqual(get_next_class('VIII'),   'IX')

    def test_section_preserved(self):
        self.assertEqual(get_next_class('V-B'),    'VI-B')


class TestIsNaMark(unittest.TestCase):
    """is_na_mark -> True only for explicit 'Not Applicable' sentinels."""

    def test_na_string(self):
        self.assertTrue(is_na_mark('NA'))

    def test_na_lowercase(self):
        self.assertTrue(is_na_mark('na'))

    def test_n_slash_a(self):
        self.assertTrue(is_na_mark('N/A'))

    def test_n_dot_a(self):
        self.assertTrue(is_na_mark('N.A'))
        self.assertTrue(is_na_mark('N.A.'))

    def test_not_applicable_full(self):
        self.assertTrue(is_na_mark('Not Applicable'))

    def test_with_spaces(self):
        self.assertTrue(is_na_mark('  NA  '))

    def test_numeric_not_na(self):
        self.assertFalse(is_na_mark(35))
        self.assertFalse(is_na_mark(0))

    def test_none_not_na(self):
        self.assertFalse(is_na_mark(None))   # None = missing, not NA

    def test_nan_not_na(self):
        self.assertFalse(is_na_mark(float('nan')))

    def test_ab_not_na(self):
        self.assertFalse(is_na_mark('AB'))

    def test_empty_not_na(self):
        self.assertFalse(is_na_mark(''))

    def test_pd_na_not_na(self):
        self.assertFalse(is_na_mark(pd.NA))  # pd.NA = missing, not "NA"


class TestIsAbMark(unittest.TestCase):
    """is_ab_mark -> True only for explicit 'Absent' sentinels."""

    def test_ab_string(self):
        self.assertTrue(is_ab_mark('AB'))

    def test_ab_lowercase(self):
        self.assertTrue(is_ab_mark('ab'))

    def test_absent_full(self):
        self.assertTrue(is_ab_mark('Absent'))
        self.assertTrue(is_ab_mark('ABSENT'))

    def test_with_spaces(self):
        self.assertTrue(is_ab_mark('  AB  '))

    def test_numeric_not_ab(self):
        self.assertFalse(is_ab_mark(0))
        self.assertFalse(is_ab_mark(35))

    def test_none_not_ab(self):
        self.assertFalse(is_ab_mark(None))

    def test_na_not_ab(self):
        self.assertFalse(is_ab_mark('NA'))

    def test_empty_not_ab(self):
        self.assertFalse(is_ab_mark(''))


# ------------------------------------------------------------------------------

if __name__ == '__main__':
    loader  = unittest.TestLoader()
    suite   = unittest.TestSuite()

    for cls in [
        TestToProperCase,
        TestFormatInt,
        TestFormatFloat,
        TestGetGradeFromMark,
        TestFormatAparId,
        TestGetNextClass,
        TestIsNaMark,
        TestIsAbMark,
    ]:
        suite.addTests(loader.loadTestsFromTestCase(cls))

    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)
    sys.exit(0 if result.wasSuccessful() else 1)
