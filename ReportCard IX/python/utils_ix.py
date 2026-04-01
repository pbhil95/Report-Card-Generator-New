"""
utils_ix.py -- Class IX format-specific configuration.

Pure utility functions have been moved to shared/utils.py.
This file now only contains the subject list and loader that are
specific to the Class IX report card format.
"""

from pathlib import Path
import json
import sys
import os as _os

# -- Shared utilities (import for backwards-compat so existing callers still work) --
if not getattr(sys, 'frozen', False):
    sys.path.insert(0, _os.path.join(_os.path.dirname(__file__), '..', '..', 'shared'))
from utils import (
    is_na_mark, is_ab_mark, to_proper_case, format_int, format_float,
    format_apar_id, get_grade_from_mark, calculate_grade, check_pass_fail,
    get_next_class,
)

# -- IX-specific subject defaults -----------------------------------------------

DEFAULT_SUBJECTS = [
    'English', 'Hindi', 'Language 3', 'Mathematics',
    'Science', 'Social Science', 'Skill Subject'
]


def load_subjects(config_file: Path) -> list:
    """Load subject list from subjects_config.json, falling back to IX defaults."""
    if config_file.exists():
        try:
            with open(config_file, 'r') as f:
                return json.load(f).get('subjects', DEFAULT_SUBJECTS)
        except Exception:
            pass
    return DEFAULT_SUBJECTS
