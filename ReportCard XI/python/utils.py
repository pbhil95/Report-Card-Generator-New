"""
utils.py - Re-exports from shared/utils.py for Class XI.

This module intentionally keeps the historical import style:
    from utils import ...
inside the XI codebase, while sourcing the real implementations from
shared/utils.py without circular-import risks.
"""

from __future__ import annotations

import importlib.util
import sys
from pathlib import Path


def _load_shared_utils_module():
    """
    Load shared/utils.py as an isolated module name so this local file
    (also named utils.py) never imports itself by mistake.
    """
    candidates: list[Path] = []

    # Source-tree run
    here = Path(__file__).resolve()
    candidates.append(here.parents[2] / 'shared' / 'utils.py')

    # Frozen runs (onedir/onefile)
    if getattr(sys, 'frozen', False):
        meipass = getattr(sys, '_MEIPASS', None)
        if meipass:
            candidates.append(Path(meipass) / 'shared' / 'utils.py')
        exe_dir = Path(sys.executable).resolve().parent
        candidates.append(exe_dir / '_internal' / 'shared' / 'utils.py')
        candidates.append(exe_dir / 'shared' / 'utils.py')

    for shared_utils_path in candidates:
        if not shared_utils_path.exists():
            continue
        spec = importlib.util.spec_from_file_location(
            '_shared_utils_for_xi',
            str(shared_utils_path),
        )
        if spec and spec.loader:
            module = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(module)
            return module

    raise ImportError(
        "Could not locate shared/utils.py for Class XI utilities."
    )


_shared_utils = _load_shared_utils_module()

# Re-export public helpers expected by existing XI modules.
is_na_mark = _shared_utils.is_na_mark
is_ab_mark = _shared_utils.is_ab_mark
to_proper_case = _shared_utils.to_proper_case
format_int = _shared_utils.format_int
format_float = _shared_utils.format_float
format_apar_id = _shared_utils.format_apar_id
get_grade_from_mark = _shared_utils.get_grade_from_mark
calculate_grade = _shared_utils.calculate_grade
check_pass_fail = _shared_utils.check_pass_fail
get_next_class = _shared_utils.get_next_class
_CLASS_MAP = _shared_utils._CLASS_MAP
_PRESERVE_UPPER = _shared_utils._PRESERVE_UPPER

__all__ = [
    'is_na_mark',
    'is_ab_mark',
    'to_proper_case',
    'format_int',
    'format_float',
    'format_apar_id',
    'get_grade_from_mark',
    'calculate_grade',
    'check_pass_fail',
    'get_next_class',
    '_CLASS_MAP',
    '_PRESERVE_UPPER',
]
