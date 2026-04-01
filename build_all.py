#!/usr/bin/env python3

"""

build_all.py -- Unified build script for all three Report Card formats.



Run from  P:\\ReportCard All\\  (the folder that contains this file):

    python build_all.py            # build all three + build installer + auto-clean dist

    python build_all.py ix         # build Class IX only

    python build_all.py vi         # build Class VI-VIII only

    python build_all.py xi         # build Class XI only



Output:

    ReportCard VI-VIII\\dist\\VI-VIII\\VI-VIII.exe

    ReportCard IX\\dist\\ReportCard_IX\\ReportCard_IX.exe

    ReportCard XI\\dist\\ReportCard_XI\\ReportCard_XI.exe

    Installer_Output\\JNV_ReportCards_All_v*.exe (for full-suite build)

"""



import sys

import os

import shutil

import subprocess

from pathlib import Path



# -- Root of the whole project (where this script lives) ------------------------

ROOT = Path(__file__).resolve().parent

SHARED_DIR = ROOT / 'shared'

ISS_FILE = ROOT / 'ReportCard_All.iss'



# -- Per-format build configuration ---------------------------------------------

FORMATS = {

    'vi': {

        'label':      'Class VI-VIII',

        'folder':     ROOT / 'ReportCard VI-VIII',

        'entry':      'python/gui_report_card.py',

        'app_name':   'VI-VIII',

        'hidden':     [

            'create_primary_template',

            'create_complete_data',

            'generate_report_card',

        ],

    },

    'ix': {

        'label':      'Class IX',

        'folder':     ROOT / 'ReportCard IX',

        'entry':      'python/gui_report_card_ix.py',

        'app_name':   'ReportCard_IX',

        'hidden':     [

            'create_primary_template_ix',

            'create_complete_data_ix',

            'generate_report_card_ix',

            'utils_ix',

        ],

    },

    'xi': {

        'label':      'Class XI',

        'folder':     ROOT / 'ReportCard XI',

        'entry':      'python/ReportCardGUI.py',

        'app_name':   'ReportCard_XI',

        'hidden':     [

            'create_complete_data',

            'generate_report_card',

            'data_loader',

            'validator',

            'marks_processor',

            'student_builder',

            'report_generator',

            'utils',

        ],

    },

}



# -- Common hidden imports needed by every format --------------------------------

COMMON_HIDDEN = [

    'pandas',

    'pandas._libs.tslibs.base',

    'numpy',

    'openpyxl',

    'openpyxl.styles',

    'openpyxl.styles.protection',

    'openpyxl.formatting.rule',

    'openpyxl.utils',

    'openpyxl.utils.dataframe',

    'jinja2',

    'jinja2.runtime',

    'jinja2.debug',

    'tkinter',

    'tkinter.filedialog',

    'tkinter.messagebox',

    'tkinter.scrolledtext',

]



# Optional dependency stacks that are not used by this project but can be

# auto-collected by PyInstaller hooks (especially via pandas).

# Excluding them keeps _internal much smaller.

COMMON_EXCLUDES = [

    # Existing exclusions

    'matplotlib', 'scipy', 'sphinx', 'pytest', 'tkinter.test',

    # Heavy optional pandas acceleration stack

    'numba', 'llvmlite',

    # Optional Excel engine not used by this project

    'python_calamine',

    # Notebook/IPython ecosystem (unused in GUI app runtime)

    'IPython', 'ipykernel', 'jupyter', 'jupyter_client', 'jupyter_core',

    'notebook', 'nbconvert', 'nbformat', 'qtconsole',

    'jedi', 'parso', 'prompt_toolkit', 'pygments', 'traitlets',

    'stack_data', 'asttokens', 'executing', 'comm', 'wcwidth',

    'zmq', 'pyzmq',

    # Windows interactive tooling not used by these apps

    'pythonwin', 'win32com', 'pywin32_system32', 'win32ui',

    'win32api', 'win32con', 'win32event', 'win32gui', 'win32process',

    'win32timezone', 'win32traceutil', 'pywintypes', 'pythoncom',

]





# -------------------------------------------------------------------------------



def sep():

    print('-' * 60)





def build_format(key: str, cfg: dict) -> bool:

    folder    = cfg['folder']

    app_name  = cfg['app_name']

    entry     = folder / cfg['entry']

    spec_path = folder / f"{app_name}.spec"

    dist_dir  = folder / 'dist'

    build_dir = folder / 'build'



    sep()

    print(f"  Building: {cfg['label']}  ->  {app_name}.exe")

    sep()



    # -- Validate entry point ------------------------------------------------

    if not entry.exists():

        print(f"  ERROR: entry script not found: {entry}")

        return False



    # -- Collect data paths --------------------------------------------------

    # (source_path, destination_inside_bundle)

    datas = [

        (str(folder / 'templates'), 'templates'),

        (str(SHARED_DIR),           'shared'),     # <- shared utilities & templates

    ]



    # Optional assets (logo, watermark, photos)

    for asset in ['logo.png', 'logo.jpg', 'watermark.png', 'watermark.jpg']:

        if (folder / asset).exists():

            datas.append((str(folder / asset), '.'))



    # Do NOT bundle photos into _internal. They are user data and should stay

    # external next to the executable.

    photos_src = folder / 'photos'

    photos_src.mkdir(exist_ok=True)



    datas_str = ',\n        '.join(

        f"(r'{src}', r'{dst}')" for src, dst in datas

    )



    # -- Collect hidden imports ----------------------------------------------

    all_hidden = list(COMMON_HIDDEN) + cfg['hidden']

    imports_str = ',\n        '.join(f"'{h}'" for h in all_hidden)

    excludes_str = ',\n        '.join(f"'{e}'" for e in COMMON_EXCLUDES)



    # -- Path-ex: directories PyInstaller scans for Python modules ----------

    pathex = [

        str(folder),

        str(folder / 'python'),

        str(SHARED_DIR),          # <- shared/utils.py importable without path hacks

    ]

    pathex_str = ', '.join(f"r'{p}'" for p in pathex)



    # -- Write .spec file ----------------------------------------------------

    spec = f"""# -*- mode: python ; coding: utf-8 -*-

# Auto-generated by build_all.py -- do not edit manually.



block_cipher = None



a = Analysis(

    [r'{entry}'],

    pathex=[{pathex_str}],

    binaries=[],

    datas=[

        {datas_str}

    ],

    hiddenimports=[

        {imports_str}

    ],

    hookspath=[],

    hooksconfig={{}},

    runtime_hooks=[],

    excludes=[

        {excludes_str}

    ],

    win_no_prefer_redirects=False,

    win_private_assemblies=False,

    cipher=block_cipher,

    noarchive=False,

)



pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)



exe = EXE(

    pyz,

    a.scripts,

    [],

    exclude_binaries=True,

    name='{app_name}',

    debug=False,

    bootloader_ignore_signals=False,

    strip=False,

    upx=True,

    upx_exclude=[],

    console=False,

    disable_windowed_traceback=False,

    argv_emulation=False,

    target_arch=None,

    codesign_identity=None,

    entitlements_file=None,

)



coll = COLLECT(

    exe,

    a.binaries,

    a.zipfiles,

    a.datas,

    strip=False,

    upx=True,

    upx_exclude=[],

    name='{app_name}',

)

"""

    spec_path.write_text(spec, encoding='utf-8')

    print(f"  Spec file written: {spec_path.name}")



    # -- Run PyInstaller -----------------------------------------------------

    cmd = [

        sys.executable, '-m', 'PyInstaller',

        str(spec_path),

        '--clean',

        '--noconfirm',

    ]



    try:

        result = subprocess.run(cmd, cwd=str(folder), check=True)

    except subprocess.CalledProcessError:

        print(f"\n  BUILD FAILED: {app_name}")

        return False

    except FileNotFoundError:

        print("\n  ERROR: PyInstaller not found. Install with: pip install pyinstaller")

        return False



    # -- Clean up build/ and .spec -------------------------------------------

    if build_dir.exists():

        shutil.rmtree(build_dir)

    if spec_path.exists():

        spec_path.unlink()



    app_dist_dir = dist_dir / app_name

    exe_path = app_dist_dir / f"{app_name}.exe"



    # Ensure external photos folder exists in dist output (outside _internal).

    photos_dest = app_dist_dir / 'photos'

    photos_dest.mkdir(exist_ok=True)

    readme_src = photos_src / 'Readme.txt'

    readme_dest = photos_dest / 'Readme.txt'

    if readme_src.exists() and not readme_dest.exists():

        shutil.copy2(readme_src, readme_dest)



    print(f"\n  Done!  ->  {exe_path}")

    return True





def find_iscc() -> str | None:

    """Return path to Inno Setup compiler (ISCC) if available."""

    found = shutil.which('iscc')

    if found:

        return found



    candidates = [

        Path(r"C:\Program Files (x86)\Inno Setup 6\ISCC.exe"),

        Path(r"C:\Program Files\Inno Setup 6\ISCC.exe"),

    ]

    for path in candidates:

        if path.exists():

            return str(path)

    return None





def compile_installer() -> bool:

    """Compile ReportCard_All.iss into final installer EXE."""

    if not ISS_FILE.exists():

        print(f"\n  ERROR: installer script not found: {ISS_FILE}")

        return False



    iscc = find_iscc()

    if not iscc:

        print("\n  ERROR: ISCC.exe not found. Install Inno Setup 6 first.")

        return False



    sep()

    print("  Building unified installer (Inno Setup)")

    sep()



    try:

        subprocess.run([iscc, str(ISS_FILE)], cwd=str(ROOT), check=True)

    except subprocess.CalledProcessError:

        print("\n  INSTALLER BUILD FAILED")

        return False



    out_dir = ROOT / 'Installer_Output'

    installers = sorted(

        out_dir.glob('JNV_ReportCards_All_v*.exe'),

        key=lambda p: p.stat().st_mtime,

        reverse=True,

    )

    if installers:

        latest = installers[0]

        size_mb = latest.stat().st_size / (1024 * 1024)

        print(f"\n  Installer ready: {latest} ({size_mb:.2f} MB)")

    else:

        print("\n  Installer build completed, but output EXE was not found.")

    return True





def cleanup_dist_folders() -> None:

    """Delete per-format dist folders after successful installer build."""

    sep()

    print("  Cleaning dist folders")

    sep()



    for key in ('vi', 'ix', 'xi'):

        dist_path = FORMATS[key]['folder'] / 'dist'

        if dist_path.exists():

            shutil.rmtree(dist_path)

            print(f"  Removed: {dist_path}")

        else:

            print(f"  Not found (skip): {dist_path}")





def main():

    # Determine which formats to build from command-line args

    requested = [a.lower() for a in sys.argv[1:]]

    if not requested:

        to_build = list(FORMATS.keys())   # build all

    else:

        to_build = []

        for r in requested:

            if r in FORMATS:

                to_build.append(r)

            else:

                print(f"Unknown format '{r}'. Valid options: vi, ix, xi")

                sys.exit(1)



    print()

    print("=" * 60)

    print("  Report Card -- Unified Build Script")

    print(f"  Targets: {', '.join(FORMATS[k]['label'] for k in to_build)}")

    print(f"  Shared directory: {SHARED_DIR}")

    print("=" * 60)



    if not SHARED_DIR.exists():

        print(f"\n  ERROR: shared/ directory not found at {SHARED_DIR}")

        sys.exit(1)



    results = {}

    for key in to_build:

        ok = build_format(key, FORMATS[key])

        results[key] = ok



    # -- Final summary -------------------------------------------------------

    sep()

    print("  SUMMARY")

    sep()

    for key, ok in results.items():

        cfg = FORMATS[key]

        status = "OK" if ok else "FAILED"

        exe = cfg['folder'] / 'dist' / cfg['app_name'] / f"{cfg['app_name']}.exe"

        print(f"  [{status}]  {cfg['label']:20s}  ->  {exe if ok else 'see errors above'}")

    sep()



    if not all(results.values()):

        sys.exit(1)



    # Full suite build: create final installer, then auto-clean dist folders.

    full_suite = set(to_build) == set(FORMATS.keys())

    if full_suite:

        if compile_installer():

            cleanup_dist_folders()

        else:

            print("\n  Skipping dist cleanup because installer build failed.")

            sys.exit(1)

    else:

        print("\n  Partial build selected: installer build/auto-clean skipped.")





if __name__ == '__main__':

    main()

