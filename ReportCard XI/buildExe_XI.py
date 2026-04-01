#!/usr/bin/env python3

"""

Report Card Generator XI - PyInstaller Build Script

Optimized for your folder structure:

- python/ (contains .py files)

- templates/ (HTML files)

- Root assets (logo.png, watermark.jpg, primary_data_input.xlsx)

"""



import os

import sys

import shutil

import subprocess

from pathlib import Path



# ==================== CONFIGURATION ====================

APP_NAME = "ReportCard_XI"

ENTRY_SCRIPT = "python/ReportCardGUI.py"  # Entry point in subfolder

ICON_FILE = None  # Set to "icon.ico" if you have one in root

CONSOLE_MODE = False  # Set True to see console for debugging

# ======================================================



class Builder:

    def __init__(self):

        self.root = Path.cwd()

        self.dist_dir = self.root / 'dist'

        self.build_dir = self.root / 'build'

        self.spec_file = self.root / f"{APP_NAME}.spec"



    def prepare_directories(self):

        # Create required directories including hidden _data

        for dir_name in ['templates', 'photos', '_data']:

            dir_path = self.root / dir_name

            dir_path.mkdir(exist_ok=True)

            print(f"  [OK] {dir_name}/")

        

    def check_structure(self):

        """Verify the exact folder structure from screenshot"""

        print("[?] Checking folder structure...")

        

        # Check entry point exists

        if not (self.root / ENTRY_SCRIPT).exists():

            print(f"[X] Entry script not found: {ENTRY_SCRIPT}")

            print("   Make sure you're running this from the REPORTCARD XI folder")

            return False

        print(f"  [OK] Entry script: {ENTRY_SCRIPT}")

        

        # Check required Python modules

        required_py = ['python/create_complete_data.py', 'python/generate_report_card.py']

        for f in required_py:

            if (self.root / f).exists():

                print(f"  [OK] {f}")

            else:

                print(f"  [X] Missing {f}")

                return False

        

        # Check templates

        if (self.root / 'templates').exists():

            tpl_count = len(list((self.root / 'templates').glob('*.html')))

            print(f"  [OK] templates/ ({tpl_count} HTML files)")

        else:

            print("  [X] Missing templates/ folder")

            return False

            

        # Check optional assets

        for asset in ['logo.png', 'watermark.jpg', 'primary_data_input.xlsx']:

            if (self.root / asset).exists():

                print(f"  [OK] {asset}")

            else:

                print(f"  [!]  {asset} (optional, not found)")

        

        # Create required output directories if missing

        for dir_name in ['output_reports', 'photos']:

            (self.root / dir_name).mkdir(exist_ok=True)

            print(f"  [OK] {dir_name}/")

            

        return True

    

    def generate_spec(self):

        """Generate PyInstaller spec with correct paths"""

        print("\n[*]  Generating build configuration...")

        

        # Use absolute paths and force root placement

        datas = [

            # Use '.' to place at root, not _internal

            (str(self.root / 'templates'), 'templates'),

            (str(self.root / 'photos'), 'photos'),

        ]

        

        # Assets go to root

        for asset in ['logo.png', 'watermark.jpg', 'primary_data_input.xlsx']:

            if (self.root / asset).exists():

                datas.append((str(self.root / asset), '.'))

        

        # Format for spec - use raw strings for Windows paths

        datas_str = ",\n        ".join([f"(r'{src}', r'{dst}')" for src, dst in datas])

            

        # Hidden imports required

        hidden_imports = [

            'create_complete_data',

            'generate_report_card',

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

            'PIL',  # In case image processing is needed later

        ]

        imports_str = ",\n        ".join([f"'{imp}'" for imp in hidden_imports])

        

        spec_content = f'''# -*- mode: python ; coding: utf-8 -*-

import sys

from pathlib import Path



block_cipher = None



# Add both root and python folder to path for imports

pathex = [r'{self.root}', r'{self.root / "python"}']



a = Analysis(

    [r'{self.root / ENTRY_SCRIPT}'],

    pathex=pathex,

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

    excludes=['matplotlib', 'scipy', 'sphinx', 'pytest', 'tkinter.test'],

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

    name='{APP_NAME}',

    debug=False,

    bootloader_ignore_signals=False,

    strip=False,

    upx=True,

    upx_exclude=[],

    console={CONSOLE_MODE},

    disable_windowed_traceback=False,

    argv_emulation=False,

    target_arch=None,

    codesign_identity=None,

    entitlements_file=None,

    {'icon=r"' + str(self.root / ICON_FILE) + '",' if ICON_FILE and (self.root / ICON_FILE).exists() else ''}

)



coll = COLLECT(

    exe,

    a.binaries,

    a.zipfiles,

    a.datas,

    strip=False,

    upx=True,

    upx_exclude=[],

    name='{APP_NAME}'

)

'''

        self.spec_file.write_text(spec_content)

        print(f"  [OK] Created {self.spec_file.name}")

        return True

    

    def build(self):

        """Execute PyInstaller"""

        print(f"\n[B] Building {APP_NAME}...")

        print("=" * 60)

        

        cmd = [

            sys.executable, '-m', 'PyInstaller',

            str(self.spec_file),

            '--clean',

            '--noconfirm'

        ]

        

        try:

            subprocess.run(cmd, check=True)

            print("=" * 60)

            print("[OK] Build successful!")

            return True

        except subprocess.CalledProcessError as e:

            print(f"\n[X] Build failed: {e}")

            return False

        except FileNotFoundError:

            print("\n[X] PyInstaller not found!")

            print("[i] Install with: pip install pyinstaller")

            return False

    

    def cleanup(self):

        """Remove build artifacts, keep only dist"""

        print("\n[C] Cleaning up...")

        if self.build_dir.exists():

            shutil.rmtree(self.build_dir)

            print("  [OK] Removed build/")

        if self.spec_file.exists():

            self.spec_file.unlink()

            print("  [OK] Removed .spec file")

    

    def instructions(self):

        """Show final instructions"""

        output_path = self.dist_dir / APP_NAME

        

        print(f"\n{'='*60}")

        print(f"[P] BUILD COMPLETE: {APP_NAME}")

        print(f"{'='*60}")

        print(f"[D] Location: {output_path.absolute()}")

        print(f"\n[L] Distribution structure:")

        print(f"   {APP_NAME}/")

        print(f"   |--- {APP_NAME}.exe")

        print(f"   |--- templates/          (HTML templates)")

        print(f"   |--- photos/             (put student photos here)")

        print(f"   |--- logo.png")

        print(f"   |--- watermark.jpg")

        print(f"   \--- _internal/          (Python libraries)")

        print(f"\n[!]  Important:")

        print(f"   1. Student photos must be named: 1.jpg, 2.jpg, etc.")

        print(f"   2. Place photos in the 'photos' folder next to the .exe")

        print(f"   3. Generated reports will appear in 'output_reports'")

        print(f"\n[!] Run: {output_path / APP_NAME}.exe")

        print(f"{'='*60}")



    def run(self):

        print(f"[>] Report Card Generator XI - Build Tool\n")

        

        if not self.check_structure():

            return False

        

        if not self.generate_spec():

            return False

        

        if not self.build():

            return False

        

        self.cleanup()

        self.instructions()

        return True



if __name__ == "__main__":

    builder = Builder()

    success = builder.run()

    sys.exit(0 if success else 1)

