#!/usr/bin/env python3
"""
install_requirements.py
Run this once to install all packages needed to build and run the
JNV Report Card Suite on the CURRENT Python interpreter.

Usage:
    python install_requirements.py
"""

import subprocess
import sys
import os

PACKAGES = [
    # Core data / Excel
    "pandas",
    "numpy",
    "openpyxl",
    # HTML templating
    "jinja2",
    # Build tool (creates the .exe bundles)
    "pyinstaller",
]


def pip(*args):
    cmd = [sys.executable, "-m", "pip", *args]
    print(f"\n> {' '.join(cmd)}\n")
    result = subprocess.run(cmd)
    if result.returncode != 0:
        print(f"\nERROR: pip command failed (exit {result.returncode})")
        sys.exit(result.returncode)


def main():
    print("=" * 60)
    print(f"  Python : {sys.executable}")
    print(f"  Version: {sys.version.split()[0]}")
    print("=" * 60)

    # Upgrade pip first so it can handle newer metadata formats
    pip("install", "--upgrade", "pip")

    # Install all packages in one shot (faster, resolves conflicts together)
    pip("install", "--upgrade", *PACKAGES)

    print()
    print("=" * 60)
    print("  All packages installed successfully.")
    print("  You can now run:  python build_all.py")
    print("=" * 60)


if __name__ == "__main__":
    main()
