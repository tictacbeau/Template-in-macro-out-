"""
Build script: creates a portable Windows exe using PyInstaller.
Run with: python build_exe.py
Output: dist/TemplateMacroOut/ (copy whole folder to flash drive)
"""

import subprocess
import sys
import os

APP_NAME = "TemplateMacroOut"
MAIN_SCRIPT = "main.py"
ICON_FILE = None  # Set to path of a .ico file if you have one

args = [
    sys.executable, "-m", "PyInstaller",
    "--noconfirm",
    "--onedir",                  # folder mode (faster startup than --onefile)
    "--windowed",                # no console window
    f"--name={APP_NAME}",
    "--add-data=config;config",  # bundle config folder
    # Hidden imports for watchdog and openpyxl
    "--hidden-import=watchdog.observers.polling",
    "--hidden-import=openpyxl.cell._writer",
    "--hidden-import=pkg_resources.py2_warn",
    "--collect-all=openpyxl",
    "--collect-all=rapidfuzz",
    MAIN_SCRIPT,
]

if ICON_FILE and os.path.exists(ICON_FILE):
    args.insert(-1, f"--icon={ICON_FILE}")

print("Building portable exe...")
print(" ".join(args))
result = subprocess.run(args)
if result.returncode == 0:
    print(f"\nBuild successful! Portable app is in: dist/{APP_NAME}/")
    print("Copy the entire dist/{APP_NAME}/ folder to your flash drive.")
else:
    print("\nBuild failed. Check output above for errors.")
    sys.exit(1)
