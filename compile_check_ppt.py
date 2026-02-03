#!/usr/bin/env python3
"""
compile_check_ppt.py — VBA compilation check via PowerPoint COM

Usage:
    python compile_check_ppt.py [path_to_bas_file]

If path not specified, uses Typograph.bas in the script directory.

Requirements:
    pip install pywin32 pywinauto

PowerPoint setup:
    File -> Options -> Trust Center -> Trust Center Settings
    -> Macro Settings -> [x] "Trust access to the VBA project object model"
"""

from pathlib import Path
from vba_common import compile_main

DEFAULT_BAS = Path(__file__).resolve().parent / "Typograph.bas"

if __name__ == "__main__":
    compile_main("ppt", default_bas=DEFAULT_BAS)
