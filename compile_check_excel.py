#!/usr/bin/env python3
"""
compile_check_excel.py — VBA compilation check via Excel COM

Usage:
    python compile_check_excel.py [path_to_bas_file]

If path not specified, uses first .bas file in the script directory.

Requirements:
    pip install pywin32 pywinauto

Excel setup:
    File -> Options -> Trust Center -> Trust Center Settings
    -> Macro Settings -> [x] "Trust access to the VBA project object model"
"""

from vba_common import compile_main

if __name__ == "__main__":
    compile_main("excel")
