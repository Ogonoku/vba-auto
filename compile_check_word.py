#!/usr/bin/env python3
"""
compile_check_word.py — VBA compilation check via Word COM

Usage:
    python compile_check_word.py [path_to_bas_file]

If path not specified, uses first .bas file in the script directory.

Requirements:
    pip install pywin32 pywinauto

Word setup:
    File -> Options -> Trust Center -> Trust Center Settings
    -> Macro Settings -> [x] "Trust access to the VBA project object model"
"""

from vba_common import compile_main

if __name__ == "__main__":
    compile_main("word")
