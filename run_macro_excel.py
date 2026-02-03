#!/usr/bin/env python3
"""
run_macro_excel.py — Run VBA macro in Excel and auto-close dialogs

Usage:
    python run_macro_excel.py [macro_name]

If macro_name not specified, uses 'TestExcel.ProcessCells'.

Requirements:
    pip install pywin32 pywinauto
"""

from pathlib import Path
from vba_common import run_main

DEFAULT_MACRO_FILE = Path(__file__).resolve().parent / "TestExcel.bas"
DEFAULT_PROCEDURE_NAME = "ProcessCells"
LOG_FILE = Path(__file__).resolve().parent / "run_macro_excel.log"

if __name__ == "__main__":
    run_main("excel", DEFAULT_MACRO_FILE, DEFAULT_PROCEDURE_NAME, log_file_path=LOG_FILE)
