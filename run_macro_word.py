#!/usr/bin/env python3
"""
run_macro_word.py — Run VBA macro in Word and auto-close dialogs

Usage:
    python run_macro_word.py [macro_name]

If macro_name not specified, uses 'TestWord.ProcessDocument'.

Requirements:
    pip install pywin32 pywinauto
"""

from pathlib import Path
from vba_common import run_main

DEFAULT_MACRO_FILE = Path(__file__).resolve().parent / "TestWord.bas"
DEFAULT_PROCEDURE_NAME = "ProcessDocument"
LOG_FILE = Path(__file__).resolve().parent / "run_macro_word.log"

if __name__ == "__main__":
    run_main("word", DEFAULT_MACRO_FILE, DEFAULT_PROCEDURE_NAME, log_file_path=LOG_FILE)
