#!/usr/bin/env python3
"""
run_macro_ppt.py — Run VBA macro in PowerPoint and auto-close dialogs

Usage:
    python run_macro_ppt.py [macro_name]

If macro_name not specified, uses 'Typograph.TypographSelectedTable'.

Requirements:
    pip install pywin32 pywinauto
"""

from pathlib import Path
from vba_common import run_main

DEFAULT_MACRO_FILE = Path(__file__).resolve().parent.parent / "Typograph.bas"
DEFAULT_PROCEDURE_NAME = "TypographSelectedTable"

if __name__ == "__main__":
    run_main("ppt", DEFAULT_MACRO_FILE, DEFAULT_PROCEDURE_NAME)
