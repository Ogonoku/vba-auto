# VBA Auto

Python scripts that let AI coding assistants compile, run, and debug VBA macros in Microsoft Office — without any manual steps.

## Problem

Working on VBA macros with an AI assistant is painfully manual:

1. AI edits the `.bas` file
2. You manually import it into VBA Editor
3. Office compiles — you copy the error back to the AI
4. You manually run the macro and report the result
5. Repeat

## Solution

These scripts give the AI assistant direct access to the Office VBA pipeline via COM automation:

```
AI assistant
    |
    v
edits *.bas
    |
    v
python compile_check_*.py *.bas   <-- import + compile
    |
    v
python run_macro_*.py Module.Proc <-- run macro
    |
    v
check output / logs
    |
    v
done (or fix and repeat)
```

The AI reads terminal output and log files — no human in the loop.

## Supported Applications

| Application | Compile | Run |
|---|---|---|
| PowerPoint | `compile_check_ppt.py` | `run_macro_ppt.py` |
| Excel | `compile_check_excel.py` | `run_macro_excel.py` |
| Word | `compile_check_word.py` | `run_macro_word.py` |

All app-specific scripts are thin wrappers over `vba_common.py`, which contains the shared logic for COM interaction, error dialog handling, VBE reset, and module management.

## Requirements

- Windows with Microsoft Office (desktop, not web)
- Python 3.8+
- `pip install pywin32 pywinauto`

## Setup

1. Install dependencies:
   ```bash
   pip install pywin32 pywinauto
   ```

2. Enable VBA Project access in your Office app:
   - File > Options > Trust Center > Trust Center Settings
   - Macro Settings > "Trust access to the VBA project object model"

3. Open your document in Office before running the scripts.

## Usage

### Compile check

Import a `.bas` file and compile the VBA project:

```bash
python compile_check_ppt.py MyModule.bas
python compile_check_excel.py MyModule.bas
python compile_check_word.py MyModule.bas
```

Output:
- `[OK] RESULT: ...` — compilation successful
- `[FAIL] RESULT: ERROR` — error text and location (`Module, Line N, Column M`)

### Run macro

Run a macro by `Module.Procedure` name:

```bash
python run_macro_ppt.py "MyModule.MyProcedure"
python run_macro_excel.py "MyModule.MyProcedure"
python run_macro_word.py "MyModule.MyProcedure"
```

Output:
- `[OK] RESULT: SUCCESS` — macro completed
- `[FAIL] RESULT: ERROR` — exception message

## How It Works

**Compilation:**
1. Connects to the running Office app via COM (`GetActiveObject`)
2. Imports the `.bas` file into VBProject
3. Triggers compilation via VBE CommandBars
4. Catches the error dialog with pywinauto
5. Returns error text and cursor position

**Execution:**
1. Connects to Office via COM
2. Calls `Application.Run("DocName!Module.Proc")`
3. A background thread monitors for error dialogs and VBE break mode
4. If a runtime error occurs, the thread closes the dialog and clicks Reset in VBE toolbar

## For AI Assistants

See [VBA_AUTOMATION.md](VBA_AUTOMATION.md) for detailed integration instructions including the full compile-run-check cycle, error handling, and log inspection commands.

## Known Limitations

- Requires a running Office application (no headless mode)
- Trust Center must grant VBA project object model access
- `Application.Run()` blocks while MsgBox is open — use file logging instead

## Test Macros

The `Test*.bas` files are sample VBA modules for testing the scripts:
- `TestPpt.bas` / `TestPptError.bas` — PowerPoint
- `TestExcel.bas` / `TestExcelError.bas` — Excel
- `TestWord.bas` / `TestWordError.bas` — Word

## License

[MIT](LICENSE)
