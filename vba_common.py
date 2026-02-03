"""
vba_common.py — Shared utilities for VBA automation scripts.

Contains all code that was duplicated across compile_check_*.py
and run_macro_*.py: module management, error dialog detection,
VBE cursor position, dialog closer, VBE reset.
"""

import sys
import time
import threading
from pathlib import Path
from datetime import datetime

try:
    import win32com.client
    import win32gui
    import pythoncom
    from win32com.client import Dispatch
except ImportError:
    print("ERROR: pywin32 not installed. Run: pip install pywin32")
    sys.exit(1)

try:
    from pywinauto import findwindows
    from pywinauto.application import Application
except ImportError:
    print("ERROR: pywinauto not installed. Run: pip install pywinauto")
    sys.exit(1)


# ---------------------------------------------------------------------------
# App configuration
# ---------------------------------------------------------------------------

APP_CONFIGS = {
    "ppt": {
        "prog_id": "PowerPoint.Application",
        "collection": "Presentations",
        "active_doc": "ActivePresentation",
        "create_temp": lambda app: app.Presentations.Add(WithWindow=True),
        "close_temp": lambda doc: doc.Close(),
        "app_label": "PowerPoint",
        "run_format": lambda doc_name, macro: f"{doc_name}!{macro}",
    },
    "excel": {
        "prog_id": "Excel.Application",
        "collection": "Workbooks",
        "active_doc": "ActiveWorkbook",
        "create_temp": lambda app: app.Workbooks.Add(),
        "close_temp": lambda doc: doc.Close(SaveChanges=False),
        "app_label": "Excel",
        "run_format": lambda doc_name, macro: macro,
    },
    "word": {
        "prog_id": "Word.Application",
        "collection": "Documents",
        "active_doc": "ActiveDocument",
        "create_temp": lambda app: app.Documents.Add(),
        "close_temp": lambda doc: doc.Close(SaveChanges=False),
        "app_label": "Word",
        "run_format": lambda doc_name, macro: macro,
    },
}


# ---------------------------------------------------------------------------
# Logging helper (used by run_macro scripts)
# ---------------------------------------------------------------------------

_log_file = None


def set_log_file(f):
    global _log_file
    _log_file = f


def log(msg: str) -> None:
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{ts}] {msg}"
    print(line)
    if _log_file is not None:
        try:
            _log_file.write(line + "\n")
            _log_file.flush()
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Module management (replaces check_macro_ppt/excel/word.py)
# ---------------------------------------------------------------------------

def ensure_module(doc, bas_path: Path, app_label: str = "Office") -> tuple[bool, str]:
    """
    Check if module exists in the document's VBProject, remove if found,
    then import the .bas file. Other modules are left untouched.

    Args:
        doc: COM document object (Presentation / Workbook / Document)
        bas_path: path to .bas file
        app_label: application name for Trust Center error message

    Returns:
        (success, message)
    """
    if not bas_path.is_file():
        return False, f"Macro file not found: {bas_path}"

    try:
        vb_project = doc.VBProject
    except Exception as e:
        return False, (
            f"No access to VBProject: {e}\n\n"
            f"{app_label} -> File -> Options -> Trust Center -> Trust Center Settings -> "
            "Macro Settings -> [x] 'Trust access to the VBA project object model'"
        )

    module_name = bas_path.stem
    for comp in vb_project.VBComponents:
        if comp.Name == module_name:
            print(f"  Module '{module_name}' found, replacing...")
            vb_project.VBComponents.Remove(comp)
            break
    else:
        print(f"  Module '{module_name}' not found, adding...")

    try:
        vb_project.VBComponents.Import(str(bas_path))
    except Exception as e:
        return False, f"Import error: {e}"

    time.sleep(0.3)
    return True, "OK"


# ---------------------------------------------------------------------------
# VBE cursor position (used after compile errors)
# ---------------------------------------------------------------------------

def get_vbe_cursor_position(vbe):
    """
    Gets cursor position in VBE after compile error.

    Returns:
        (line_number, column, module_name) or None
    """
    try:
        code_pane = vbe.ActiveCodePane
        if code_pane is None:
            return None

        try:
            start_line, start_col, end_line, end_col = code_pane.GetSelection()
        except TypeError:
            from win32com.client import VARIANT
            start_line = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            start_col = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            end_line = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            end_col = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            code_pane.GetSelection(start_line, start_col, end_line, end_col)
            start_line = start_line.value
            start_col = start_col.value

        module_name = ""
        try:
            module_name = code_pane.CodeModule.Parent.Name
        except Exception:
            pass

        return (start_line, start_col, module_name)

    except Exception as e:
        print(f"DEBUG: Cannot get cursor position: {e}")
        return None


# ---------------------------------------------------------------------------
# VBA error dialog finder (used by compile scripts)
# ---------------------------------------------------------------------------

def find_vba_error_dialog():
    """
    Search for VBA compile error dialog, read its text, click OK.

    Returns:
        dict with 'title' and 'message', or None if no dialog found.
    """
    try:
        all_windows = findwindows.find_elements(top_level_only=True)

        for win in all_windows:
            title = win.name or ""

            if "Microsoft Visual Basic" not in title:
                continue

            # Skip windows with file extensions (main app windows)
            if ".ppt" in title.lower() or ".xls" in title.lower() or ".doc" in title.lower():
                continue

            # Skip main VBE window: "Microsoft Visual Basic for Applications - <filename>"
            if " - " in title and "for Applications" in title:
                print(f"DEBUG: Skipping main VBE window: {title}")
                continue

            # Only match dialog windows (class "#32770")
            try:
                wnd_class = win32gui.GetClassName(win.handle)
            except Exception:
                wnd_class = ""
            if wnd_class != "#32770":
                print(f"DEBUG: Skipping non-dialog window (class={wnd_class!r}): {title}")
                continue

            print(f"DEBUG: Found potential error dialog: {title}")

            try:
                try:
                    app = Application(backend="win32").connect(handle=win.handle)
                except Exception:
                    app = Application(backend="uia").connect(handle=win.handle)

                dlg = app.window(handle=win.handle)

                # Find OK button
                ok_btn = None
                try:
                    for child in dlg.descendants():
                        try:
                            cname = child.class_name()
                        except Exception:
                            cname = getattr(getattr(child, "element_info", None), "control_type", "") or ""
                        if cname != "Button":
                            continue
                        btn_text = (child.window_text() or "").strip()
                        if btn_text in ("OK", "\u041e\u041a"):
                            ok_btn = child
                            break
                except Exception:
                    pass

                if ok_btn is None:
                    print(f"DEBUG: No OK button, skipping: {title}")
                    continue

                # Collect message text (exclude button captions)
                button_captions = ("OK", "\u041e\u041a", "\u0421\u043f\u0440\u0430\u0432\u043a\u0430", "Help", "Debug", "End", "Continue")
                texts = []
                try:
                    for child in dlg.descendants():
                        try:
                            text = (child.window_text() or "").strip()
                            if not text or text in button_captions:
                                continue
                            if text not in texts:
                                texts.append(text)
                        except Exception:
                            pass
                except Exception:
                    pass

                message = "\n".join(texts) if texts else "Could not read error text"

                try:
                    ok_btn.click_input()
                except Exception:
                    try:
                        ok_btn.click()
                    except Exception:
                        try:
                            dlg.close()
                        except Exception:
                            pass

                return {"title": title, "message": message}

            except Exception as e:
                print(f"DEBUG: Error connecting to window: {e}")
                continue

    except Exception as e:
        print(f"DEBUG: Error searching windows: {e}")

    return None


# ---------------------------------------------------------------------------
# VBE Reset (used by run_macro scripts after runtime errors)
# ---------------------------------------------------------------------------

def vbe_reset_via_toolbar(log_fn=None) -> bool:
    """Reset VBE by clicking Reset button in toolbar or via Run->Reset menu."""
    _log = log_fn or print
    try:
        all_windows = findwindows.find_elements(top_level_only=True)
        for win in all_windows:
            title = win.name or ""
            if "Microsoft Visual Basic" not in title or " - " not in title:
                continue
            try:
                app = Application(backend="uia").connect(handle=win.handle)
                vbe_win = app.window(handle=win.handle)
                for child in vbe_win.descendants():
                    try:
                        name = child.window_text() or ""
                        if name in ("Reset", "\u0421\u0431\u0440\u043e\u0441"):
                            child.click_input()
                            _log("  [DialogCloser] Clicked Reset button")
                            return True
                    except Exception:
                        continue
                try:
                    vbe_win.menu_select("Run->Reset")
                    _log("  [DialogCloser] Reset via menu")
                    return True
                except Exception:
                    pass
            except Exception:
                pass
            break
    except Exception as e:
        _log(f"  [DialogCloser] VBE Reset failed: {e}")
    return False


# ---------------------------------------------------------------------------
# DialogCloser — background thread that closes VBA error dialogs
# ---------------------------------------------------------------------------

class DialogCloser:
    """Background thread: monitors and closes VBA error dialogs."""

    def __init__(self, log_fn=None):
        self.closed = []
        self.running = False
        self.thread = None
        self._log = log_fn or print

    def start(self):
        self.running = True
        self.thread = threading.Thread(target=self._monitor_loop, daemon=True)
        self.thread.start()

    def stop(self):
        self.running = False
        if self.thread:
            self.thread.join(timeout=1.0)

    def _monitor_loop(self):
        pythoncom.CoInitialize()
        try:
            while self.running:
                try:
                    all_windows = findwindows.find_elements(top_level_only=True)
                    for win in all_windows:
                        title = win.name or ""
                        if "Microsoft Visual Basic" not in title:
                            continue
                        # Skip main VBE window
                        if "Microsoft Visual Basic" in title and " - " in title:
                            continue
                        # Only dialog windows
                        try:
                            wnd_class = win32gui.GetClassName(win.handle)
                        except Exception:
                            wnd_class = ""
                        if wnd_class != "#32770":
                            continue
                        try:
                            app = Application(backend="win32").connect(handle=win.handle)
                            dlg = app.window(handle=win.handle)
                            target_button = None
                            btn_name = ""
                            for child in dlg.descendants():
                                try:
                                    cname = child.class_name()
                                except Exception:
                                    continue
                                if cname != "Button":
                                    continue
                                btn_text = (child.window_text() or "").strip()
                                n = btn_text.replace("&", "")
                                # Priority: End > OK
                                if n in ("End", "\u0417\u0430\u0432\u0435\u0440\u0448\u0438\u0442\u044c"):
                                    target_button = child
                                    btn_name = btn_text
                                    break
                                if n in ("OK", "\u041e\u041a") and target_button is None:
                                    target_button = child
                                    btn_name = btn_text
                            if target_button:
                                target_button.click()
                                self.closed.append(title)
                                self._log(f"  [DialogCloser] Clicked '{btn_name}' on: {title}")
                                time.sleep(0.5)
                                vbe_reset_via_toolbar(log_fn=self._log)
                        except Exception:
                            continue
                except Exception:
                    pass
                time.sleep(0.2)
        finally:
            pythoncom.CoUninitialize()


# ---------------------------------------------------------------------------
# Generic compile function
# ---------------------------------------------------------------------------

def compile_vba(app_key: str, bas_file: str) -> tuple[bool, str]:
    """
    Import .bas file into the Office app and check compilation.

    Args:
        app_key: one of 'ppt', 'excel', 'word'
        bas_file: path to .bas file

    Returns:
        (success, message)
    """
    cfg = APP_CONFIGS[app_key]
    bas_path = Path(bas_file).resolve()

    if not bas_path.exists():
        return False, f"File not found: {bas_path}"
    if bas_path.suffix.lower() != ".bas":
        return False, f"Expected .bas file, got: {bas_path.suffix}"

    office_app = None
    doc = None
    created_temp = False

    try:
        label = cfg["app_label"]
        print(f"Connecting to {label}...")
        try:
            office_app = win32com.client.GetActiveObject(cfg["prog_id"])
            print(f"  Connected to existing instance")
        except Exception:
            print(f"  No running instance, starting new...")
            office_app = Dispatch(cfg["prog_id"])
            office_app.Visible = True

        collection = getattr(office_app, cfg["collection"])
        if collection.Count > 0:
            doc = getattr(office_app, cfg["active_doc"])
            print(f"  Using active document: {doc.Name}")
        else:
            print(f"  No open documents, creating temp...")
            doc = cfg["create_temp"](office_app)
            created_temp = True

        print(f"Ensuring module in document...")
        ok, msg = ensure_module(doc, bas_path, label)
        if not ok:
            return False, msg
        time.sleep(0.5)

        print(f"Opening VBA Editor...")
        vbe = office_app.VBE
        vbe.MainWindow.Visible = True
        # Ensure the document's VBProject is active (Word defaults to Normal template)
        try:
            vbe.ActiveVBProject = doc.VBProject
        except Exception:
            pass
        time.sleep(0.5)

        print(f"Running compilation...")
        try:
            menu_bar = vbe.CommandBars("Menu Bar")
            debug_menu = menu_bar.Controls("Debug")
            # Find compile command by prefix — caption varies by app/project
            # (e.g. "Compi&le VBAProject", "Compi&le Normal", "Compi&le Project")
            compile_cmd = None
            for i in range(1, debug_menu.Controls.Count + 1):
                ctrl = debug_menu.Controls(i)
                caption = ctrl.Caption.replace("&", "")
                if caption.startswith("Compile"):
                    compile_cmd = ctrl
                    break
            if compile_cmd is None:
                print("  Compile command not found in Debug menu")
            elif not compile_cmd.Enabled:
                print("  Compile command unavailable (project already compiled or in debug mode)")
            else:
                compile_cmd.Execute()
        except Exception as e:
            print(f"  Alternative compilation method... ({e})")

        time.sleep(1.0)

        print(f"Checking for error dialogs...")
        error_info = find_vba_error_dialog()

        if error_info:
            error_location = ""
            time.sleep(0.3)
            cursor_info = get_vbe_cursor_position(vbe)
            if cursor_info:
                line_num, col_num, mod_name = cursor_info
                if mod_name:
                    error_location = f"\nLocation: {mod_name}, Line {line_num}, Column {col_num}"
                else:
                    error_location = f"\nLocation: Line {line_num}, Column {col_num}"
                print(f"  Error at line {line_num}, column {col_num}")
            # Reset VBE so it doesn't stay in error state for next call
            try:
                menu_bar = vbe.CommandBars("Menu Bar")
                run_menu = menu_bar.Controls("Run")
                for i in range(1, run_menu.Controls.Count + 1):
                    ctrl = run_menu.Controls(i)
                    if "Reset" in ctrl.Caption and ctrl.Enabled:
                        ctrl.Execute()
                        print("  VBE reset after error")
                        break
            except Exception:
                pass
            return False, f"Compile error:\n{error_info['title']}\n{error_info['message']}{error_location}"

        print(f"Closing VBA Editor...")
        vbe.MainWindow.Visible = False
        return True, "Compilation successful"

    except Exception as e:
        return False, f"Unexpected error: {e}"

    finally:
        if created_temp and doc:
            try:
                print(f"Closing temp document...")
                cfg["close_temp"](doc)
            except Exception:
                pass
            if office_app:
                try:
                    if getattr(office_app, cfg["collection"]).Count == 0:
                        print(f"Closing {cfg['app_label']}...")
                        office_app.Quit()
                except Exception:
                    pass


# ---------------------------------------------------------------------------
# Generic run macro function
# ---------------------------------------------------------------------------

def resolve_bas_path(macro_name: str, script_dir: Path, default_macro_file: Path) -> Path:
    """Resolve .bas file path from macro name."""
    if "." in macro_name:
        module_name = macro_name.split(".")[0]
    else:
        module_name = default_macro_file.stem
    bas_path = script_dir / f"{module_name}.bas"
    if not bas_path.exists():
        bas_path = default_macro_file
    return bas_path


def run_macro(app_key: str, macro_name: str, bas_path: Path, log_fn=None) -> tuple[bool, str]:
    """
    Run a VBA macro in the Office app.

    Args:
        app_key: one of 'ppt', 'excel', 'word'
        macro_name: 'Module.Procedure'
        bas_path: path to .bas file
        log_fn: logging function (defaults to print)

    Returns:
        (success, message)
    """
    cfg = APP_CONFIGS[app_key]
    _log = log_fn or print

    try:
        label = cfg["app_label"]
        _log(f"Connecting to {label}...")
        office_app = win32com.client.GetActiveObject(cfg["prog_id"])
        _log("  Connected to existing instance")

        collection = getattr(office_app, cfg["collection"])
        if collection.Count == 0:
            return False, f"No document open. Please open a document in {label} first."

        doc = getattr(office_app, cfg["active_doc"])
        _log(f"  Active document: {doc.Name}")

        dialog_closer = DialogCloser(log_fn=_log)
        _log("Ensuring module in document...")
        ok, msg = ensure_module(doc, bas_path, label)
        if not ok:
            return False, msg
        _log("  Module ready.")

        _log("Starting dialog monitor...")
        dialog_closer.start()
        time.sleep(0.3)

        # Excel needs foreground window for dialog detection
        if app_key == "excel":
            try:
                office_app.Visible = True
                hwnd = int(office_app.Hwnd)
                win32gui.SetForegroundWindow(hwnd)
                time.sleep(0.2)
            except Exception:
                pass

        full_macro = cfg["run_format"](doc.Name, macro_name)
        _log(f"Running macro: {full_macro}...")
        try:
            office_app.Run(full_macro)
        except Exception as e:
            dialog_closer.stop()
            return False, str(e)

        time.sleep(0.5)
        dialog_closer.stop()

        if dialog_closer.closed:
            return True, f"Macro completed. Dialogs closed: {len(dialog_closer.closed)}"
        return True, "Macro completed (no dialogs)"

    except Exception as e:
        return False, str(e)


# ---------------------------------------------------------------------------
# Common main() helpers
# ---------------------------------------------------------------------------

def compile_main(app_key: str, default_bas: str | Path | None = None):
    """Generic main() for compile_check scripts."""
    cfg = APP_CONFIGS[app_key]

    if len(sys.argv) > 1:
        bas_file = sys.argv[1]
    elif default_bas:
        bas_file = str(default_bas)
    else:
        script_dir = Path(sys.argv[0]).resolve().parent
        bas_files = list(script_dir.glob("*.bas"))
        if bas_files:
            bas_file = str(bas_files[0])
        else:
            print("ERROR: No .bas file specified and none found in current directory")
            sys.exit(1)

    print("=" * 60)
    print(f"VBA Compile Check via {cfg['app_label']} COM")
    print("=" * 60)
    print(f"File: {Path(bas_file).name}")
    print()

    success, message = compile_vba(app_key, bas_file)

    print()
    print("=" * 60)
    if success:
        print("[OK] RESULT: SUCCESS")
        print(message)
        sys.exit(0)
    else:
        print("[FAIL] RESULT: ERROR")
        print(message)
        sys.exit(1)


def run_main(app_key: str, default_macro_file: Path, default_procedure: str,
             log_file_path: Path | None = None):
    """Generic main() for run_macro scripts."""
    cfg = APP_CONFIGS[app_key]
    script_dir = Path(sys.argv[0]).resolve().parent

    macro_name = f"{default_macro_file.stem}.{default_procedure}"
    if len(sys.argv) > 1:
        macro_name = sys.argv[1]

    bas_path = resolve_bas_path(macro_name, script_dir, default_macro_file)

    def _run():
        log_fn = log if log_file_path else print

        log_fn("=" * 60)
        log_fn(f"VBA Macro Runner for {cfg['app_label']}")
        log_fn("=" * 60)
        log_fn(f"Macro: {macro_name}")
        log_fn("")

        success, message = run_macro(app_key, macro_name, bas_path, log_fn=log_fn)

        log_fn("")
        log_fn("=" * 60)
        if success:
            log_fn("[OK] RESULT: SUCCESS")
            log_fn(message)
        else:
            log_fn("[FAIL] RESULT: ERROR")
            log_fn(message)
        return success

    if log_file_path:
        with open(log_file_path, "a", encoding="utf-8") as f:
            set_log_file(f)
            success = _run()
            set_log_file(None)
    else:
        success = _run()

    sys.exit(0 if success else 1)
