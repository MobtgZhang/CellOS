"""Build CellOS.xlsm from the VBA sources using genuine Microsoft Excel 16."""
from __future__ import annotations

import glob
import os
import shutil
import sys
import tempfile
import time
import winreg
from pathlib import Path

import pythoncom
import win32com.client as win32

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
DIST = ROOT / "dist"
ASSETS = ROOT / "assets"
EXCEL_CLSID = "{00024505-0016-0000-C000-000000000046}"
SEC_KEY = r"Software\Microsoft\Office\16.0\Excel\Security"


def read_text(path: Path) -> str:
    # All VBA source files are UTF-8 with all UI text in English.
    return path.read_text(encoding="utf-8-sig")


def collect_modules():
    modules = []
    for path in sorted(SRC.rglob("*.bas")):
        text = read_text(path)
        first = text.splitlines()[0] if text.splitlines() else ""
        if not first.lower().startswith("attribute vb_name"):
            raise RuntimeError(f"Missing VB_Name attribute: {path}")
        name = first.split('"')[1]
        modules.append((name, path))
    return modules


def preserve_wallpaper() -> Path:
    ASSETS.mkdir(exist_ok=True)
    target = ASSETS / "wallpaper.png"
    if not target.exists():
        candidates = [p for p in ASSETS.glob("*.png") if p.name != "wallpaper.png"]
        if not candidates:
            raise RuntimeError("No wallpaper PNG found in assets")
        shutil.copyfile(candidates[0], target)
    return target


def enable_vba_access():
    key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, SEC_KEY, 0, winreg.KEY_READ | winreg.KEY_WRITE)
    try:
        old, typ = winreg.QueryValueEx(key, "AccessVBOM")
    except FileNotFoundError:
        old, typ = None, None
    winreg.SetValueEx(key, "AccessVBOM", 0, winreg.REG_DWORD, 1)
    key.Close()
    return old, typ


def restore_vba_access(old, typ):
    key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, SEC_KEY, 0, winreg.KEY_WRITE)
    try:
        if old is None:
            try:
                winreg.DeleteValue(key, "AccessVBOM")
            except FileNotFoundError:
                pass
        else:
            winreg.SetValueEx(key, "AccessVBOM", 0, typ, old)
    finally:
        key.Close()


def add_dialog_form(vp, code: str):
    form = vp.VBComponents.Add(3)  # vbext_ct_MSForm
    form.Name = "frmDialog"
    designer = form.Designer
    for prop_name, prop_value in (("Width", 420), ("Height", 300), ("Caption", "CellOS")):
        try:
            form.Properties(prop_name).Value = prop_value
        except Exception:
            try:
                setattr(designer, prop_name, prop_value)
            except Exception:
                pass

    prompt = designer.Controls.Add("Forms.Label.1", "lblPrompt", True)
    prompt.Left, prompt.Top, prompt.Width, prompt.Height = 20, 14, 380, 22
    prompt.Caption = "Prompt"

    textbox = designer.Controls.Add("Forms.TextBox.1", "txtInput", True)
    textbox.Left, textbox.Top, textbox.Width, textbox.Height = 20, 44, 380, 176
    textbox.MultiLine = True
    textbox.ScrollBars = 2
    textbox.Text = ""

    ok = designer.Controls.Add("Forms.CommandButton.1", "btnOK", True)
    ok.Left, ok.Top, ok.Width, ok.Height = 248, 234, 70, 28
    ok.Caption = "OK"

    cancel = designer.Controls.Add("Forms.CommandButton.1", "btnCancel", True)
    cancel.Left, cancel.Top, cancel.Width, cancel.Height = 330, 234, 70, 28
    cancel.Caption = "Cancel"

    form.CodeModule.AddFromString(code)


def _watch_excel_windows(app, stop):
    """Diagnostic helper: print Excel top-level window titles while building."""
    import threading
    import win32gui
    import win32process

    try:
        pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
    except Exception:
        pid = -1
    while not stop.is_set():
        found = []

        def cb(hwnd, _):
            if not win32gui.IsWindowVisible(hwnd):
                return
            try:
                wpid = win32process.GetWindowThreadProcessId(hwnd)[1]
            except Exception:
                return
            if wpid == pid:
                title = win32gui.GetWindowText(hwnd)
                cls = win32gui.GetClassName(hwnd)
                if title or cls:
                    found.append(f"{hwnd}:{cls}:{title[:80]}")
        try:
            win32gui.EnumWindows(cb, None)
        except Exception:
            pass
        print("WATCH", " | ".join(found), flush=True)
        stop.wait(5)


def build():
    DIST.mkdir(exist_ok=True)
    wallpaper = preserve_wallpaper()
    modules = collect_modules()
    form_code = read_text(SRC / "forms" / "frmDialog.code.txt")
    workbook_code = read_text(SRC / "workbook" / "ThisWorkbook.txt")

    os.environ["CELLOS_BUILD"] = "1"
    old, typ = enable_vba_access()
    pythoncom.CoInitialize()
    app = None
    watch_stop = None
    tmp_path = Path(tempfile.gettempdir()) / "CellOS_build.xlsm"
    if tmp_path.exists():
        try:
            tmp_path.unlink()
        except PermissionError:
            tmp_path = Path(tempfile.gettempdir()) / f"CellOS_build_{int(time.time())}.xlsm"

    try:
        app = win32.DispatchEx(EXCEL_CLSID)
        app.Visible = False
        watch_stop = None
        if os.environ.get("CELLOS_WATCH") == "1":
            import threading
            watch_stop = threading.Event()
            threading.Thread(target=_watch_excel_windows, args=(app, watch_stop), daemon=True).start()
        app.DisplayAlerts = False
        app.EnableEvents = False
        app.AutomationSecurity = 1  # msoAutomationSecurityLow

        wb = app.Workbooks.Add()
        wb.VBProject.Name = "CellOS27"
        ws = wb.Worksheets(1)
        ws.Name = "Desktop"
        pic = ws.Shapes.AddPicture(str(wallpaper), False, True, 0, 0, 1280, 800)
        pic.Name = "WALLPAPER_CELLOS"
        try:
            pic.LockAspectRatio = False
        except Exception:
            pass

        for name, path in modules:
            component = wb.VBProject.VBComponents.Import(str(path))
            print(f"  imported {name:<18} {component.CodeModule.CountOfLines:>4} lines")

        add_dialog_form(wb.VBProject, form_code)

        this = wb.VBProject.VBComponents("ThisWorkbook")
        this.CodeModule.AddFromString(workbook_code)

        app.DisplayAlerts = False
        wb.SaveAs(str(tmp_path), 52)  # xlOpenXMLWorkbookMacroEnabled
        print(f"SAVED {tmp_path} ({tmp_path.stat().st_size:,} bytes)")

        app.EnableEvents = True
        # Run Boot explicitly to compile all modules and verify the desktop renders.
        app.Run(f"'{wb.Name}'!BootModule.Boot")
        shape_count = ws.Shapes.Count
        print(f"BOOT OK: shapes={shape_count}, sheets={[s.Name for s in wb.Worksheets]}")

        # Avoid OnTime re-entrancy while automating smoke tests.
        app.Run(f"'{wb.Name}'!Dispatcher.StopClock")
        # Smoke-test representative actions, including the shape-click dispatcher
        # path that exercises Arg() and every app renderer.
        for macro, args in [
            ("AppManager.LaunchApp", ("calculator",)),
            ("Calculator.CalculatorAction", ("7",)),
            ("AppManager.LaunchApp", ("terminal",)),
            ("Finder.FinderOpen", ("/",)),
            ("SettingsApp.SettingsOpen", ()),
            ("AboutMac.AboutOpen", ()),
            ("Dispatcher.HandleAction", ("app:notes",)),
            ("Dispatcher.HandleAction", ("calc:8",)),
            ("Dispatcher.HandleAction", ("term:help",)),
            ("Dispatcher.HandleAction", ("over:close",)),
            ("Dispatcher.HandleAction", ("menu:file",)),
            ("Dispatcher.HandleAction", ("menu:view",)),
            ("Dispatcher.HandleAction", ("dock:calculator",)),
            ("BootModule.FitCanvas", ()),
            ("Dispatcher.HandleAction", ("music:play",)),
            ("Dispatcher.HandleAction", ("music:next",)),
            ("Dispatcher.HandleAction", ("music:prev",)),
            ("Dispatcher.HandleAction", ("music:vol:+",)),
            ("Dispatcher.HandleAction", ("music:stop",)),
            ("Dispatcher.HandleAction", ("menu:fullscreen",)),
            ("Dispatcher.HandleAction", ("menu:fullscreen",)),
            ("Dispatcher.HandleAction", ("over:controlcenter",)),
            ("Dispatcher.HandleAction", ("over:close",)),
            *[("AppManager.LaunchApp", (app_id,)) for app_id in (
                "safari", "photos", "calendar", "music", "messages",
                "appstore", "siri", "textedit", "trash",
            )],
            ("Overlays.LaunchpadToggle", ()),
            ("Overlays.LaunchpadToggle", ()),
            ("Overlays.SpotlightToggle", ()),
            ("Overlays.SpotlightToggle", ()),
            ("Overlays.ControlCenterToggle", ()),
            ("Overlays.ControlCenterToggle", ()),
            ("Overlays.MissionControlToggle", ()),
            ("Overlays.MissionControlToggle", ()),
        ]:
            print(f"  SMOKE {macro} ...", flush=True)
            try:
                app.Run(f"'{wb.Name}'!{macro}", *args)
            except Exception as exc:
                print(f"  SMOKE FAIL {macro}: {exc}")
                raise
        print(f"SMOKE OK: shapes after apps={ws.Shapes.Count}")

        wb.Close(False)
        del wb

        # Copy the pristine saved file to the distribution path.
        target = DIST / "CellOS.xlsm"
        shutil.copyfile(tmp_path, target)
        print(f"DIST {target} ({target.stat().st_size:,} bytes)")

        # Reopen distribution copy from temp to verify Workbook_Open auto-start.
        verify_path = Path(tempfile.gettempdir()) / f"CellOS_verify_{int(time.time())}.xlsm"
        shutil.copyfile(target, verify_path)
        wb2 = app.Workbooks.Open(str(verify_path))
        ws2 = wb2.Worksheets("Desktop")
        for _ in range(20):
            if ws2.Shapes.Count >= 30:
                break
            time.sleep(0.25)
        hidden = [s.Name for s in wb2.Worksheets if s.Visible != -1]
        names = [ws2.Shapes(i).Name for i in range(1, ws2.Shapes.Count + 1)]
        print(f"REOPEN OK: shapes={ws2.Shapes.Count}, hidden={hidden}, COS shapes={sum(1 for n in names if n.startswith('COS_'))}")
        if ws2.Shapes.Count < 30 or sum(1 for n in names if n.startswith("COS_")) < 25:
            raise RuntimeError("Auto-start did not render the desktop")
        if "_VFS" not in hidden or "_Settings" not in hidden:
            raise RuntimeError("Virtual storage sheets are not hidden")
        wb2.Close(False)

    finally:
        if watch_stop is not None:
            watch_stop.set()
        try:
            if app is not None:
                app.DisplayAlerts = False
                app.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()
        restore_vba_access(old, typ)


if __name__ == "__main__":
    try:
        build()
    except Exception as exc:
        print(f"BUILD FAILED: {exc}", file=sys.stderr)
        raise
