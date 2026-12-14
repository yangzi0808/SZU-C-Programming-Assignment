#!/usr/bin/env python3
"""Reliable UI-driven control for Dev-C++ 5.11 on Windows."""

from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import time
import warnings
from pathlib import Path

import win32clipboard
import win32gui
from pywinauto import Desktop
from pywinauto.application import Application

warnings.filterwarnings("ignore", message="32-bit application should be automated using 32-bit Python")

DEVCPP = Path(os.environ.get("DEVCPP_EXE", r"C:\Program Files\Dev-Cpp\devcpp.exe"))
MAIN_CLASS = "TMainForm"
EDITOR_CLASS = "TSynEdit"
DIALOG_CLASS = "#32770"
SAVE_AS_TITLE = "Save As"


def _normalized(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")


def _pid(window) -> int:
    try:
        return int(window.process_id())
    except Exception:
        return -1


def _main_windows(app: Application) -> list:
    found = []
    for window in app.windows(visible_only=False):
        try:
            if window.class_name() == MAIN_CLASS and window.is_visible():
                found.append(window)
        except Exception:
            continue
    return found


def connect(launch_if_needed: bool = True):
    if not DEVCPP.is_file():
        raise RuntimeError(f"Dev-C++ executable not found: {DEVCPP}")
    try:
        app = Application(backend="win32").connect(path=str(DEVCPP), timeout=3)
    except Exception:
        if not launch_if_needed:
            raise
        subprocess.Popen([str(DEVCPP)], cwd=str(DEVCPP.parent))
        deadline = time.monotonic() + 10
        last_error = None
        while time.monotonic() < deadline:
            try:
                app = Application(backend="win32").connect(path=str(DEVCPP), timeout=1)
                break
            except Exception as error:
                last_error = error
                time.sleep(0.25)
        else:
            raise RuntimeError(f"Dev-C++ did not start: {last_error}")

    windows = _main_windows(app)
    if len(windows) != 1:
        details = [
            {"handle": getattr(window, "handle", None), "title": window.window_text(), "pid": _pid(window)}
            for window in windows
        ]
        raise RuntimeError(f"Expected one visible Dev-C++ main window, found {len(windows)}: {details}")
    return app, windows[0]


def _set_clipboard(text: str) -> None:
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32clipboard.CF_UNICODETEXT, text)
    finally:
        win32clipboard.CloseClipboard()


def _paste(target, text: str) -> None:
    _set_clipboard(text)
    target.type_keys("^a")
    target.type_keys("^v")


def _focus_main(main) -> None:
    if main.is_minimized():
        main.restore()
    try:
        main.set_focus()
    except Exception:
        main.click_input(coords=(100, 10))
    if win32gui.GetForegroundWindow() != main.handle:
        main.click_input(coords=(100, 10))


def _editors(main) -> list:
    return [editor for editor in main.descendants(class_name=EDITOR_CLASS) if editor.is_visible()]


def current_editor(main):
    editors = _editors(main)
    if len(editors) != 1:
        raise RuntimeError(f"Expected one visible TSynEdit, found {len(editors)}")
    return editors[0]


def editor_with_text(main, text: str):
    for editor in _editors(main):
        if _normalized(editor.window_text()) == _normalized(text):
            return editor
    return None


def _wait_for_path(path: Path, timeout: float = 8.0) -> bool:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if path.is_file():
            return True
        time.sleep(0.15)
    return False


def _visible_dialogs(title: str | None = None, require_filename: bool = False) -> list:
    rows = []
    for window in Desktop(backend="win32").windows(visible_only=True):
        try:
            if window.class_name() != DIALOG_CLASS:
                continue
            if title is not None and window.window_text() != title:
                continue
            if require_filename:
                controls = window.children()
                if not any(c.control_id() == 1148 and c.class_name() == "Edit" for c in controls):
                    continue
            rows.append(window)
        except Exception:
            continue
    return rows


def _find_dialog(title: str | None = None, require_filename: bool = False, timeout: float = 6.0):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        rows = _visible_dialogs(title, require_filename)
        if rows:
            return rows[0]
        time.sleep(0.15)
    return None


def _paste_into_dialog(dialog, text: str) -> None:
    app = Application(backend="win32").connect(handle=dialog.handle)
    window = app.window(handle=dialog.handle)
    target = window.child_window(control_id=1148, class_name="Edit")
    handle = target.handle
    win32gui.SendMessage(handle, 0x00B1, 0, -1)  # EM_SETSEL: select all
    _set_clipboard(text)
    win32gui.SendMessage(handle, 0x0302, 0, 0)  # WM_PASTE
    time.sleep(0.4)
    actual = win32gui.GetWindowText(handle)
    if actual != text:
        win32gui.SetWindowText(handle, text)
        time.sleep(0.25)
        actual = win32gui.GetWindowText(handle)
    if actual != text:
        raise RuntimeError(f"Dialog filename control contains {actual!r}, expected {text!r}")


def _click_dialog_button(dialog, control_id: int) -> None:
    app = Application(backend="win32").connect(handle=dialog.handle)
    window = app.window(handle=dialog.handle)
    button = window.child_window(control_id=control_id, class_name="Button")
    win32gui.PostMessage(button.handle, 0x00F5, 0, 0)  # BM_CLICK


def open_file(path: Path):
    path = path.resolve()
    expected = path.read_text(encoding="utf-8-sig")
    app, main = connect()
    if editor_with_text(main, expected) is not None:
        return app, main

    last_error = None
    for attempt in range(3):
        _focus_main(main)
        if not _visible_dialogs(require_filename=True):
            main.type_keys("^o")
        dialog = _find_dialog(require_filename=True)
        if dialog is None:
            last_error = RuntimeError("Open dialog did not appear")
            continue
        try:
            _paste_into_dialog(dialog, str(path))
            _click_dialog_button(dialog, 1)
        except Exception as error:
            last_error = error
        deadline = time.monotonic() + 4
        while time.monotonic() < deadline:
            if editor_with_text(main, expected) is not None:
                return app, main
            time.sleep(0.15)
        last_error = RuntimeError(f"Open did not activate content from {path}")
    raise RuntimeError(str(last_error))


def paste_into_current_editor(main, text: str, select_all: bool = True) -> str:
    _focus_main(main)
    editor = current_editor(main)
    editor.set_focus()
    if select_all:
        editor.type_keys("^a")
    _set_clipboard(text)
    editor.type_keys("^v")
    time.sleep(0.3)
    return editor.window_text()


def _save_as(main, path: Path, expected: str | None = None) -> None:
    path = path.resolve()
    last_error = None
    for attempt in range(3):
        _focus_main(main)
        editor = current_editor(main)
        editor.set_focus()
        editor.type_keys("^s")
        dialog = _find_dialog(title=SAVE_AS_TITLE, require_filename=True)
        if dialog is None:
            if _wait_for_path(path, timeout=1):
                break
            last_error = RuntimeError("Ctrl+S did not expose a Save As dialog")
            continue
        try:
            _paste_into_dialog(dialog, str(path))
            _click_dialog_button(dialog, 1)
        except Exception as error:
            last_error = error
        if _wait_for_path(path, timeout=8):
            if expected is None or _normalized(path.read_text(encoding="utf-8-sig")) == _normalized(expected):
                return
        last_error = RuntimeError(f"Save As did not create the expected content at {path}")
    raise RuntimeError(str(last_error))


def _verify_disk_and_editor(main, path: Path, text: str) -> None:
    if not path.is_file():
        raise RuntimeError(f"Source file was not created: {path}")
    actual = path.read_text(encoding="utf-8-sig")
    if _normalized(actual) != _normalized(text):
        raise RuntimeError("Saved file content differs from the requested source")
    if editor_with_text(main, text) is None:
        raise RuntimeError("No active editor tab matches the requested source")


def write_file(path: Path, text: str, overwrite: bool) -> dict:
    path = path.resolve()
    existed = path.is_file()
    if existed and not overwrite:
        raise RuntimeError(f"Refusing to replace existing file without --overwrite: {path}")

    if existed:
        _, main = open_file(path)
        paste_into_current_editor(main, text, select_all=True)
        editor = current_editor(main)
        editor.set_focus()
        editor.type_keys("^s")
        deadline = time.monotonic() + 5
        while time.monotonic() < deadline:
            if _normalized(path.read_text(encoding="utf-8-sig")) == _normalized(text):
                break
            time.sleep(0.2)
        source_mode = "existing"
    else:
        _, main = connect()
        _focus_main(main)
        main.type_keys("^n")
        deadline = time.monotonic() + 5
        while time.monotonic() < deadline and not _editors(main):
            time.sleep(0.15)
        pasted = paste_into_current_editor(main, text, select_all=True)
        if _normalized(pasted) != _normalized(text):
            raise RuntimeError("The editor content differs from the pasted source")
        _save_as(main, path, expected=text)
        source_mode = "new"

    _verify_disk_and_editor(main, path, text)
    return {
        "ok": True,
        "mode": "ui",
        "source_mode": source_mode,
        "path": str(path),
        "window_title": main.window_text(),
        "handle": main.handle,
    }


def restore_active_editor(path: Path, text: str) -> dict:
    """Repair a mismatched active editor only when its title names the target file."""
    path = path.resolve()
    _, main = connect()
    if path.name.lower() not in main.window_text().lower():
        raise RuntimeError(f"Active Dev-C++ title does not identify {path.name}")
    paste_into_current_editor(main, text, select_all=True)
    editor = current_editor(main)
    editor.set_focus()
    editor.type_keys("^s")
    deadline = time.monotonic() + 5
    while time.monotonic() < deadline:
        if path.is_file() and _normalized(path.read_text(encoding="utf-8-sig")) == _normalized(text):
            break
        time.sleep(0.2)
    _verify_disk_and_editor(main, path, text)
    return {"ok": True, "restored": True, "path": str(path)}


def close_saved(path: Path) -> dict:
    path = path.resolve()
    expected = path.read_text(encoding="utf-8-sig")
    _, main = connect()
    editor = editor_with_text(main, expected)
    if editor is None:
        return {"ok": True, "already_closed_or_not_active": True, "path": str(path)}
    editor.set_focus()
    editor.type_keys("^w")
    time.sleep(0.6)
    if _visible_dialogs(title=SAVE_AS_TITLE):
        raise RuntimeError("Closing the tab opened Save As; the source was not safely saved")
    return {"ok": editor_with_text(main, expected) is None, "path": str(path)}


def compile_run(path: Path) -> dict:
    path = path.resolve()
    expected = path.read_text(encoding="utf-8-sig")
    _, main = open_file(path)
    editor = editor_with_text(main, expected)
    if editor is None:
        raise RuntimeError("Active editor content does not match the source")
    _focus_main(main)
    editor.set_focus()
    editor.type_keys("^s")
    executable = path.with_suffix(".exe")
    started = time.time()
    for _ in range(3):
        editor = editor_with_text(main, expected)
        if editor is None:
            raise RuntimeError("Editor content changed before F11")
        editor.set_focus()
        editor.type_keys("{F11}")
        deadline = time.monotonic() + 8
        while time.monotonic() < deadline:
            fresh = executable.is_file() and executable.stat().st_mtime >= started - 2
            if "[Executing]" in main.window_text() or fresh:
                return {
                    "ok": True,
                    "path": str(path),
                    "executable": str(executable),
                    "executable_exists": executable.is_file(),
                    "window_title": main.window_text(),
                }
            time.sleep(0.2)
    return {
        "ok": False,
        "path": str(path),
        "executable": str(executable),
        "executable_exists": executable.is_file(),
        "window_title": main.window_text(),
    }


def status() -> dict:
    _, main = connect()
    editors = [
        {"handle": editor.handle, "text_length": len(editor.window_text())}
        for editor in main.descendants(class_name=EDITOR_CLASS)
    ]
    return {
        "ok": True,
        "process_id": _pid(main),
        "handle": main.handle,
        "window_title": main.window_text(),
        "minimized": main.is_minimized(),
        "visible": main.is_visible(),
        "editors": editors,
    }


def parser() -> argparse.ArgumentParser:
    root = argparse.ArgumentParser(description=__doc__)
    sub = root.add_subparsers(dest="command", required=True)
    sub.add_parser("status")
    sub.add_parser("focus")
    for name in ("open", "close"):
        command = sub.add_parser(name)
        command.add_argument("--path", required=True, type=Path)
    write_parser = sub.add_parser("write")
    write_parser.add_argument("--path", required=True, type=Path)
    source = write_parser.add_mutually_exclusive_group(required=True)
    source.add_argument("--text-file", type=Path)
    source.add_argument("--text")
    write_parser.add_argument("--overwrite", action="store_true")
    compile_parser = sub.add_parser("compile-run")
    compile_parser.add_argument("--path", required=True, type=Path)
    return root


def main() -> int:
    args = parser().parse_args()
    try:
        if args.command == "status":
            result = status()
        elif args.command == "focus":
            _, window = connect()
            _focus_main(window)
            result = {"ok": True, "window_title": window.window_text(), "handle": window.handle}
        elif args.command == "open":
            _, window = open_file(args.path)
            result = {"ok": True, "path": str(args.path.resolve()), "window_title": window.window_text()}
        elif args.command == "close":
            result = close_saved(args.path)
        elif args.command == "write":
            text = args.text_file.read_text(encoding="utf-8") if args.text_file else args.text
            result = write_file(args.path, text, args.overwrite)
        elif args.command == "compile-run":
            result = compile_run(args.path)
        else:
            raise AssertionError(args.command)
    except Exception as error:
        result = {"ok": False, "error_type": type(error).__name__, "error": str(error)}
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 1
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result.get("ok") else 1


if __name__ == "__main__":
    raise SystemExit(main())
