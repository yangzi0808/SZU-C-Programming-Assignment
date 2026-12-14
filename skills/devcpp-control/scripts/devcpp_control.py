#!/usr/bin/env python3
"""UI-driven control for the installed Dev-C++ 5.11 application."""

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

DEVCPP = Path(
    os.environ.get("DEVCPP_EXE", r"C:\Program Files\Dev-Cpp\devcpp.exe")
)
MAIN_CLASS = "TMainForm"
EDITOR_CLASS = "TSynEdit"
SAVE_AS_TITLE = "Save As"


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
            {
                "handle": getattr(window, "handle", None),
                "title": window.window_text(),
                "pid": _pid(window),
            }
            for window in windows
        ]
        raise RuntimeError(f"Expected exactly one visible Dev-C++ main window, found {len(windows)}: {details}")
    handle = windows[0].handle
    return app, app.window(handle=handle)


def _set_clipboard(text: str) -> None:
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32clipboard.CF_UNICODETEXT, text)
    finally:
        win32clipboard.CloseClipboard()


def _editor(main):
    return main.child_window(class_name=EDITOR_CLASS)


def _focus_main(main) -> None:
    if main.is_minimized():
        main.restore()
    try:
        main.set_focus()
    except Exception:
        # Windows can reject SetForegroundWindow when the caller is not the
        # active process. A title-bar click establishes focus in that case.
        main.click_input(coords=(100, 10))
    if win32gui.GetForegroundWindow() != main.handle:
        main.click_input(coords=(100, 10))


def _normalized_text(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n")


def _wait_for_title(main, needle: str, timeout: float = 8.0) -> bool:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        try:
            if needle.lower() in main.window_text().lower():
                return True
        except Exception:
            pass
        time.sleep(0.2)
    return False


def _wait_for_path(path: Path, timeout: float = 8.0) -> bool:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if path.is_file():
            return True
        time.sleep(0.2)
    return False


def open_file(path: Path):
    path = path.resolve()
    if not path.is_file():
        raise FileNotFoundError(path)
    app, main = connect()
    try:
        if _normalized_text(_editor(main).window_text()).rstrip("\n") == _normalized_text(
            path.read_text(encoding="utf-8-sig")
        ).rstrip("\n"):
            return app, main
    except Exception:
        pass
    _focus_main(main)
    os.startfile(str(path))
    if not _wait_for_title(main, path.name, timeout=10):
        raise RuntimeError(f"Dev-C++ did not open {path.name}; current title: {main.window_text()}")
    return app, main


def paste_into_current_editor(main, text: str, select_all: bool = True) -> str:
    _focus_main(main)
    editor = _editor(main)
    editor.wait("visible enabled", timeout=5)
    editor.set_focus()
    if select_all:
        editor.type_keys("^a")
    _set_clipboard(text)
    editor.type_keys("^v")
    time.sleep(0.2)
    return editor.window_text()


def _save_as(main, path: Path) -> None:
    main.type_keys("^s")
    deadline = time.monotonic() + 6
    dialog = None
    while time.monotonic() < deadline:
        for window in Desktop(backend="win32").windows(visible_only=True):
            try:
                if window.window_text() == SAVE_AS_TITLE and window.class_name() == "#32770":
                    dialog = Application(backend="win32").connect(handle=window.handle).window(handle=window.handle)
                    break
            except Exception:
                continue
        if dialog is not None:
            break
        time.sleep(0.2)
    if dialog is None:
        raise RuntimeError("Ctrl+S did not open the Save As dialog")

    filename_edit = dialog.child_window(control_id=1148, class_name="Edit")
    filename_edit.set_edit_text(str(path))
    save_button = dialog.child_window(control_id=1, class_name="Button")
    save_button.set_focus()
    save_button.click_input()
    if not _wait_for_path(path, timeout=8):
        raise RuntimeError(f"Save As completed without creating {path}")


def save_to_path(main, path: Path, require_save_as: bool = False) -> None:
    path = path.resolve()
    if require_save_as or not path.exists():
        _save_as(main, path)
        return
    _focus_main(main)
    main.type_keys("^s")
    time.sleep(0.5)


def write_file(path: Path, text: str, overwrite: bool) -> dict:
    path = path.resolve()
    existed = path.is_file()
    if existed and not overwrite:
        raise RuntimeError(f"Refusing to replace existing file without --overwrite: {path}")

    if existed:
        app, main = open_file(path)
        paste_into_current_editor(main, text, select_all=True)
        save_to_path(main, path)
        source_mode = "existing"
    else:
        app, main = connect()
        _focus_main(main)
        main.type_keys("^n")
        if not _wait_for_title(main, "Untitled", timeout=4):
            raise RuntimeError(f"Ctrl+N did not create a new document; current title: {main.window_text()}")
        pasted = paste_into_current_editor(main, text, select_all=True)
        if not pasted.strip():
            raise RuntimeError("The Dev-C++ editor remained empty after paste")
        _save_as(main, path)
        source_mode = "new"

    if not _wait_for_path(path, timeout=3):
        raise RuntimeError(f"Source file was not created: {path}")
    actual = path.read_text(encoding="utf-8-sig")
    if _normalized_text(actual).rstrip("\n") != _normalized_text(text).rstrip("\n"):
        raise RuntimeError("Saved file content does not match the text pasted into Dev-C++")

    return {
        "ok": True,
        "mode": "ui",
        "source_mode": source_mode,
        "path": str(path),
        "window_title": main.window_text(),
        "handle": main.handle,
    }


def compile_run(path: Path) -> dict:
    path = path.resolve()
    app, main = open_file(path)
    _focus_main(main)
    main.type_keys("^s")
    time.sleep(0.4)

    executable = path.with_suffix(".exe")
    started = time.time()
    main.type_keys("{F11}")
    deadline = time.monotonic() + 20
    executed = False
    while time.monotonic() < deadline:
        title = main.window_text()
        fresh_exe = executable.is_file() and executable.stat().st_mtime >= started - 2
        if "[Executing]" in title or fresh_exe:
            executed = True
            break
        time.sleep(0.25)

    return {
        "ok": executed,
        "path": str(path),
        "executable": str(executable),
        "executable_exists": executable.is_file(),
        "window_title": main.window_text(),
    }


def status() -> dict:
    app, main = connect(launch_if_needed=True)
    editors = [
        {
            "handle": editor.handle,
            "text_length": len(editor.window_text()),
        }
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

    open_parser = sub.add_parser("open")
    open_parser.add_argument("--path", required=True, type=Path)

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
        elif args.command == "write":
            text = args.text_file.read_text(encoding="utf-8") if args.text_file else args.text
            result = write_file(args.path, text, args.overwrite)
        elif args.command == "compile-run":
            result = compile_run(args.path)
        else:
            raise AssertionError(args.command)
    except Exception as error:
        result = {
            "ok": False,
            "error_type": type(error).__name__,
            "error": str(error),
        }
        print(json.dumps(result, indent=2))
        return 1

    print(json.dumps(result, indent=2))
    return 0 if result.get("ok") else 1


if __name__ == "__main__":
    sys.exit(main())
