#!/usr/bin/env python3
"""Open a source in Dev-C++, press F11 from the editor, and optionally enter terminal input."""

from __future__ import annotations

import argparse
import ctypes
import json
import os
import time
from pathlib import Path

import psutil
import win32con
import win32gui
import win32process
from pywinauto import Desktop
from pywinauto.application import Application


DEVCPP = Path(
    os.environ.get("DEVCPP_EXE", r"C:\Program Files\Dev-Cpp\devcpp.exe")
)


def force_foreground(hwnd: int) -> None:
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    foreground = user32.GetForegroundWindow()
    current_thread = kernel32.GetCurrentThreadId()
    target_thread = user32.GetWindowThreadProcessId(hwnd, None)
    foreground_thread = user32.GetWindowThreadProcessId(foreground, None)

    for thread in (target_thread, foreground_thread):
        user32.AttachThreadInput(current_thread, thread, True)
    try:
        user32.SetForegroundWindow(hwnd)
        user32.BringWindowToTop(hwnd)
    finally:
        for thread in (target_thread, foreground_thread):
            user32.AttachThreadInput(current_thread, thread, False)


def process_names() -> dict[int, str]:
    return {process.pid: process.name().lower() for process in psutil.process_iter(["pid", "name"])}


def visible_windows(process: str) -> list[tuple[int, str, str]]:
    names = process_names()
    rows: list[tuple[int, str, str]] = []

    def collect(hwnd: int, _) -> None:
        if not win32gui.IsWindowVisible(hwnd):
            return
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        if names.get(pid) == process:
            rows.append((hwnd, win32gui.GetClassName(hwnd), win32gui.GetWindowText(hwnd)))

    win32gui.EnumWindows(collect, None)
    return rows


def devcpp_main() -> int:
    matches = [hwnd for hwnd, class_name, _ in visible_windows("devcpp.exe") if class_name == "TMainForm"]
    if len(matches) != 1:
        raise RuntimeError(f"Expected one visible Dev-C++ TMainForm window, found {matches}")
    return matches[0]


def terminal_windows() -> list[int]:
    return [
        hwnd
        for hwnd, _, title in visible_windows("windowsterminal.exe")
        if title.lower().endswith(".exe")
    ]


def find_open_dialog(timeout: float = 6.0):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        for window in Desktop(backend="win32").windows(visible_only=True):
            try:
                controls = window.children()
                if window.class_name() == "#32770" and any(
                    control.control_id() == 1148 and control.class_name() == "Edit"
                    for control in controls
                ):
                    return window
            except Exception:
                continue
        time.sleep(0.2)
    return None


def open_source(main_hwnd: int, source: Path) -> None:
    force_foreground(main_hwnd)
    app = Application(backend="win32").connect(handle=main_hwnd)
    main = app.window(handle=main_hwnd)

    if source.name.lower() in main.window_text().lower():
        return

    main.type_keys("^o")
    dialog = find_open_dialog()
    if dialog is None:
        raise RuntimeError("Ctrl+O did not expose an Open dialog with filename control 1148")

    dialog_app = Application(backend="win32").connect(handle=dialog.handle)
    dialog_window = dialog_app.window(handle=dialog.handle)
    filename = dialog_window.child_window(control_id=1148, class_name="Edit")
    filename.set_edit_text(str(source.resolve()))
    dialog_window.child_window(control_id=1, class_name="Button").click_input()

    deadline = time.monotonic() + 10
    while time.monotonic() < deadline:
        if source.name.lower() in win32gui.GetWindowText(main_hwnd).lower():
            return
        time.sleep(0.2)
    raise RuntimeError(f"Dev-C++ did not open {source}; title={win32gui.GetWindowText(main_hwnd)!r}")


def visible_editor(main_hwnd: int):
    app = Application(backend="win32").connect(handle=main_hwnd)
    main = app.window(handle=main_hwnd)
    editors = [
        editor
        for editor in main.descendants(class_name="TSynEdit")
        if editor.is_visible()
    ]
    if len(editors) != 1:
        raise RuntimeError(f"Expected one visible TSynEdit, found {len(editors)}")
    return editors[0]


def wait_for_terminal(previous: set[int], timeout: float = 20.0) -> int:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        new = [hwnd for hwnd in terminal_windows() if hwnd not in previous]
        if new:
            return new[-1]
        time.sleep(0.2)
    raise RuntimeError("No new Windows Terminal console appeared after F11")


def run(source: Path, input_keys: str | None) -> dict:
    source = source.resolve()
    if not source.is_file():
        raise FileNotFoundError(source)
    if not DEVCPP.is_file():
        raise FileNotFoundError(DEVCPP)
    if terminal_windows():
        raise RuntimeError("A console is already open; close it before starting another run")

    main_hwnd = devcpp_main()
    open_source(main_hwnd, source)
    force_foreground(main_hwnd)
    editor = visible_editor(main_hwnd)
    editor.set_focus()
    editor.type_keys("^{HOME}")
    editor.type_keys("{F11}")
    terminal_hwnd = wait_for_terminal(set())

    if input_keys:
        time.sleep(0.3)
        force_foreground(terminal_hwnd)
        terminal = Application(backend="win32").connect(handle=terminal_hwnd).window(handle=terminal_hwnd)
        terminal.type_keys(input_keys)
        time.sleep(0.5)

    return {
        "ok": True,
        "source": str(source),
        "main_handle": main_hwnd,
        "terminal_handle": terminal_hwnd,
        "window_title": win32gui.GetWindowText(main_hwnd),
    }


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--source", required=True, type=Path)
    parser.add_argument("--input", dest="input_keys", help="pywinauto key sequence, e.g. 3{SPACE}8{ENTER}")
    args = parser.parse_args()
    try:
        result = run(args.source, args.input_keys)
    except Exception as error:
        result = {"ok": False, "error_type": type(error).__name__, "error": str(error)}
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 1
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
