#!/usr/bin/env python3
"""Open a source in Dev-C++, verify editor contents, press F11 with retries, and enter input."""

from __future__ import annotations

import argparse
import ctypes
import json
import sys
import time
from pathlib import Path

import psutil
import win32gui
import win32process
from pywinauto.application import Application


SKILLS_ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(SKILLS_ROOT / "devcpp-control" / "scripts"))
import devcpp_control as dc


def _normalized(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")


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


def terminal_windows() -> list[int]:
    names = {
        process.pid: (process.info.get("name") or "").lower()
        for process in psutil.process_iter(["pid", "name"])
    }
    rows: list[int] = []

    def collect(hwnd: int, _) -> None:
        if not win32gui.IsWindowVisible(hwnd):
            return
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        if names.get(pid) == "windowsterminal.exe" and win32gui.GetWindowText(hwnd).lower().endswith(".exe"):
            rows.append(hwnd)

    win32gui.EnumWindows(collect, None)
    return rows


def wait_for_terminal(previous: set[int], timeout: float = 12.0) -> int | None:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        rows = [hwnd for hwnd in terminal_windows() if hwnd not in previous]
        if rows:
            return rows[-1]
        time.sleep(0.15)
    return None


def compiler_message(main) -> str:
    try:
        messages = [
            memo.window_text().strip()
            for memo in main.descendants(class_name="TMemo")
            if memo.is_visible() and memo.window_text().strip()
        ]
        return max(messages, key=len)[:1200] if messages else ""
    except Exception:
        return ""


def run(source: Path, input_keys: str | None, keep_open: bool) -> dict:
    source = source.resolve()
    if not source.is_file():
        raise FileNotFoundError(source)
    expected = source.read_text(encoding="utf-8-sig")

    existing = terminal_windows()
    if existing:
        raise RuntimeError(
            f"A console is already open ({existing}); run capture_devcpp_screenshot.py close-console first"
        )

    try:
        _, main = dc.open_file(source)
    except Exception as open_error:
        _, candidate = dc.connect()
        if source.name.lower() not in candidate.window_text().lower():
            raise open_error
        dc.restore_active_editor(source, expected)
        _, main = dc.open_file(source)
    editor = dc.editor_with_text(main, expected)
    if editor is None:
        raise RuntimeError("stage=open: no active editor tab matches the source on disk")

    executable = source.with_suffix(".exe")
    started = time.time()
    terminal_hwnd = None
    attempts = 0
    for attempts in range(1, 4):
        editor = dc.editor_with_text(main, expected)
        if editor is None:
            raise RuntimeError("stage=before-f11: editor content no longer matches the source")
        dc._focus_main(main)
        editor.set_focus()
        editor.type_keys("^{HOME}")
        editor.type_keys("{F11}")
        terminal_hwnd = wait_for_terminal(set(), timeout=10)
        if terminal_hwnd:
            break
        time.sleep(0.7)

    fresh_exe = executable.is_file() and executable.stat().st_mtime >= started - 2
    if terminal_hwnd is None:
        detail = compiler_message(main)
        return {
            "ok": False,
            "stage": "compile",
            "attempts": attempts,
            "message": detail or "F11 did not open a console and no fresh executable was observed",
            "fresh_executable": fresh_exe,
        }

    if input_keys:
        time.sleep(0.3)
        force_foreground(terminal_hwnd)
        terminal = Application(backend="win32").connect(handle=terminal_hwnd).window(handle=terminal_hwnd)
        terminal.type_keys(input_keys)
        time.sleep(0.5)

    return {
        "ok": True,
        "stage": "running",
        "source": str(source),
        "main_handle": main.handle,
        "terminal_handle": terminal_hwnd,
        "attempts": attempts,
        "fresh_executable": fresh_exe,
    }


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--source", required=True, type=Path)
    parser.add_argument("--input", dest="input_keys", help="pywinauto key sequence, e.g. 12{SPACE}5{ENTER}")
    parser.add_argument("--keep-open", action="store_true", help="accepted for script compatibility")
    args = parser.parse_args()
    try:
        result = run(args.source, args.input_keys, args.keep_open)
    except Exception as error:
        result = {
            "ok": False,
            "stage": "open-or-input",
            "error_type": type(error).__name__,
            "error": str(error),
        }
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result.get("ok") else 1


if __name__ == "__main__":
    raise SystemExit(main())
