#!/usr/bin/env python3
"""Capture a complete Dev-C++ source-plus-console image or close the current console."""

from __future__ import annotations

import argparse
import ctypes
import json
import time
from pathlib import Path

import psutil
import win32con
import win32gui
import win32process
from PIL import ImageGrab
from pywinauto.application import Application


class RECT(ctypes.Structure):
    _fields_ = [
        ("left", ctypes.c_long),
        ("top", ctypes.c_long),
        ("right", ctypes.c_long),
        ("bottom", ctypes.c_long),
    ]


def enable_dpi_awareness() -> None:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        ctypes.windll.user32.SetProcessDPIAware()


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


def exactly_one(hwnds: list[int], label: str) -> int:
    if len(hwnds) != 1:
        raise RuntimeError(f"Expected one visible {label} window, found {hwnds}")
    return hwnds[0]


def main_window() -> int:
    return exactly_one(
        [hwnd for hwnd, class_name, _ in visible_windows("devcpp.exe") if class_name == "TMainForm"],
        "Dev-C++",
    )


def terminal_window() -> int:
    return exactly_one(
        [
            hwnd
            for hwnd, _, title in visible_windows("windowsterminal.exe")
            if title.lower().endswith(".exe")
        ],
        "Windows Terminal console",
    )


def work_area() -> tuple[int, int, int, int]:
    rect = RECT()
    if not ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0):
        raise RuntimeError("Could not read the desktop work area")
    return rect.left, rect.top, rect.right, rect.bottom


def system_scale() -> float:
    user32 = ctypes.windll.user32
    try:
        dpi = int(user32.GetDpiForSystem())
    except Exception:
        device_context = user32.GetDC(0)
        try:
            dpi = int(ctypes.windll.gdi32.GetDeviceCaps(device_context, 88))
        finally:
            user32.ReleaseDC(0, device_context)
    return max(1.0, dpi / 96.0)


def capture(
    output: Path,
    close_compiler_pane: bool,
    scroll_top: bool,
    terminal_x_ratio: float,
    terminal_y_ratio: float,
    width_override: int,
    height_override: int,
) -> dict:
    enable_dpi_awareness()
    main = main_window()
    terminal = terminal_window()
    left, top, right, bottom = work_area()
    scale = system_scale()
    physical_width = right - left
    physical_height = bottom - top
    width = width_override or int(physical_width / scale)
    height = height_override or int(physical_height / scale)

    force_foreground(main)
    win32gui.ShowWindow(main, win32con.SW_RESTORE)
    win32gui.SetWindowPos(
        main,
        win32con.HWND_TOPMOST,
        left,
        top,
        physical_width,
        physical_height,
        win32con.SWP_SHOWWINDOW,
    )
    time.sleep(0.3)

    app = Application(backend="win32").connect(handle=main)
    window = app.window(handle=main)
    if close_compiler_pane:
        # Dev-C++ 5.11's docked output panel exposes its Close tab as a paint target,
        # not as a stable semantic control. These fractions match the full work area.
        window.click_input(coords=(int(width * 0.418), int(height * 0.704)))
        time.sleep(0.5)

    editors = [
        editor
        for editor in window.descendants(class_name="TSynEdit")
        if editor.is_visible()
    ]
    if len(editors) != 1:
        raise RuntimeError(f"Expected one visible TSynEdit, found {len(editors)}")
    if scroll_top:
        editors[0].set_focus()
        editors[0].type_keys("^{HOME}")
        time.sleep(0.2)

    terminal_x = left + int(width * terminal_x_ratio)
    terminal_y = top + int(height * terminal_y_ratio)
    win32gui.SetWindowPos(
        terminal,
        win32con.HWND_TOPMOST,
        terminal_x,
        terminal_y,
        0,
        0,
        win32con.SWP_SHOWWINDOW | win32con.SWP_NOSIZE,
    )
    time.sleep(0.6)

    output = output.resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    ImageGrab.grab(
        bbox=(left, top, left + width, top + height),
        all_screens=True,
    ).save(output)

    win32gui.SetWindowPos(
        main,
        win32con.HWND_NOTOPMOST,
        0,
        0,
        0,
        0,
        win32con.SWP_NOMOVE | win32con.SWP_NOSIZE | win32con.SWP_NOACTIVATE,
    )
    win32gui.SetWindowPos(
        terminal,
        win32con.HWND_NOTOPMOST,
        0,
        0,
        0,
        0,
        win32con.SWP_NOMOVE | win32con.SWP_NOSIZE | win32con.SWP_NOACTIVATE,
    )
    return {
        "ok": True,
        "output": str(output),
        "main_handle": main,
        "terminal_handle": terminal,
        "width": width,
        "height": height,
    }


def close_console() -> dict:
    terminal = terminal_window()
    force_foreground(terminal)
    Application(backend="win32").connect(handle=terminal).window(handle=terminal).type_keys("{ENTER}")
    time.sleep(0.6)
    return {"ok": not bool(win32gui.IsWindow(terminal)), "terminal_handle": terminal}


def main() -> int:
    parser = argparse.ArgumentParser()
    subparsers = parser.add_subparsers(dest="command", required=True)

    capture_parser = subparsers.add_parser("capture")
    capture_parser.add_argument("--output", required=True, type=Path)
    capture_parser.add_argument("--close-compiler-pane", action="store_true")
    capture_parser.add_argument("--no-scroll-top", action="store_true")
    capture_parser.add_argument("--terminal-x-ratio", type=float, default=0.422)
    capture_parser.add_argument("--terminal-y-ratio", type=float, default=0.628)
    capture_parser.add_argument("--width", type=int, default=0)
    capture_parser.add_argument("--height", type=int, default=0)

    subparsers.add_parser("close-console")
    args = parser.parse_args()

    try:
        if args.command == "capture":
            result = capture(
                args.output,
                close_compiler_pane=args.close_compiler_pane,
                scroll_top=not args.no_scroll_top,
                terminal_x_ratio=args.terminal_x_ratio,
                terminal_y_ratio=args.terminal_y_ratio,
                width_override=args.width,
                height_override=args.height,
            )
        else:
            result = close_console()
    except Exception as error:
        result = {"ok": False, "error_type": type(error).__name__, "error": str(error)}
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 1

    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result.get("ok") else 1


if __name__ == "__main__":
    raise SystemExit(main())
