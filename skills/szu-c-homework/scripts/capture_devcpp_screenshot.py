#!/usr/bin/env python3
"""Capture complete Dev-C++ source and console as one verified composite PNG."""

from __future__ import annotations

import argparse
import ctypes
import json
import os
import statistics
import sys
import time
from pathlib import Path

import numpy as np
import psutil
import win32api
import win32con
import win32gui
import win32process
from PIL import Image, ImageGrab
from pywinauto import mouse
from pywinauto.application import Application


SKILLS_ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(SKILLS_ROOT / "devcpp-control" / "scripts"))
import devcpp_control as dc


class CaptureLayoutError(RuntimeError):
    pass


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


def work_area() -> tuple[int, int, int, int]:
    class RECT(ctypes.Structure):
        _fields_ = [
            ("left", ctypes.c_long),
            ("top", ctypes.c_long),
            ("right", ctypes.c_long),
            ("bottom", ctypes.c_long),
        ]

    rect = RECT()
    if not ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0):
        raise RuntimeError("Could not read the desktop work area")
    return rect.left, rect.top, rect.right, rect.bottom


def system_scale() -> float:
    try:
        dpi = int(ctypes.windll.user32.GetDpiForSystem())
    except Exception:
        device_context = ctypes.windll.user32.GetDC(0)
        try:
            dpi = int(ctypes.windll.gdi32.GetDeviceCaps(device_context, 88))
        finally:
            ctypes.windll.user32.ReleaseDC(0, device_context)
    return max(1.0, dpi / 96.0)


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


def one_terminal() -> int:
    rows = terminal_windows()
    if len(rows) != 1:
        raise CaptureLayoutError(f"Expected one visible console, found {rows}")
    return rows[0]


def read_configured_font_size(default: float = 13.0) -> float:
    path = Path(os.environ.get("APPDATA", "")) / "Dev-Cpp" / "devcpp.ini"
    if not path.is_file():
        return default
    in_section = False
    try:
        for raw in path.read_text(encoding="mbcs", errors="replace").splitlines():
            line = raw.strip()
            if line.startswith("[") and line.endswith("]"):
                in_section = line.lower() == "[editor.font]"
                continue
            if in_section and line.lower().startswith("size="):
                return float(line.split("=", 1)[1])
    except Exception:
        pass
    return default


def zoom_editor(main_hwnd: int, notches: int) -> None:
    if not notches:
        return
    force_foreground(main_hwnd)
    left, top, right, bottom = win32gui.GetWindowRect(main_hwnd)
    point = (left + min(650, max(350, right - left - 300)), top + 430)
    win32api.keybd_event(win32con.VK_CONTROL, 0, 0, 0)
    try:
        # Dev-C++/SynEdit mouse wheel: negative zooms out, positive zooms in.
        direction = -1 if notches > 0 else 1
        for _ in range(abs(notches)):
            mouse.scroll(coords=point, wheel_dist=direction)
            time.sleep(0.08)
    finally:
        win32api.keybd_event(win32con.VK_CONTROL, 0, win32con.KEYEVENTF_KEYUP, 0)
    time.sleep(0.35)


def nonblack_bounds(image: Image.Image) -> tuple[int, int, int, int]:
    rgb = np.asarray(image.convert("RGB"), dtype=np.int16)
    mask = rgb.sum(axis=2) > 30
    columns = np.where(mask.sum(axis=0) > 10)[0]
    rows = np.where(mask.sum(axis=1) > 10)[0]
    if len(columns) == 0 or len(rows) == 0:
        raise CaptureLayoutError("Dev-C++ screen capture is completely dark")
    return int(columns[0]), int(rows[0]), int(columns[-1]) + 1, int(rows[-1]) + 1


def text_row_groups(
    image: Image.Image,
    x1: int,
    x2: int,
    y1: int,
    y2: int,
    mode: str,
    merge_gap: int = 2,
) -> list[tuple[int, int]]:
    rgb = np.asarray(image.convert("RGB"), dtype=np.int16)[y1:y2, x1:x2]
    if mode == "light":
        mask = rgb.max(axis=2) > 165
        counts = mask.sum(axis=1)
        rows = np.where(counts > 8)[0] + y1
    else:
        mask = rgb.min(axis=2) < 185
        counts = mask.sum(axis=1)
        rows = np.where(counts > 4)[0] + y1
    if len(rows) == 0:
        return []
    groups = []
    start = previous = int(rows[0])
    for row in rows[1:]:
        row = int(row)
        if row > previous + merge_gap:
            groups.append((start, previous))
            start = row
        previous = row
    groups.append((start, previous))
    return groups


def close_compiler_pane_if_possible(main) -> None:
    rect = main.rectangle()
    height = rect.bottom - rect.top
    if height < 900:
        return
    try:
        force_foreground(main.handle)
        main.click_input(coords=(714, min(718, height - 20)))
        time.sleep(0.45)
    except Exception:
        pass


def capture_source(
    main_hwnd: int,
    line_count: int,
    nonblank_count: int,
    first_nonblank_index: int,
    min_font: float,
    zoom_state: dict,
    expected_source: str,
) -> tuple[Image.Image, dict]:
    left, top, right, bottom = work_area()
    physical_width = right - left
    physical_height = bottom - top
    scale = system_scale()
    base_font = read_configured_font_size()
    pixels_per_point = 1.54 * scale
    usable_height = physical_height - 255
    needed = int(usable_height / max(1, line_count * pixels_per_point))
    target_font = float(min(base_font, max(min_font, needed)))
    total_zoom = max(0, int(round(base_font - target_font)))

    _, wrapper = dc.connect()
    main = wrapper
    close_compiler_pane_if_possible(main)
    zoom_editor(main_hwnd, total_zoom)
    zoom_state["total"] = total_zoom

    source_image = None
    groups: list[tuple[int, int]] = []
    for extra_zoom in range(0, 6):
        if extra_zoom:
            zoom_editor(main_hwnd, 1)
            total_zoom += 1
            zoom_state["total"] = total_zoom
        win32gui.SetWindowPos(
            main_hwnd,
            win32con.HWND_TOPMOST,
            left,
            top,
            physical_width,
            physical_height,
            win32con.SWP_SHOWWINDOW,
        )
        time.sleep(0.35)
        if extra_zoom == 0:
            try:
                force_foreground(main_hwnd)
                full_window = Application(backend="win32").connect(handle=main_hwnd).window(handle=main_hwnd)
                full_window.click_input(coords=(695, int(physical_height * 0.802)))
                time.sleep(0.45)
            except Exception:
                pass
        editor = dc.editor_with_text(main, expected_source)
        if editor is None:
            raise CaptureLayoutError("active source text changed during capture")
        editor.set_focus()
        editor.type_keys("^{HOME}")
        time.sleep(0.3)
        screen = ImageGrab.grab(bbox=(left, top, right, bottom), all_screens=True).convert("RGB")
        screen = screen.crop(nonblack_bounds(screen))
        width, height = screen.size
        current_font = base_font - total_zoom
        merge_gap = max(1, min(6, int(round(current_font * 0.38))))
        groups = text_row_groups(
            screen,
            330,
            max(360, width - 120),
            225,
            max(240, height - 55),
            "dark",
            merge_gap=merge_gap,
        )
        code_groups: list[tuple[int, int]] = []
        for group in groups:
            if code_groups and group[0] - code_groups[-1][1] > 180:
                break
            code_groups.append(group)
        groups = code_groups
        fits_geometrically = False
        expected_last_row = None
        if groups:
            starts = [group[0] for group in groups]
            gaps = [
                starts[index] - starts[index - 1]
                for index in range(1, len(starts))
                if 10 <= starts[index] - starts[index - 1] <= 80
            ]
            if gaps:
                spacing = statistics.median(gaps)
                expected_last_row = starts[0] + (line_count - 1 - first_nonblank_index) * spacing
                fits_geometrically = expected_last_row <= height - 45
        if groups:
            logical_width = int(physical_width / scale)
            crop_width = min(width, int(logical_width * 0.995))
            crop_bottom = min(
                height,
                max(groups[-1][1] + 60, int((expected_last_row or groups[-1][1]) + 60)),
            )
            source_image = screen.crop((0, 0, crop_width, crop_bottom))
            groups = text_row_groups(
                source_image,
                330,
                max(360, source_image.width - 120),
                225,
                max(240, source_image.height - 45),
                "dark",
                merge_gap=merge_gap,
            )
        else:
            source_image = screen
        if len(groups) >= nonblank_count and fits_geometrically:
            break
    else:
        raise CaptureLayoutError(
            f"source still overflows after {total_zoom} zoom-out steps: "
            f"detected {len(groups)} text groups for {nonblank_count} nonblank lines"
        )

    final_font = max(1.0, base_font - total_zoom)
    if final_font < min_font - 0.01:
        raise CaptureLayoutError(
            f"source needs font {final_font:.1f} pt, below readable minimum {min_font:.1f} pt"
        )
    if not groups:
        raise CaptureLayoutError("no source text rows were detected")
    if groups[-1][1] >= source_image.height - 44:
        raise CaptureLayoutError("last source line touches the bottom UI boundary")

    return source_image, {
        "base_font_pt": base_font,
        "final_font_pt": round(final_font, 2),
        "zoom_out_steps": total_zoom,
        "source_image_size": [source_image.width, source_image.height],
        "source_text_groups": len(groups),
        "expected_nonblank_lines": nonblank_count,
        "last_source_text_row": groups[-1][1],
        "estimated_last_source_row": round(expected_last_row or groups[-1][1], 1),
    }


def capture_terminal(terminal_hwnd: int) -> tuple[Image.Image, dict]:
    rect = win32gui.GetWindowRect(terminal_hwnd)
    width = rect[2] - rect[0]
    height = rect[3] - rect[1]
    win32gui.SetWindowPos(
        terminal_hwnd,
        win32con.HWND_TOPMOST,
        0,
        0,
        width,
        height,
        win32con.SWP_SHOWWINDOW,
    )
    time.sleep(0.45)
    image = ImageGrab.grab(bbox=(0, 0, width, height), all_screens=True).convert("RGB")
    groups = text_row_groups(image, 12, max(20, width - 45), 48, max(55, height - 10), "light")
    if not groups:
        raise CaptureLayoutError("terminal capture contains no visible text")
    if groups[-1][1] >= height - 10:
        raise CaptureLayoutError(
            f"terminal text reaches bottom edge (last row {groups[-1][1]}, height {height})"
        )
    return image, {
        "terminal_image_size": [width, height],
        "terminal_text_groups": len(groups),
        "last_terminal_text_row": groups[-1][1],
        "bottom_margin_px": height - 1 - groups[-1][1],
    }


def capture(output: Path, min_font: float, source: Path, compose: str) -> dict:
    enable_dpi_awareness()
    source = source.resolve()
    expected_source = source.read_text(encoding="utf-8-sig")
    _, active_main = dc.open_file(source)
    main_hwnd = active_main.handle
    terminal_hwnd = one_terminal()
    original_main = win32gui.GetWindowRect(main_hwnd)
    original_terminal = win32gui.GetWindowRect(terminal_hwnd)
    zoom_state = {"total": 0}
    main_restored = False
    result = None

    try:
        _, main = dc.connect()
        editor = dc.editor_with_text(main, expected_source)
        if editor is None:
            raise CaptureLayoutError(f"No active editor tab matches {source}")
        source_text = editor.window_text().replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")
        source_lines = source_text.split("\n")
        nonblank_count = sum(bool(line.strip()) for line in source_lines)
        first_nonblank_index = next(
            (index for index, line in enumerate(source_lines) if line.strip()),
            0,
        )
        win32gui.ShowWindow(terminal_hwnd, win32con.SW_HIDE)
        time.sleep(0.25)

        source_image, source_report = capture_source(
            main_hwnd,
            len(source_lines),
            nonblank_count,
            first_nonblank_index,
            min_font,
            zoom_state,
            expected_source,
        )

        win32gui.ShowWindow(terminal_hwnd, win32con.SW_SHOW)
        time.sleep(0.3)
        terminal_image, terminal_report = capture_terminal(terminal_hwnd)

        padding = 18
        gap = 16
        vertical_height_cm = 16.4 * (
            (source_image.height + terminal_image.height + gap + padding * 2)
            / max(source_image.width, terminal_image.width)
        )
        estimated_code_height_cm = len(source_lines) * 9.5 * 1.12 * 2.54 / 72
        arrangement = compose
        if compose == "auto":
            arrangement = (
                "vertical"
                if estimated_code_height_cm + vertical_height_cm <= 24.5
                else "horizontal"
            )

        if arrangement == "vertical":
            canvas_width = max(source_image.width, terminal_image.width) + padding * 2
            canvas_height = source_image.height + terminal_image.height + gap + padding * 2
            canvas = Image.new("RGB", (canvas_width, canvas_height), "white")
            canvas.paste(source_image, ((canvas_width - source_image.width) // 2, padding))
            terminal_y = padding + source_image.height + gap
            canvas.paste(terminal_image, ((canvas_width - terminal_image.width) // 2, terminal_y))
            mode = "composite-vertical"
        else:
            canvas_width = source_image.width + terminal_image.width + gap + padding * 2
            canvas_height = max(source_image.height, terminal_image.height) + padding * 2
            canvas = Image.new("RGB", (canvas_width, canvas_height), "white")
            canvas.paste(source_image, (padding, padding))
            canvas.paste(
                terminal_image,
                (padding + source_image.width + gap, padding),
            )
            mode = "composite-horizontal"

        output = output.resolve()
        output.parent.mkdir(parents=True, exist_ok=True)
        canvas.save(output)
        result = {
            "ok": True,
            "mode": mode,
            "output": str(output),
            "output_size": [canvas.width, canvas.height],
            "main_handle": main_hwnd,
            "terminal_handle": terminal_hwnd,
            **source_report,
            **terminal_report,
        }
    finally:
        total_zoom = int(zoom_state["total"])
        if total_zoom:
            try:
                zoom_editor(main_hwnd, -total_zoom)
                main_restored = True
            except Exception:
                main_restored = False
        try:
            win32gui.ShowWindow(terminal_hwnd, win32con.SW_SHOW)
            win32gui.SetWindowPos(
                terminal_hwnd,
                win32con.HWND_NOTOPMOST,
                original_terminal[0],
                original_terminal[1],
                original_terminal[2] - original_terminal[0],
                original_terminal[3] - original_terminal[1],
                win32con.SWP_SHOWWINDOW,
            )
        except Exception:
            pass
        try:
            win32gui.SetWindowPos(
                main_hwnd,
                win32con.HWND_NOTOPMOST,
                original_main[0],
                original_main[1],
                original_main[2] - original_main[0],
                original_main[3] - original_main[1],
                win32con.SWP_SHOWWINDOW,
            )
        except Exception:
            pass
    if result is not None and zoom_state["total"]:
        result["editor_font_restored"] = main_restored
    return result


def close_console(timeout: float = 6.0) -> dict:
    enable_dpi_awareness()
    rows = terminal_windows()
    if not rows:
        return {"ok": True, "already_closed": True}
    if len(rows) != 1:
        raise CaptureLayoutError(f"Expected at most one console, found {rows}")
    hwnd = rows[0]
    for attempt in range(1, 5):
        try:
            force_foreground(hwnd)
            Application(backend="win32").connect(handle=hwnd).window(handle=hwnd).type_keys("{ENTER}")
        except Exception:
            pass
        deadline = time.monotonic() + timeout / 4
        while time.monotonic() < deadline:
            if not win32gui.IsWindow(hwnd):
                return {"ok": True, "terminal_handle": hwnd, "attempts": attempt}
            time.sleep(0.2)
    return {"ok": False, "terminal_handle": hwnd, "error": "console remained open after 4 close attempts"}


def main() -> int:
    parser = argparse.ArgumentParser()
    subparsers = parser.add_subparsers(dest="command", required=True)
    capture_parser = subparsers.add_parser("capture")
    capture_parser.add_argument("--output", required=True, type=Path)
    capture_parser.add_argument("--source", required=True, type=Path)
    capture_parser.add_argument("--min-font", type=float, default=8.0)
    capture_parser.add_argument(
        "--compose",
        choices=["auto", "vertical", "horizontal"],
        default="auto",
    )
    subparsers.add_parser("close-console")
    args = parser.parse_args()
    try:
        result = (
            capture(args.output, args.min_font, args.source, args.compose)
            if args.command == "capture"
            else close_console()
        )
    except Exception as error:
        result = {
            "ok": False,
            "error_type": type(error).__name__,
            "error": str(error),
        }
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result.get("ok") else 1


if __name__ == "__main__":
    raise SystemExit(main())
