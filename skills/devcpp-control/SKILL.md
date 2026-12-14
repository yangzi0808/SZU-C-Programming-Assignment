---
name: devcpp-control
description: Control the installed Dev-C++ 5.11 Windows application through UI Automation for opening files, writing code, saving, compiling, and running programs.
---

# Dev-C++ Control

Use this skill when the user asks Codex to operate Dev-C++ itself, rather than merely editing a C/C++ file on disk.

Expected application:

- Executable: `%DEVCPP_EXE%`, or the common default `C:\Program Files\Dev-Cpp\devcpp.exe`
- Version: Dev-C++ 5.11
- Main window class: `TMainForm`
- Editor control class: `TSynEdit`
- Compiler: TDM-GCC 4.9.2 64-bit Release

## Preferred workflow

Use the bundled helper for repeatable UI actions:

```powershell
python scripts\devcpp_control.py status
python scripts\devcpp_control.py focus
python scripts\devcpp_control.py open --path "C:\path\program.c"
python scripts\devcpp_control.py write --path "C:\path\program.c" --text-file "C:\path\source.txt" --overwrite
python scripts\devcpp_control.py compile-run --path "C:\path\program.c"
```

The helper connects with `pywinauto`'s `win32` backend. Prefer that backend for this legacy 32-bit VCL application; its UI Automation provider can hang.

## Operating rules

- Read the target file before replacing it. Require a clear user request before adding `--overwrite`.
- Do not claim the UI action succeeded until the helper verifies the saved file and either an updated executable or the `[Executing]` window title.
- When compiling and running, derive the executable path by replacing the source suffix with `.exe`.
- If the helper cannot find exactly one visible `TMainForm` window, inspect running `devcpp.exe` processes and report the ambiguity instead of choosing blindly.
- For a one-off UI step not covered by the helper, use `pywinauto` with `backend="win32"` and operate on the returned window handle. Re-query controls after each state-changing action.
- Filesystem reads may be used to inspect source content and verify saved output. When the user specifically asks for Dev-C++ UI operation, paste into and save from the `TSynEdit` control rather than silently editing the file directly.

## Known GUI shortcuts

- New source file: `Ctrl+N`
- Save: `Ctrl+S`
- Compile and run: `F11`
- Save As dialog: `#32770`, filename edit control ID `1148`, Save button control ID `1`

Close transient console windows only after the requested run has completed. Do not terminate Dev-C++ when unsaved edits may exist.
