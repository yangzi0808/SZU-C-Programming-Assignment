---
name: szu-c-homework
description: Complete this Windows C programming homework workflow only after explicit invocation in a project configured by SZU_C_HOMEWORK_ROOT. Do not use outside that project.
---

# 深大C程序设计作业

## Project guard

Resolve the project root before any assignment work. Use `SZU_C_HOMEWORK_ROOT` when set. Otherwise accept the current working directory only when it contains the configured textbook PDF and `作业\code`.

If neither condition holds, stop. Do not read the LMS, inspect the textbook, run Dev-C++, or modify files outside the configured project.

## Scope and submission boundary

Complete local assignment files only. Reading the LMS is allowed. Never click final submission, upload a file, save a draft, or change LMS state unless the user separately and explicitly authorizes that action immediately beforehand.

Treat these states independently:

- **Local production state:** source, executable, screenshot, and Word file exist and validate.
- **LMS submission state:** submitted, unsubmitted, or draft; read it only as displayed.

When asked to finish “unfinished” assignments, default to assignments missing or incomplete locally. Do not use the LMS `未交` label to expand the scope. Before work, print a table with assignment number, LMS status, local Word, local source count, and planned action.

## Fixed conventions

- Default LMS homework page: `https://lms.szu.edu.cn/course/32878/homework#/?pageIndex=1`
- Textbook: `<project-root>\C语言程序第5版.pdf`
- Sources and executables: `<project-root>\作业\code`
- Final Word files: `<project-root>\作业\work`
- Identity data comes from the current manifest or user message. Never store real names or student IDs in the skill.
- Word filename: `第N次作业.docx`.
- One Word file per assignment; one independent program per page.

## Analysis policy

Write `分析：` only when the assignment text for that exact sub-item explicitly asks to analyze, explain a reason, compare, or justify a result. Do not extend a requirement from one sub-item to siblings.

For every item, record `analysis_required` as `true` or `false`. When true, also record:

- `analysis_basis`: the exact words and sub-item number from the assignment that require analysis;
- `analysis`: the concise answer.

When false, omit `analysis` entirely. Do not restate the program output as filler analysis. The builder rejects analysis text on false items; the validator checks both missing required analysis and extra unrequested analysis.

## Required workflow

1. Read the complete assignment and expand all ranges into a countable checklist. For each independent program record: item number, direct/textbook source, source title, short English name, `analysis_required`, test input, validation checks, and expected output.
2. Verify the expanded count. Do not drop sub-items or add study-only textbook examples that the assignment does not ask to compile.
3. Locate textbook items in the scanned PDF and inspect the actual pages. Use [references/textbook-fifth-edition-index.md](references/textbook-fifth-edition-index.md), then re-check the TOC if the PDF edition or numbering differs.
4. Create source through Dev-C++, with no comments and no copied question text. Verify disk content and the active editor text, not the window title.
5. Run each program, enter test data only after a new terminal exists, and verify the executable, output, and exit result.
6. Capture one image per independent program with `capture_devcpp_screenshot.py`. The script stacks real Dev-C++ and terminal captures vertically, checks source row coverage and terminal bottom margin, temporarily zooms out only as needed, and restores the editor zoom in `finally`.
7. Build Word from a manifest containing the complete checklist. The builder estimates every item, chooses readable source/image sizes, and fails with `LayoutOverflowError` instead of producing a split item.
8. Export all final Word files with `export_word_pages.py`, render the PDFs, inspect every page, and run the validator with the export report and `--run-checks`.
9. Sync the repository copy and installed skill copy. The repository `skills/...` directory is the authoritative upstream; after editing, compare hashes.

Read [references/workflow-details.md](references/workflow-details.md) for commands, manifest schema, Word export, and recovery rules.

## Important controls

- On the LMS list, click the assignment title. `去交作业` opens the submission editor.
- The scanned PDF has no useful extractable text. Render TOC and exercise pages with Poppler and inspect them visually.
- Dev-C++ window titles are unreliable. File bytes and `TSynEdit.window_text()` are the source of truth.
- Use `{SPACE}` in pywinauto key sequences for multiple scanf inputs.
- Close each saved program tab when a batch is finished to prevent tab accumulation. Never close unsaved tabs.
- Export Word to a flat ASCII directory outside the user profile. The batch exporter isolates Word, restores the MSOfficePLUS `LoadBehavior`, and only terminates Word processes created by the export.
- If a screenshot reports overflow or a bad bottom margin, do not ignore the error. Adjust source formatting without changing semantics, rerun, and recapture.

## Helper scripts

- `scripts/build_homework_docx.py`: validates analysis policy and builds a one-item-per-page Word; optionally writes a layout report.
- `scripts/run_devcpp.py`: content-verified open, F11 retries, staged errors, and optional console input.
- `scripts/capture_devcpp_screenshot.py`: verified vertical composite, adaptive temporary zoom, source/terminal boundary checks, and idempotent `close-console`.
- `scripts/export_word_pages.py`: isolated batch Word-to-PDF export with timeouts, add-in restoration, and page reports.
- `scripts/validate_homework.py`: bidirectional analysis check, source/exe freshness, screenshots, optional executable output checks, and actual Word page count.

Use the bundled runtime when the system Python lacks `python-docx` or Pillow. Use a Python with `pywinauto`, `pywin32`, `psutil`, and `numpy` for the Windows automation scripts.
