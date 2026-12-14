---
name: szu-c-homework
description: Complete this Windows C programming homework workflow only after explicit invocation in a project configured by SZU_C_HOMEWORK_ROOT. Do not use outside that project.
---

# 深大C程序设计作业

## Project guard

Before reading assignments, browsing the LMS, inspecting the textbook, running Dev-C++, or modifying files, resolve the project root. Use the value of `SZU_C_HOMEWORK_ROOT` when it is set. If it is not set, use the current working directory only when it contains the configured textbook PDF and the `作业\code` folder.

If neither condition is met, stop immediately and tell the user that `$szu-c-homework` is project-scoped. Do not use this skill outside the configured project, even if the request sounds similar.

## Scope and boundary

Use this skill for the configured Shenzhen University C programming homework project.

Complete the assignment files, but do not submit them to the LMS. Reading assignment pages is allowed. Do not click the final submission button, upload files, save a draft, or otherwise change LMS state unless the user explicitly asks and confirms immediately before that action.

## Fixed conventions

- Default LMS homework page: `https://lms.szu.edu.cn/course/32878/homework#/?pageIndex=1`
- Course textbook: `<project-root>\C语言程序第5版.pdf`
- C sources and executables: `<project-root>\作业\code`
- Final Word files: `<project-root>\作业\work`
- Student identity: read the name and student ID from the current assignment context or manifest. Never hard-code identity data in this skill.
- Word filename: `第一次作业.docx`, `第二次作业.docx`, and so on
- One Word file per assignment, one independent program page per source/run item

## Required workflow

1. Read the complete assignment description and classify every item as a directly supplied question, a textbook example, or a textbook exercise.
2. Directly supplied questions are implemented as written. Textbook references must be located in the PDF and checked visually; do not infer a scanned problem from memory.
3. Create each C source in Dev-C++ through its editor. Source files contain only the C program: no assignment prompt copied into the file and no comments.
4. Run every program in Dev-C++ with representative input. Verify the executable exists and the program exits normally.
5. Capture exactly one image per independent program. The image must show the complete source and complete terminal result together. Keep the lower compiler pane outside the captured crop, scroll the editor to the top, and ensure the terminal does not cover source text.
6. Build one Word file per assignment. Start with the centered title `C程序设计作业`; below it, put the current assignment's name and student ID at the left margin. Continue with each heading, exact source, screenshot, and any required analysis.
7. Validate the Word by opening it through Word COM, exporting a PDF to `C:\CodexTmp`, rendering every page, and inspecting every page. Confirm the number of images equals the number of independent programs and there is no clipping or overlap.
8. Keep only the final submission files in `作业\work`. Remove obsolete duplicates only after the replacement has passed validation and only at exact paths.

## Important operational details

- On the LMS list, click the assignment title. Clicking `去交作业` opens the submission editor and risks changing submission state.
- The textbook PDF is scanned. Locate chapters through the table-of-contents pages, render the relevant PDF pages with Poppler, and inspect them visually. For this edition, printed page 1 is PDF page 25, so the usual offset is +24.
- Read [references/workflow-details.md](references/workflow-details.md) before executing the full workflow or when handling scanned pages, Dev-C++ windows, Word COM, or visual QA.
- Use the available `computer-use`, `documents`, `pdf`, `devcpp-control`, and `office-com-windows` skills when their specialized procedures apply.

## Helper scripts

- `scripts/build_homework_docx.py` builds the standardized A4 Word file from a JSON manifest.
- `scripts/run_devcpp.py` opens a source in Dev-C++, invokes F11 from the editor, and optionally enters terminal input.
- `scripts/capture_devcpp_screenshot.py` captures a readable full-screen crop, scrolls the editor to the top, positions the source and terminal windows, and creates one combined PNG. It also provides `close-console`.
- `scripts/validate_homework.py` checks source/exe presence, rejects C comments, verifies screenshots, and confirms the Word title, identity line, headings, page size, and image count.

Use the bundled Python runtime when the system interpreter lacks `python-docx` or Pillow. Load the workspace dependency runtime rather than guessing its path.
