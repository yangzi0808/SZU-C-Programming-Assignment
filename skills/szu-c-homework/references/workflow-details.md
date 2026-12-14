# Detailed assignment workflow

## 1. Build the assignment checklist first

Read the complete LMS description. Click the assignment title, not `去交作业`.

Expand every range and list into independent programs. Examples:

- `5.3–5.6` expands to four items.
- `5.8–5.12` expands to five items.
- `5.16–5.17` expands to two items.

For each program record:

| Field | Meaning |
| --- | --- |
| `number` | Assignment number, including sub-number |
| `origin` | LMS direct question, textbook example, or textbook exercise |
| `heading` | Text used in Word |
| `short_name` | Stable English name for source, exe, and screenshot |
| `analysis_required` | Boolean; true only for the exact sub-item that asks for analysis/reason/comparison |
| `analysis_basis` | Exact assignment wording and sub-item when analysis is required |
| `stdin` | Plain text sent to the executable during verification |
| `stdout_contains` | Required output fragments |
| `returncode` | Expected exit code, usually 0 |

Print the checklist count before coding. A mismatch between expected and actual count blocks the batch.

## 2. Read the LMS and textbook

Use the already logged-in in-app browser for the course page.

- Direct question: implement the exact requirement from the LMS.
- Textbook example/exercise: locate and inspect the PDF page before coding.
- Study-only reference: do not submit it merely because it is mentioned.

The textbook is scanned. Render pages with Poppler and inspect images. The fifth-edition index is in [textbook-fifth-edition-index.md](textbook-fifth-edition-index.md). Do not trust the index when the PDF edition differs; verify the TOC.

## 3. Create source in Dev-C++

Set `DEVCPP_EXE` when Dev-C++ is not at the default path.

Create files through the editor:

```powershell
python skills\devcpp-control\scripts\devcpp_control.py write --path "<project-root>\作业\code\name.c" --text-file "C:\payloads\name.txt"
```

Rules:

- No comments and no copied question text.
- Keep the required logic.
- Verify saved file bytes and the active `TSynEdit` text. A title still showing `Untitled...` is not proof of failure when both contents match.
- Use `--overwrite` only after reading the target and confirming replacement is intended.
- Close the saved tab with the `close` command during large batches:

```powershell
python skills\devcpp-control\scripts\devcpp_control.py close --path "<project-root>\作业\code\name.c"
```

## 4. Run and test

```powershell
python skills\szu-c-homework\scripts\run_devcpp.py --source "<project-root>\作业\code\name.c"
```

For input:

```powershell
python skills\szu-c-homework\scripts\run_devcpp.py --source "<project-root>\作业\code\name.c" --input "12{SPACE}89{SPACE}45{ENTER}"
```

The runner:

- opens/activates by editor content, not title;
- refuses F11 when the editor and disk disagree;
- retries F11 and rechecks the editor;
- sends input only after a terminal handle exists;
- reports a stage such as `open`, `compile`, or `running`.

If compilation fails, inspect the compiler output instead of repeating input.

## 5. Capture a verified single image

```powershell
python skills\szu-c-homework\scripts\capture_devcpp_screenshot.py capture --source "<project-root>\作业\code\name.c" --output "C:\path\shot.png"
```

The default capture is a real-window composite:

1. Resolve the active editor by matching it against the `--source` file.
2. Hide the console temporarily.
3. Close the lower compiler pane after the full-size window is active.
4. Read the configured editor font size and count source lines.
5. Temporarily zoom out with Ctrl+mouse wheel only when needed; minimum font is 8 pt.
6. Capture the source and verify both line count and estimated last-row position.
7. Restore the editor zoom in `finally`.
8. Show the terminal at the top of the desktop and capture its entire window.
9. Verify terminal text does not touch the bottom edge.
10. Choose vertical stacking for normal items or a side-by-side layout when a tall source/output would otherwise prevent a readable one-page Word layout.

The JSON report includes source/terminal sizes, detected text groups, zoom steps, final font, margins, and `editor_font_restored`. A failure produces `ok: false`; do not use an incomplete image.

Close the console idempotently:

```powershell
python skills\szu-c-homework\scripts\capture_devcpp_screenshot.py close-console
```

Already-closed consoles return `ok: true`.

## 6. Manifest and analysis policy

Example:

```json
{
  "title": "第四次作业",
  "student_name": "<student-name>",
  "student_id": "<student-id>",
  "items": [
    {
      "heading": "3  教材习题4.3",
      "source": "<project-root>/作业/code/hw4_3_expr.c",
      "image": "C:/screenshots/hw4_3_expr.png",
      "analysis_required": true,
      "analysis_basis": "教材习题4.3原文：分析表达式的运行结果",
      "analysis": ["required analysis"],
      "verification": {
        "stdin": "",
        "stdout_contains": ["required output"],
        "returncode": 0
      }
    },
    {
      "heading": "4  另一道编程题",
      "source": "<project-root>/作业/code/other.c",
      "image": "C:/screenshots/other.png",
      "analysis_required": false,
      "verification": {
        "stdin": "3 8\n",
        "stdout_contains": ["a=8", "b=3"],
        "returncode": 0
      }
    }
  ]
}
```

Rules:

- `analysis_required` is mandatory for every item.
- When true, both the assignment quote and answer are mandatory.
- When false, `analysis` must be absent or empty.
- `verification.stdin` is mandatory; use an empty string for no-input programs.
- Do not add a generic summary just because an executable produced output.

## 7. Build Word and enforce one program per page

```powershell
python skills\szu-c-homework\scripts\build_homework_docx.py --manifest "C:\path\manifest.json" --output "<project-root>\作业\work\第四次作业.docx" --layout-report "C:\reports\homework4-layout.json"
```

The builder estimates every item and tries a short list of readable combinations from 9.5 pt source/16.4 cm image down to 7.5 pt/11.5 cm. It reports selected sizes and remaining height.

If no combination fits, it exits nonzero with `LayoutOverflowError`. Do not rewrite correct source merely to force layout without user agreement. Reduce batch noise such as long tabs, or redesign the screenshot/source block explicitly.

Each item starts with a page break; heading and all code lines use keep-with-next so Word treats the item as one block.

## 8. Batch Word export

```powershell
python skills\szu-c-homework\scripts\export_word_pages.py --inputs "D:\work\第四次作业.docx" "D:\work\第五次作业.docx" --output-dir "C:\CodexTmp"
```

The exporter:

- copies inputs to a flat ASCII directory outside the user profile;
- snapshots existing Word PIDs;
- disables MSOfficePLUS temporarily;
- runs one isolated Word worker with a timeout;
- prefers `SaveAs2(..., 17)` and falls back to `ExportAsFixedFormat`;
- records page count, PDF path, bytes, method, and elapsed time;
- restores `LoadBehavior` in `finally`;
- terminates only Word processes created after the worker started.

The report path appears under `"report"`. Keep the report for validation.

## 9. Validate and inspect

```powershell
python skills\szu-c-homework\scripts\validate_homework.py --manifest "C:\path\manifest.json" --docx "<project-root>\作业\work\第四次作业.docx" --page-report "C:\CodexTmp\<run>\export_report.json" --run-checks
```

Validation includes:

- source exists, contains no comments, and exe is not older than source;
- screenshot dimensions;
- optional executable run with stdin/stdout/return-code checks;
- title, identity line, headings, A4 layout, image count;
- exact bidirectional analysis check;
- actual Word page count from the export report equals the number of independent programs.

Render every PDF page and inspect it. Unit counts alone are insufficient.

## 10. Sync the installed skill

The repository copies under `skills/` are authoritative. After testing:

1. Install `skills/szu-c-homework` and `skills/devcpp-control` under `%USERPROFILE%\.codex\skills`.
2. Compare every installed file with the repository version using hashes.
3. Remove `__pycache__` from both copies.
4. Run `quick_validate.py` on both skills.

Do not maintain a separate hand-edited copy.
