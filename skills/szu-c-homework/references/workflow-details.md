# Detailed assignment workflow

Read this reference for end-to-end completion of an assignment.

## 1. Read the LMS assignment

Use the existing logged-in in-app browser. Open:

`https://lms.szu.edu.cn/course/32878/homework#/?pageIndex=1`

Click the assignment title, not `去交作业`. Wait for the assignment page to load and read the entire `作业说明`. Preserve the parent numbers and sub-item numbers.

Classify the items:

- Direct question: the complete requirement appears in the LMS text. Implement it directly.
- Textbook example or exercise: the LMS only names an example/exercise. Locate the exact scanned page and inspect it before writing code.
- Study-only reference: if the LMS says only to understand named examples and then lists the programs to compile, do not silently add the study-only examples as submissions.

## 2. Locate scanned textbook problems

The textbook is a 395-page image-only PDF. Text extraction returns no useful content.

1. Render the table-of-contents pages, normally PDF pages 19-24, with `pdftoppm`.
2. Identify the printed page number of the chapter or exercise section.
3. Convert printed page to PDF page using the observed offset. In this edition, printed page 1 is PDF page 25, so `PDF page = printed page + 24`.
4. Render the relevant PDF page at high resolution and inspect the image. Confirm the exercise number, code, required input, output format, and any analysis prompt.
5. For a changed or uncertain edition, recalculate the offset from the rendered table of contents rather than assuming +24.

Use the bundled Poppler `pdftoppm.exe`; do not rely on extracted text for these scans.

## 3. Create and run source

Place sources in `<project-root>\作业\code` with descriptive names such as `hw3_1_gdp.c` or `example_1_1.c`.

Use the `devcpp-control` skill and its UI helper to create new files. Do not substitute direct file editing for the required Dev-C++ editor workflow.

Source rules:

- Keep only the C source.
- Do not copy the question into comments or strings.
- Do not add explanatory comments.
- Preserve the required textbook logic when the assignment says to compile an example verbatim, apart from removing comments.
- Use short, readable lines. Lines that appear below the terminal overlay must end before the terminal's left edge in the screenshot.

Run:

```powershell
python scripts\run_devcpp.py --source "D:\path\program.c"
```

For interactive programs, pass a pywinauto key sequence:

```powershell
python scripts\run_devcpp.py --source "D:\path\program.c" --input "12{SPACE}89{SPACE}45{ENTER}"
```

Use `{SPACE}` rather than a literal space when sending multiple scanf inputs. Verify the output and return value. If the source changed, run the program again before taking the screenshot.

## 4. Capture one complete image

For each independent program:

1. Close the current terminal only after the run has completed.
2. Start the next program and finish all interactive input.
3. Run:

```powershell
python scripts\capture_devcpp_screenshot.py capture --output "C:\path\shot.png"
```

The capture script:

- makes the process DPI-aware;
- captures a readable logical-size crop while the Dev-C++ window is full-screen, so the lower compiler pane normally falls outside the crop;
- sends `Ctrl+Home` to show the beginning of the source;
- places the terminal over the lower-right blank area;
- captures the source and terminal in one PNG.

Inspect the PNG before using it. Confirm every source line, input, program output, process-exit line, and "press any key" prompt are visible. If a deep source line is covered, shorten it by splitting a call or string across lines, save, rerun, and capture again.

Close the completed run:

```powershell
python scripts\capture_devcpp_screenshot.py close-console
```

## 5. Build the Word submission

Create a manifest with this shape:

```json
{
  "title": "第一次作业",
  "student_name": "<student-name>",
  "student_id": "<student-id>",
  "items": [
    {
      "heading": "1-1  教材例1.1",
      "source": "D:/学习资料/c程序设计/作业/code/example_1_1.c",
      "image": "C:/path/shot01.png",
      "analysis": ["Optional analysis lines required by the question."]
    }
  ]
}
```

Build:

```powershell
python scripts\build_homework_docx.py --manifest "C:\path\manifest.json" --output "<project-root>\作业\work\第一次作业.docx"
```

The builder produces:

- A4 portrait pages;
- centered 22 pt bold `C程序设计作业`;
- a left-aligned 12 pt `姓名：...    学号：...` line;
- bold numbered headings;
- 9.5 pt Consolas source;
- a 16.4 cm wide screenshot;
- optional 10.5 pt analysis text;
- a new page for each independent program.

## 6. Visual and structural QA

Use Word COM on this machine because LibreOffice is unavailable. Export to `C:\CodexTmp`, never to the user profile:

```powershell
$env:DOCX_PATH="<project-root>\作业\work\第一次作业.docx"
$env:PDF_OUT="C:\CodexTmp\homework1\第一次作业.pdf"
powershell.exe -NoProfile -STA -Command '$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0; $d=$w.Documents.Open($env:DOCX_PATH,$false,$true,$false); $d.Repaginate(); $d.ExportAsFixedFormat($env:PDF_OUT,17); $d.Close(0); $w.Quit()'
```

If the stock Office script's `GetActiveObject` cannot attach, use the direct `New-Object -ComObject Word.Application` form above.

Render with the bundled runtime:

```powershell
python "<office-com-windows-skill>\scripts\pdf2png.py" "C:\CodexTmp\homework1\第一次作业.pdf" "C:\CodexTmp\homework1\render" 150
```

Inspect every rendered page at full display size. Run:

```powershell
python scripts\validate_homework.py --manifest "C:\path\manifest.json" --docx "<project-root>\作业\work\第一次作业.docx"
```

Required checks:

- title and identity line are correct;
- program count equals inline-image count and page count;
- every source and screenshot is complete;
- required analysis and input instructions are present;
- no image clips, text overlaps, or missing glyphs;
- every source has no comments and every `.exe` exists.

If only the first page changed, compare page 2 onward with the previously approved render. Identical pixel arrays are acceptable evidence that unchanged pages remain valid.

## 7. Finalize files

The final directory should contain the current submission Word files and the user's reference sample. Remove obsolete long-name or duplicate versions only after all replacements pass QA. Use exact paths and never delete broad directories.

Do not submit the Word file to the LMS unless explicitly authorized.
