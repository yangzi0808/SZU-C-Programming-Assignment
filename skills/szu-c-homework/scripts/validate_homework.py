#!/usr/bin/env python3
"""Validate homework sources, Word structure, analysis policy, and page count."""

from __future__ import annotations

import argparse
import json
import subprocess
from pathlib import Path

from docx import Document
from PIL import Image


def contains_c_comment(text: str) -> bool:
    state = "normal"
    index = 0
    while index < len(text):
        char = text[index]
        next_char = text[index + 1] if index + 1 < len(text) else ""

        if state == "normal":
            if char == "/" and next_char in {"/", "*"}:
                return True
            if char == '"':
                state = "string"
            elif char == "'":
                state = "char"
        elif state in {"string", "char"}:
            if char == "\\":
                index += 1
            elif (state == "string" and char == '"') or (state == "char" and char == "'"):
                state = "normal"
        index += 1
    return False


def normalise_path(value: str | Path) -> str:
    return str(Path(value).resolve()).replace("/", "\\").lower()


def read_page_report(path: Path) -> tuple[dict[str, int], list[str]]:
    data = json.loads(path.read_text(encoding="utf-8"))
    pages: dict[str, int] = {}
    errors: list[str] = []
    documents = data.get("documents", [])
    if not isinstance(documents, list):
        return {}, ["page report has no documents list"]
    for entry in documents:
        try:
            pages[normalise_path(entry["source"])] = int(entry["pages"])
            if not Path(entry["pdf"]).is_file():
                errors.append(f"page report PDF is missing: {entry['pdf']}")
        except Exception as error:
            errors.append(f"bad page report entry {entry!r}: {error}")
    return pages, errors


def run_program_check(source: Path, executable: Path, verification: dict) -> list[str]:
    errors: list[str] = []
    try:
        completed = subprocess.run(
            [str(executable)],
            input=str(verification.get("stdin", "")),
            capture_output=True,
            text=True,
            encoding="mbcs",
            errors="replace",
            timeout=float(verification.get("timeout_sec", 5)),
        )
    except Exception as error:
        return [f"{source.name}: program check could not run: {error}"]

    expected_code = int(verification.get("returncode", 0))
    if completed.returncode != expected_code:
        errors.append(
            f"{source.name}: return code {completed.returncode}, expected {expected_code}"
        )
    output = completed.stdout
    for expected in verification.get("stdout_contains", []):
        if str(expected) not in output:
            errors.append(f"{source.name}: output does not contain {expected!r}")
    return errors


def validate(
    manifest_path: Path,
    docx_path: Path,
    page_report_path: Path | None,
    run_checks: bool,
    min_width: int,
    min_height: int,
) -> dict:
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    errors: list[str] = []
    warnings: list[str] = []
    items = manifest.get("items", [])
    required_analysis = 0

    if not items:
        errors.append("manifest contains no items")

    for index, item in enumerate(items, 1):
        heading = item.get("heading", f"item {index}")
        required = item.get("analysis_required")
        if not isinstance(required, bool):
            errors.append(f"{heading}: analysis_required must be true or false")
        if required:
            required_analysis += 1
            if not item.get("analysis_basis"):
                errors.append(f"{heading}: analysis is required but analysis_basis is missing")
            if not any(str(line).strip() for line in item.get("analysis", [])):
                errors.append(f"{heading}: analysis is required but analysis text is missing")
        elif item.get("analysis"):
            errors.append(f"{heading}: analysis text is present but analysis_required is false")

        source = Path(item["source"])
        image = Path(item["image"])
        if not source.is_file():
            errors.append(f"{heading}: missing source {source}")
            continue
        text = source.read_text(encoding="utf-8-sig")
        if contains_c_comment(text):
            errors.append(f"{heading}: source contains a C comment")
        executable = source.with_suffix(".exe")
        if not executable.is_file():
            errors.append(f"{heading}: missing executable {executable}")
        elif executable.stat().st_mtime < source.stat().st_mtime:
            errors.append(f"{heading}: executable is older than source")

        if not image.is_file():
            errors.append(f"{heading}: missing screenshot {image}")
        else:
            with Image.open(image) as picture:
                if picture.width < min_width or picture.height < min_height:
                    errors.append(
                        f"{heading}: screenshot too small "
                        f"({picture.width}x{picture.height}, minimum {min_width}x{min_height})"
                    )

        verification = item.get("verification")
        if not isinstance(verification, dict) or "stdin" not in verification:
            errors.append(f"{heading}: verification must define stdin (empty string for no input)")
        elif run_checks and executable.is_file():
            errors.extend(run_program_check(source, executable, verification))

    analysis_count_in_word = 0
    image_count = 0
    if not docx_path.is_file():
        errors.append(f"missing Word document {docx_path}")
    else:
        document = Document(docx_path)
        paragraphs = [paragraph.text for paragraph in document.paragraphs]
        analysis_count_in_word = sum(text.startswith("分析：") for text in paragraphs)
        image_count = len(document.inline_shapes)

        if not paragraphs or paragraphs[0].strip() != "C程序设计作业":
            errors.append("first paragraph must be the centered title C程序设计作业")
        identity = [manifest.get("student_name", ""), manifest.get("student_id", "")]
        if len(paragraphs) < 2 or not all(value and value in paragraphs[1] for value in identity):
            errors.append("second paragraph must contain the manifest student name and ID")
        elif "姓名：" not in paragraphs[1] or "学号：" not in paragraphs[1]:
            errors.append("identity paragraph must contain 姓名： and 学号： labels")

        missing_headings = [
            item["heading"]
            for item in items
            if not any(paragraph.strip() == item["heading"] for paragraph in paragraphs)
        ]
        if missing_headings:
            errors.append(f"missing item headings: {missing_headings}")
        if image_count != len(items):
            errors.append(f"Word image count {image_count} does not match item count {len(items)}")
        if analysis_count_in_word != required_analysis:
            errors.append(
                f"Word analysis count {analysis_count_in_word} does not match "
                f"manifest-required count {required_analysis}"
            )
        if len(document.sections) != 1:
            errors.append(f"expected one Word section, found {len(document.sections)}")
        else:
            section = document.sections[0]
            if abs(section.page_width.cm - 21.0) > 0.1 or abs(section.page_height.cm - 29.7) > 0.1:
                errors.append("page size is not A4")

    page_count = None
    expected_pages = len(items)
    if page_report_path is None:
        errors.append("page report is required; export the Word file and pass --page-report")
    elif not page_report_path.is_file():
        errors.append(f"page report not found: {page_report_path}")
    else:
        pages, page_errors = read_page_report(page_report_path)
        errors.extend(page_errors)
        page_count = pages.get(normalise_path(docx_path))
        if page_count is None:
            errors.append("page report does not contain the validated Word file")
        elif page_count != expected_pages:
            errors.append(
                f"Word has {page_count} pages but {expected_pages} one-page items are required"
            )

    return {
        "ok": not errors,
        "errors": errors,
        "warnings": warnings,
        "item_count": len(items),
        "image_count": image_count,
        "analysis_required": required_analysis,
        "analysis_in_word": analysis_count_in_word,
        "expected_pages": expected_pages,
        "word_pages": page_count,
        "program_checks_run": run_checks,
        "docx": str(docx_path.resolve()),
        "page_report": str(page_report_path.resolve()) if page_report_path else None,
    }


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--manifest", required=True, type=Path)
    parser.add_argument("--docx", required=True, type=Path)
    parser.add_argument("--page-report", type=Path)
    parser.add_argument("--run-checks", action="store_true")
    parser.add_argument("--min-width", type=int, default=1200)
    parser.add_argument("--min-height", type=int, default=700)
    args = parser.parse_args()

    result = validate(
        args.manifest,
        args.docx,
        args.page_report,
        args.run_checks,
        args.min_width,
        args.min_height,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
