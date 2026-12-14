#!/usr/bin/env python3
"""Validate sources, screenshots, and a generated C homework Word document."""

from __future__ import annotations

import argparse
import json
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
            if char == "/" and next_char == "/":
                return True
            if char == "/" and next_char == "*":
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


def validate(manifest_path: Path, docx_path: Path, min_width: int, min_height: int) -> dict:
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    errors: list[str] = []
    items = manifest.get("items", [])

    for index, item in enumerate(items, 1):
        source = Path(item["source"])
        image = Path(item["image"])
        if not source.is_file():
            errors.append(f"item {index}: missing source {source}")
            continue
        text = source.read_text(encoding="utf-8-sig")
        if contains_c_comment(text):
            errors.append(f"item {index}: source contains a C comment")
        executable = source.with_suffix(".exe")
        if not executable.is_file():
            errors.append(f"item {index}: missing executable {executable}")
        if not image.is_file():
            errors.append(f"item {index}: missing screenshot {image}")
            continue
        with Image.open(image) as picture:
            if picture.width < min_width or picture.height < min_height:
                errors.append(
                    f"item {index}: screenshot is too small "
                    f"({picture.width}x{picture.height}, expected at least {min_width}x{min_height})"
                )

    if not docx_path.is_file():
        errors.append(f"missing Word document {docx_path}")
        return {"ok": False, "errors": errors, "warnings": [], "item_count": len(items)}

    document = Document(docx_path)
    paragraphs = [paragraph.text for paragraph in document.paragraphs]
    if not paragraphs or paragraphs[0].strip() != "C程序设计作业":
        errors.append("first paragraph must be the centered title C程序设计作业")
    expected_identity = [manifest.get("student_name", ""), manifest.get("student_id", "")]
    if len(paragraphs) < 2 or not all(value and value in paragraphs[1] for value in expected_identity):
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
    if len(document.inline_shapes) != len(items):
        errors.append(
            f"Word image count {len(document.inline_shapes)} does not match item count {len(items)}"
        )
    if len(document.sections) != 1:
        errors.append(f"expected one Word section, found {len(document.sections)}")
    else:
        section = document.sections[0]
        if abs(section.page_width.cm - 21.0) > 0.1 or abs(section.page_height.cm - 29.7) > 0.1:
            errors.append(
                "page size is not A4 "
                f"({section.page_width.cm:.1f} x {section.page_height.cm:.1f} cm)"
            )

    warnings: list[str] = []
    for index, item in enumerate(items, 1):
        if item.get("analysis") and "分析：" not in "\n".join(paragraphs):
            warnings.append(f"item {index}: manifest has analysis text but no 分析： paragraph was found")

    return {
        "ok": not errors,
        "errors": errors,
        "warnings": warnings,
        "item_count": len(items),
        "image_count": len(document.inline_shapes),
        "docx": str(docx_path.resolve()),
    }


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--manifest", required=True, type=Path)
    parser.add_argument("--docx", required=True, type=Path)
    parser.add_argument("--min-width", type=int, default=1200)
    parser.add_argument("--min-height", type=int, default=700)
    args = parser.parse_args()

    result = validate(args.manifest, args.docx, args.min_width, args.min_height)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
