#!/usr/bin/env python3
import argparse
import json
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


PLACEHOLDERS = (
    "请填写", "填写说明", "填写要求", "要求填写", "请简述", "请说明",
    "要求导师", "要求本人", "此处填写", "请输入",
)


def clean(text):
    return " ".join((text or "").replace("\u3000", " ").split())


def run_font(run):
    r_pr = run._element.rPr
    east_asia = None
    if r_pr is not None and r_pr.rFonts is not None:
        east_asia = r_pr.rFonts.get(qn("w:eastAsia"))
    if east_asia or run.font.name:
        return east_asia or run.font.name
    style = run._parent.style
    style_r_pr = style._element.rPr if style is not None else None
    if style_r_pr is not None and style_r_pr.rFonts is not None:
        east_asia = style_r_pr.rFonts.get(qn("w:eastAsia"))
    return east_asia or (style.font.name if style is not None else None)


def run_size(run):
    if run.font.size is not None:
        return run.font.size.pt
    style = run._parent.style
    if style is not None and style.font.size is not None:
        return style.font.size.pt
    return None


def structure(document):
    return [
        {"rows": len(table.rows), "cols": len(table.columns), "unique_cells": len({cell._tc for row in table.rows for cell in row.cells})}
        for table in document.tables
    ]


def validate(path, expected_font, expected_size, baseline=None):
    document = Document(path)
    issues = []
    for table_index, table in enumerate(document.tables, 1):
        seen = set()
        for row_index, row in enumerate(table.rows, 1):
            for col_index, cell in enumerate(row.cells, 1):
                identity = cell._tc
                if identity in seen:
                    continue
                seen.add(identity)
                text = clean(cell.text)
                if any(marker in text for marker in PLACEHOLDERS):
                    issues.append({"code": "placeholder_text", "table": table_index, "row": row_index, "col": col_index, "text": text})
                if len(text) > 900:
                    issues.append({"code": "dense_cell", "table": table_index, "row": row_index, "col": col_index, "chars": len(text)})
                for paragraph_index, paragraph in enumerate(cell.paragraphs, 1):
                    for run_index, run in enumerate(paragraph.runs, 1):
                        if not run.text.strip():
                            continue
                        actual_font = run_font(run)
                        actual_size = run_size(run)
                        if expected_font and actual_font != expected_font:
                            issues.append({"code": "font_mismatch", "table": table_index, "row": row_index, "col": col_index, "paragraph": paragraph_index, "run": run_index, "expected": expected_font, "actual": actual_font})
                        if expected_size is not None and (actual_size is None or abs(actual_size - expected_size) > 0.01):
                            issues.append({"code": "font_size_mismatch", "table": table_index, "row": row_index, "col": col_index, "paragraph": paragraph_index, "run": run_index, "expected": expected_size, "actual": actual_size})

    current_structure = structure(document)
    if baseline:
        baseline_structure = structure(Document(baseline))
        if current_structure != baseline_structure:
            issues.append({"code": "table_structure_changed", "expected": baseline_structure, "actual": current_structure})
    return {"file": str(Path(path).resolve()), "tables": current_structure, "issues": issues, "issue_count": len(issues)}


def main():
    parser = argparse.ArgumentParser(description="校验 DOCX 表格中的提示语、字体和结构变化。")
    parser.add_argument("input")
    parser.add_argument("--baseline")
    parser.add_argument("--font")
    parser.add_argument("--font-size", type=float)
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()
    result = validate(args.input, args.font, args.font_size, args.baseline)
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return
    print(f"问题数：{result['issue_count']}")
    for issue in result["issues"]:
        print(json.dumps(issue, ensure_ascii=False))


if __name__ == "__main__":
    main()
