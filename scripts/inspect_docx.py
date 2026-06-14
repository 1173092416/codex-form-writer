#!/usr/bin/env python3
import argparse
import json
import sys
from pathlib import Path

from docx import Document

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


PROMPT_MARKERS = (
    "请填写", "填写说明", "填写要求", "要求填写", "请说明", "请简述",
    "请总结", "请评价", "请注明", "请列明", "要求导师", "要求本人",
)
PROTECTED_LABELS = ("签字", "签章", "盖章", "日期", "年 月 日", "年　月　日")


def clean(text):
    return " ".join((text or "").replace("\u3000", " ").split())


def unique_cells(table):
    seen = set()
    for row_index, row in enumerate(table.rows, 1):
        for col_index, cell in enumerate(row.cells, 1):
            identity = cell._tc
            if identity in seen:
                continue
            seen.add(identity)
            yield row_index, col_index, cell


def infer_label(table, row_index, col_index):
    row = table.rows[row_index - 1]
    for index in range(col_index - 2, -1, -1):
        value = clean(row.cells[index].text)
        if value:
            return value
    return ""


def inspect(path):
    document = Document(path)
    result = {"file": str(Path(path).resolve()), "paragraphs": [], "tables": [], "candidates": []}
    for index, paragraph in enumerate(document.paragraphs, 1):
        value = clean(paragraph.text)
        if value:
            result["paragraphs"].append({"index": index, "text": value})

    for table_index, table in enumerate(document.tables, 1):
        table_info = {"index": table_index, "rows": len(table.rows), "cols": len(table.columns), "cells": []}
        for row_index, col_index, cell in unique_cells(table):
            value = clean(cell.text)
            label = infer_label(table, row_index, col_index)
            prompt = any(marker in value for marker in PROMPT_MARKERS)
            protected = any(marker in value or marker in label for marker in PROTECTED_LABELS)
            blank = not value
            row_height = table.rows[row_index - 1].height
            row_height_pt = row_height.pt if row_height is not None else None
            large_signature_area = protected and row_height_pt is not None and row_height_pt >= 150
            table_info["cells"].append(
                {"row": row_index, "col": col_index, "text": value, "label": label, "blank": blank}
            )
            if (blank or prompt or large_signature_area) and label and not (protected and not large_signature_area):
                result["candidates"].append(
                    {
                        "table": table_index,
                        "row": row_index,
                        "col": col_index,
                        "label": label,
                        "current_text": value,
                        "reason": "placeholder" if prompt else ("signature_area" if large_signature_area else "blank"),
                        "contains_protected_text": protected,
                    }
                )
        result["tables"].append(table_info)
    return result


def main():
    parser = argparse.ArgumentParser(description="识别 DOCX 表格结构和候选填写栏。")
    parser.add_argument("input")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()
    result = inspect(args.input)
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return
    print(f"文件：{result['file']}")
    for item in result["candidates"]:
        print(f"表{item['table']} 行{item['row']} 列{item['col']}：{item['label']} ({item['reason']})")


if __name__ == "__main__":
    main()
