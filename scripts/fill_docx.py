#!/usr/bin/env python3
import argparse
import json
import sys
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}
VERTICAL = {
    "top": WD_CELL_VERTICAL_ALIGNMENT.TOP,
    "center": WD_CELL_VERTICAL_ALIGNMENT.CENTER,
    "bottom": WD_CELL_VERTICAL_ALIGNMENT.BOTTOM,
}


def clear_cell(cell):
    tc = cell._tc
    tc_pr = deepcopy(tc.tcPr) if tc.tcPr is not None else None
    for child in list(tc):
        tc.remove(child)
    if tc_pr is not None:
        tc.append(tc_pr)
    tc.append(OxmlElement("w:p"))


def style_run(run, font_name, font_size):
    run.font.name = font_name
    run.font.size = Pt(font_size)
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for name in ("ascii", "hAnsi", "eastAsia", "cs"):
        r_fonts.set(qn(f"w:{name}"), font_name)


def fill_cell(cell, field, defaults):
    preserved = []
    if field.get("preserve_existing") == "after":
        preserved = [deepcopy(paragraph._p) for paragraph in cell.paragraphs if paragraph.text.strip()]
    clear_cell(cell)
    font_name = field.get("font", defaults["font"])
    font_size = float(field.get("font_size_pt", defaults["font_size_pt"]))
    line_spacing = float(field.get("line_spacing_pt", defaults["line_spacing_pt"]))
    alignment = ALIGNMENTS.get(field.get("alignment", "justify"), WD_ALIGN_PARAGRAPH.JUSTIFY)
    cell.vertical_alignment = VERTICAL.get(field.get("vertical_alignment", "top"), WD_CELL_VERTICAL_ALIGNMENT.TOP)

    values = str(field.get("text", "")).split("\n")
    for index, value in enumerate(values):
        paragraph = cell.paragraphs[0] if index == 0 else cell.add_paragraph()
        paragraph.alignment = alignment
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(float(field.get("space_before_pt", 0)))
        fmt.space_after = Pt(float(field.get("space_after_pt", 0)))
        fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        fmt.line_spacing = Pt(line_spacing)
        indent_chars = float(field.get("first_line_indent_chars", 0))
        fmt.first_line_indent = Pt(font_size * indent_chars) if indent_chars else Pt(0)
        run = paragraph.add_run(value)
        style_run(run, font_name, font_size)
    for paragraph_element in preserved:
        cell._tc.append(paragraph_element)


def main():
    parser = argparse.ArgumentParser(description="按 JSON 配置填写 DOCX 表格单元格。")
    parser.add_argument("input")
    parser.add_argument("config")
    parser.add_argument("output")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()

    config = json.loads(Path(args.config).read_text(encoding="utf-8-sig"))
    defaults = {
        "font": config.get("font", "宋体"),
        "font_size_pt": float(config.get("font_size_pt", 10.5)),
        "line_spacing_pt": float(config.get("line_spacing_pt", 14)),
    }
    document = Document(args.input)
    changed = []
    for field in config.get("fields", []):
        table_index = int(field["table"])
        row_index = int(field["row"])
        col_index = int(field["col"])
        if table_index < 1 or table_index > len(document.tables):
            raise ValueError(f"表格编号越界：{table_index}")
        table = document.tables[table_index - 1]
        if row_index < 1 or row_index > len(table.rows):
            raise ValueError(f"行号越界：表{table_index} 行{row_index}")
        if col_index < 1 or col_index > len(table.rows[row_index - 1].cells):
            raise ValueError(f"列号越界：表{table_index} 行{row_index} 列{col_index}")
        cell = table.cell(row_index - 1, col_index - 1)
        fill_cell(cell, field, defaults)
        changed.append({"table": table_index, "row": row_index, "col": col_index, "chars": len(str(field.get("text", "")))})

    output = Path(args.output)
    output.parent.mkdir(parents=True, exist_ok=True)
    document.save(output)
    result = {"output": str(output.resolve()), "changed": changed}
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(result["output"])


if __name__ == "__main__":
    main()
