# 写入配置

`fill_docx.py` 接收 UTF-8 JSON。坐标从 1 开始，合并单元格使用 `inspect_docx.py` 返回的规范坐标。

```json
{
  "font": "宋体",
  "font_size_pt": 10.5,
  "line_spacing_pt": 14,
  "fields": [
    {
      "table": 1,
      "row": 3,
      "col": 2,
      "text": "需要写入的正文",
      "alignment": "justify",
      "first_line_indent_chars": 2,
      "vertical_alignment": "top",
      "space_after_pt": 0,
      "preserve_existing": "after"
    },
    {
      "table": 1,
      "row": 6,
      "col": 2,
      "text": "同意继续培养。",
      "alignment": "center",
      "vertical_alignment": "center"
    }
  ]
}
```

字段可覆盖全局字体、字号和行距。`text` 中的换行会创建多个 Word 段落，适合自我总结等需要分段的栏目；分段后仍应控制总字数，避免挤占签字日期区域。可用对齐值：`left`、`center`、`right`、`justify`；垂直对齐值：`top`、`center`、`bottom`。

当正文栏和原有签字日期共用单元格时，设置 `"preserve_existing": "after"`，脚本会将原有非空段落完整保留在新正文之后。即使正文使用多个段落，也不要手写签字日期占位来替代模板原有段落。提示语需要被替换时不要设置该项。
