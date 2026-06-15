# docx-form-writer

`docx-form-writer` 是一个用于填写、续写和校验 Word 表格类文档的 Codex skill，也可以单独把里面的 Python 脚本当作 DOCX 表格处理工具使用。

它适合处理中期考核表、鉴定表、申请表、登记表、评语表、年度考核表、实习表等 `.docx` 模板。核心目标是：先识别表格栏位和提示语，再根据事实材料生成自然、克制、可核验的表格文本，最后写回文档并做结构与格式检查。

## 功能特点

- 自动检查 Word 表格、合并单元格、候选填写区域和提示语。
- 支持按 JSON 配置把内容写入指定表格单元格。
- 支持统一新增内容的字体、字号、段落缩进、行距和对齐方式。
- 支持保留正文栏后方已有的签字、日期、盖章等模板段落。
- 支持检查提示语残留、字体字号不一致、表格结构变化和内容过密。
- 适合作为 Codex skill 使用，也可以只运行 `scripts/` 里的命令行工具。

## 依赖与可选增强能力 / Dependency Matrix

本仓库提供的是 **Word 表格识别、写入、校验和写作规则** 的核心能力。完整复刻一次“生成、润色、渲染、微信发送”的体验，还需要额外工具，或者用手动步骤替代。

| 能力/工具 | 是否必需 | 用途 | 没有时的解决方案 | 获取方式 / 链接 |
|---|---|---|---|---|
| 本仓库 `docx-form-writer` | 必需 | 提供 Word 表格识别、写入、校验脚本和写作规则。 | 无。需要先获取本仓库。 | GitHub: `https://github.com/1173092416/codex-form-writer`<br>Windows: `git clone https://github.com/1173092416/codex-form-writer.git "$env:USERPROFILE\.codex\skills\docx-form-writer"`<br>macOS/Linux: `git clone https://github.com/1173092416/codex-form-writer.git ~/.codex/skills/docx-form-writer` |
| Python 依赖 `python-docx` | 必需 | 读取、检查、写入 `.docx` 表格。 | 运行 `python -m pip install -r requirements.txt` 安装。 | 随本仓库 `requirements.txt` 安装。 |
| Codex skill 机制 | 使用 `$docx-form-writer` 时必需 | 让 Codex 读取 `SKILL.md`、参考规则和脚本说明，按 skill 工作流处理表格。 | 不用 Codex 时，直接运行 `scripts/` 里的 Python 命令。 | 将本仓库 clone 到 `.codex/skills/docx-form-writer` 后，在 Codex 中使用 `$docx-form-writer`。 |
| Word、WPS 或 LibreOffice | 必需，至少一个 | 做最终版面检查，确认分页、表格断裂、签字日期区域和字体显示。脚本只能做结构、提示语、字体字号等检查，不能替代视觉检查。 | 安装任一 Office 工具；或把 DOCX 打开后导出 PDF/XPS，再逐页检查。 | 使用 Microsoft Word、WPS Office 或 LibreOffice 官方渠道安装。 |
| `documents` skill/插件 | 可选增强 | Codex/OpenAI Primary Runtime 的 Documents 插件/skill，可辅助 DOCX 渲染和更完整的文档处理。 | 使用本仓库脚本完成结构检查，再用 Word/WPS/LibreOffice 手动打开检查；也可用本机 Office 导出 PDF/XPS 检查。 | 在 Codex 插件/Apps 中启用 Documents。 |
| 中文润色 / AI 痕迹降低类 skill | 可选增强 | 润色中文表达，降低机械感。 | 使用 [references/writing-rules.md](references/writing-rules.md)。关键写作约束已内置，额外润色 skill 只是增强项。 | 用 `find-skills`、Skills CLI 或 skills.sh 搜索合适 skill，不要依赖本机私有 skill 名称。 |
| `computer-use` | 非本 skill 依赖 | Codex 的 Computer Use 插件/skill，本次示例流程中用于桌面自动化发送最终 Word。 | 用户自行通过微信、邮箱、网盘或其他方式发送最终文档。 | 在 Codex 插件/Apps 中启用 Computer Use。 |
| `github` / `writing-skills` / `executing-plans` | 维护者可选 | 维护、整理和发布本仓库时使用。 | 普通同学只使用表格填写能力时不需要安装这些工具。 | 维护者按所用平台启用对应 GitHub/Superpowers skills；普通使用无需安装。 |

开发者备注：本仓库里的 [references/writing-rules.md](references/writing-rules.md) 已吸收关键润色规则，未安装外部中文润色或 AI 痕迹降低类 skill 也能完成基础写作。

### 如何查找可选增强 skill

如果想增强中文润色、去 AI 味、文档渲染、桌面发送等能力，可以先用 `find-skills` 搜索合适的开放 agent skill。本仓库的核心脚本和内置写作规则不依赖这些外部 skill。

- 浏览开放 skill：<https://skills.sh/>
- 搜索 skill：`npx skills find <query>`
- 安装 skill：`npx skills add <owner/repo@skill>`

与本仓库相关的搜索示例：

```bash
npx skills find docx word document
npx skills find chinese writing polish
npx skills find humanize ai text chinese
npx skills find desktop automation
```

如果你的 Codex 环境已经安装 `$find-skills`，也可以直接让 Codex 帮你查找；否则使用 Skills CLI 或 skills.sh。

## 安装为 Codex Skill

Windows:

```powershell
git clone https://github.com/1173092416/codex-form-writer.git "$env:USERPROFILE\.codex\skills\docx-form-writer"
```

macOS / Linux:

```bash
git clone https://github.com/1173092416/codex-form-writer.git ~/.codex/skills/docx-form-writer
```

在 Codex 中触发：

```text
$docx-form-writer
```

示例请求：

```text
$docx-form-writer 根据这份 Word 附件填写中期考核表，字体宋体五号。
```

## 作为脚本工具使用

先安装依赖：

```bash
python -m pip install -r requirements.txt
```

识别 DOCX 表格和候选填写栏：

```bash
python scripts/inspect_docx.py form.docx --json
```

按配置写入内容：

```bash
python scripts/fill_docx.py form.docx examples/fill.example.json output.docx --json
```

校验结构、提示语、字体和字号：

```bash
python scripts/validate_docx.py output.docx --font 宋体 --font-size 10.5 --json
```

如果有原始模板，建议加上 `--baseline` 检查表格结构是否被意外改动：

```bash
python scripts/validate_docx.py output.docx --baseline form.docx --font 宋体 --font-size 10.5 --json
```

## JSON 配置示例

见 [examples/fill.example.json](examples/fill.example.json)。坐标从 1 开始：

- `table`: 第几个表格。
- `row`: 第几行。
- `col`: 第几列。
- `text`: 要写入的内容，换行会生成多个 Word 段落。
- `preserve_existing: "after"`: 保留单元格里原有的非空段落，并放在新正文之后，适合正文和签字日期共用一个单元格的情况。

## 使用建议

- 先运行 `inspect_docx.py`，不要凭肉眼猜测合并单元格坐标。
- 签字、日期、盖章、学院意见等栏目默认保留空白，除非表格明确要求填写。
- 自我总结可以分段写，导师评语和审核意见要保持第三人称、克制、事实充分。
- 写入后一定运行 `validate_docx.py`，并用 Word、WPS 或其他工具打开查看分页和版面。
- 不要上传含真实个人信息的表格、成果证明或生成文档到公开仓库。

## 目录结构

```text
docx-form-writer/
  SKILL.md
  agents/
  references/
  scripts/
  examples/
```

## License

MIT License. See [LICENSE](LICENSE).
