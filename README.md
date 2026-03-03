# docx-latex-convert

Convert LaTeX formulas (`$...$`, `$$...$$`) in Word documents to native editable equations (OMML).

将 Word 文档中的 LaTeX 纯文本公式批量转换为 Word 原生可编辑公式。

---

## Before / After 转换前后

```
Before:  The loss function is $L = -\sum_{i=1}^{n} y_i \log(\hat{y}_i)$ where ...
After:   The loss function is [editable Word equation] where ...
```

## Features 功能

- **Batch conversion** — All formulas converted in a single pandoc call, 100+ formulas in seconds
- **Format-safe** — Only formula text is replaced; bold, italic, font size, colors, paragraph layout all preserved
- **Full document scan** — Body paragraphs, tables, headers, and footers
- **Both inline and display** — `$...$` inline math and `$$...$$` display math

---

- **批量转换** — 单次 pandoc 调用处理所有公式，100+ 公式秒级完成
- **格式安全** — 仅替换公式文本，粗体/斜体/字号/颜色/段落排版全部保留
- **全文档扫描** — 正文、表格、页眉页脚
- **行内+独立公式** — 支持 `$...$` 行内公式和 `$$...$$` 独立公式

## Requirements 依赖

- Python 3.8+
- [pandoc](https://pandoc.org/)
- [python-docx](https://python-docx.readthedocs.io/)
- [lxml](https://lxml.de/)

```bash
# macOS
brew install pandoc
pip3 install python-docx lxml

# Ubuntu / Debian
sudo apt-get install pandoc
pip3 install python-docx lxml
```

## Usage 使用

### Standalone 独立使用

```bash
python3 convert_latex_to_omml.py input.docx                  # → input_公式版.docx
python3 convert_latex_to_omml.py input.docx output.docx      # → output.docx
```

### As a module 作为模块

```python
from convert_latex_to_omml import convert_docx_formulas

result = convert_docx_formulas('paper.docx', 'paper_converted.docx')
print(result)
# {'formulas': 89, 'paragraphs': 54, 'unconverted': 0, 'output_path': 'paper_converted.docx'}
```

### Example output 示例输出

```
找到 89 个唯一公式，分布在 54 个段落
通过 pandoc 批量转换...
转换成功: 89/89
已修改 54 个段落，保存至: paper_公式版.docx
```

## Install as Agent Skill 安装为 AI 编程助手技能

### OpenAI Codex

```bash
# Copy to Codex skills directory
mkdir -p ~/.agents/skills/docx-latex-convert/scripts
cp SKILL.md ~/.agents/skills/docx-latex-convert/
cp convert_latex_to_omml.py ~/.agents/skills/docx-latex-convert/scripts/
```

Or one-liner:

```bash
git clone https://github.com/Brise322/docx-latex-convert.git /tmp/dlc && \
  mkdir -p ~/.agents/skills/docx-latex-convert/scripts && \
  cp /tmp/dlc/SKILL.md ~/.agents/skills/docx-latex-convert/ && \
  cp /tmp/dlc/convert_latex_to_omml.py ~/.agents/skills/docx-latex-convert/scripts/ && \
  rm -rf /tmp/dlc
```

Then in Codex, use `$docx-latex-convert` or just describe the task — it triggers automatically when a `.docx` with `$...$` formulas is mentioned.

### Claude Code

```bash
# Copy to Claude Code skills directory
mkdir -p ~/.claude/skills/docx-latex-convert
cp SKILL.md ~/.claude/skills/docx-latex-convert/
cp convert_latex_to_omml.py ~/.claude/skills/docx-latex-convert/
```

Or one-liner:

```bash
git clone https://github.com/Brise322/docx-latex-convert.git /tmp/dlc && \
  mkdir -p ~/.claude/skills/docx-latex-convert && \
  cp /tmp/dlc/SKILL.md ~/.claude/skills/docx-latex-convert/ && \
  cp /tmp/dlc/convert_latex_to_omml.py ~/.claude/skills/docx-latex-convert/ && \
  rm -rf /tmp/dlc
```

Then in Claude Code, use `/docx-latex-convert` or describe the task.

## How It Works 工作原理

```
┌─────────────┐    ┌──────────┐    ┌─────────┐    ┌──────────┐    ┌─────────────┐
│  Scan .docx │───▶│ Collect  │───▶│ pandoc  │───▶│ Extract  │───▶│ Inject OMML │
│  for $...$ │    │ unique   │    │ md→docx │    │ OMML XML │    │ back into   │
│  formulas   │    │ formulas │    │ (once)  │    │ elements │    │ original    │
└─────────────┘    └──────────┘    └─────────┘    └──────────┘    └─────────────┘
```

1. **Scan** — Regex extracts all `$...$` and `$$...$$` from every paragraph (body + tables + headers/footers)
2. **Collect** — Deduplicates formulas into a set
3. **Convert** — Writes all formulas into a single `.md` file, one `pandoc` call converts to `.docx` with OMML
4. **Extract** — Reads `<m:oMath>` / `<m:oMathPara>` elements from pandoc's output
5. **Inject** — Replaces formula text in the original document, preserving per-run formatting via a character-position-to-format map

## Safety 安全性

The script guarantees minimal impact on non-formula content:

| Preserved 保留 | Method 方式 |
|---|---|
| Paragraph properties (alignment, indent, spacing) | `pPr` element untouched |
| Per-run formatting (bold, italic, font, color) | Character-position format map rebuilds runs with original `rPr` |
| Bookmarks | `bookmarkStart` / `bookmarkEnd` elements untouched |
| Tables | Iterates all cell paragraphs |
| Headers / Footers | Iterates section headers and footers |
| Images, shapes, charts | Non-`w:r` elements untouched |

## Supported LaTeX 支持的 LaTeX 语法

Everything pandoc supports, including:

`\frac{}{}` `\sum` `\int` `\prod` `\lim` `\sqrt{}` `x^{n}` `x_{i}` `\alpha` `\beta` `\gamma` `\boldsymbol{}` `\mathbb{}` `\text{}` `\begin{cases}...\end{cases}` `\begin{pmatrix}...\end{pmatrix}` `\left( \right)` and more.

## Troubleshooting 常见问题

| Problem 问题 | Fix 解决 |
|---|---|
| `pandoc: command not found` | `brew install pandoc` or `apt install pandoc` |
| Formula stays as plain text | Check for unbalanced `$` or spaces after `$` |
| Complex formula renders incorrectly | Edit manually in Word after conversion |
| `\begin{cases}` not working | Use `$$...$$` (display mode) instead of `$...$` |

## License

MIT
