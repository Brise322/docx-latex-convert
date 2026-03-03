---
name: "docx-latex-convert"
description: "Use when a .docx file contains LaTeX formulas as plain text ($...$ or $$...$$) that need to be converted to native Word equation objects (OMML). Symptoms include dollar signs around math expressions, formulas not rendering in Word, or user requesting formula conversion."
---

# LaTeX to Word Equation Converter

## Overview

Converts plain-text LaTeX formulas (`$...$` inline, `$$...$$` display) in .docx files to native Word equation objects (OMML). Uses pandoc as the conversion engine: LaTeX → docx → extract OMML XML → inject back into original document.

## When to use
- User has a .docx with `$...$` or `$$...$$` plain text formulas.
- Formulas appear as raw text instead of rendered equations in Word.
- User asks to "convert formulas", "fix math", or "make equations work in Word".

## When NOT to use
- Document is .tex or .md: just use `pandoc input.md -o output.docx` directly.
- Formulas are already OMML objects: no conversion needed.
- User wants to create a new document from scratch: use the `doc` skill instead.

## Quick Reference

| Formula Type | Syntax | OMML Element | Example |
|---|---|---|---|
| Inline | `$E=mc^2$` | `<m:oMath>` | Mixed with text in paragraph |
| Display | `$$\sum_{i=0}^{n} x_i$$` | `<m:oMathPara>` | Standalone centered equation |

## Workflow

1. Confirm the .docx file path with the user.
2. Run the conversion script:
   ```bash
   python3 convert_latex_to_omml.py input.docx [output.docx]
   ```
3. If output path is omitted, appends `_公式版` to the input filename.
4. Report the conversion stats (formula count, success rate).
5. Ask user to open the output in Word to verify.

## How It Works

1. **Scan**: Regex finds all `$...$` and `$$...$$` in paragraph text (body + tables + headers/footers).
2. **Batch**: Collects unique formulas, writes them into one markdown file.
3. **Convert**: Single `pandoc` call converts markdown to docx with OMML equations.
4. **Extract**: Reads OMML elements from pandoc output.
5. **Inject**: Replaces formula text in original document with OMML, preserving surrounding text formatting and paragraph properties.

Key design: pandoc is called **once** for all formulas, so even 100+ formulas convert in seconds.

## Safety Guarantees

The script only modifies `w:r` (run) elements that contain formula text. It preserves:
- Paragraph properties (alignment, indentation, spacing)
- Per-run formatting (bold, italic, font size, color, underline)
- Bookmarks (bookmarkStart/End)
- Table structure and cell content
- Headers and footers
- Images and other non-text elements

## Dependencies

```bash
brew install pandoc
pip3 install python-docx lxml
```

## Common Issues

| Problem | Cause | Fix |
|---|---|---|
| `pandoc: command not found` | Not installed | `brew install pandoc` |
| Formula stays as text | Malformed `$` delimiters | Check for unbalanced `$` or extra spaces |
| Complex formula renders wrong | pandoc LaTeX limitation | Edit manually in Word after conversion |
| `\begin{cases}` not working | Needs display mode | Use `$$...$$` for cases/matrix environments |

## Supported LaTeX

Pandoc handles most standard LaTeX math: subscripts, superscripts, fractions, summations, integrals, Greek letters, `\boldsymbol`, `\mathbb`, `\text{}`, matrices, cases environments, and more. See [pandoc LaTeX math docs](https://pandoc.org/MANUAL.html#math) for full support.
