#!/usr/bin/env python3
# convert_latex_to_omml.py
"""将 .docx 中的 LaTeX 公式（$...$, $$...$$）转换为 Word 原生公式对象（OMML）

仅替换公式文本为 OMML 对象，保留：
- 段落属性（对齐、缩进、行距等）
- 每个 run 的字体格式（粗体/斜体/字号/颜色/下划线等）
- 表格结构和单元格内容
- 页眉页脚
- 书签（bookmarkStart/End）
- 非公式文本完全不动
"""

import re
import os
import sys
import subprocess
import tempfile
from copy import deepcopy
from docx import Document
from lxml import etree

MATH_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
XML_NS = 'http://www.w3.org/XML/1998/namespace'
NSMAP = {'m': MATH_NS, 'w': WORD_NS}


def find_formulas(text):
    """提取文本中所有 LaTeX 公式。返回 [(start, end, latex, is_display), ...]"""
    results = []

    for m in re.finditer(r'\$\$(.*?)\$\$', text, re.DOTALL):
        results.append((m.start(), m.end(), m.group(1).strip(), True))

    display_spans = [(r[0], r[1]) for r in results]
    for m in re.finditer(r'(?<!\$)\$(?!\$)(.*?)(?<!\$)\$(?!\$)', text):
        overlaps = any(s <= m.start() < e for s, e in display_spans)
        if not overlaps and m.group(1).strip():
            results.append((m.start(), m.end(), m.group(1).strip(), False))

    results.sort(key=lambda x: x[0])
    return results


def build_formula_cache(formulas_set):
    """用单次 pandoc 调用批量转换所有唯一公式为 OMML 元素"""
    if not formulas_set:
        return {}

    formula_list = sorted(formulas_set, key=lambda x: x[0])

    md_lines = []
    for latex, is_display in formula_list:
        if is_display:
            md_lines.append(f'$$\n{latex}\n$$')
        else:
            md_lines.append(f'${latex}$')
        md_lines.append('')

    md_content = '\n'.join(md_lines)

    md_fd, md_path = tempfile.mkstemp(suffix='.md')
    docx_fd, docx_path = tempfile.mkstemp(suffix='.docx')
    os.close(md_fd)
    os.close(docx_fd)

    try:
        with open(md_path, 'w', encoding='utf-8') as f:
            f.write(md_content)

        result = subprocess.run(
            ['pandoc', md_path, '-f', 'markdown', '-t', 'docx', '-o', docx_path],
            capture_output=True, text=True
        )

        if result.returncode != 0:
            print(f'pandoc error: {result.stderr}')
            return {}

        temp_doc = Document(docx_path)
        cache = {}
        formula_idx = 0

        for para in temp_doc.paragraphs:
            omath_paras = para._element.findall('.//m:oMathPara', NSMAP)
            omaths = para._element.findall('.//m:oMath', NSMAP)
            target = omath_paras[0] if omath_paras else (omaths[0] if omaths else None)

            if target is not None and formula_idx < len(formula_list):
                cache[formula_list[formula_idx]] = deepcopy(target)
                formula_idx += 1

        return cache
    finally:
        for p in (md_path, docx_path):
            try:
                os.unlink(p)
            except OSError:
                pass


def make_text_run(text, run_props=None):
    """创建一个 <w:r> 文本 run 元素"""
    r = etree.Element(f'{{{WORD_NS}}}r')
    if run_props is not None:
        r.append(deepcopy(run_props))
    t = etree.SubElement(r, f'{{{WORD_NS}}}t')
    t.text = text
    t.set(f'{{{XML_NS}}}space', 'preserve')
    return r


def get_run_format_map(para_element):
    """构建字符位置→格式映射表。

    遍历段落的直接子 run 元素，记录每段文本的字符范围及其格式属性。
    返回 [(char_start, char_end, rPr_copy), ...]
    """
    segments = []
    offset = 0
    for run in para_element.findall(f'{{{WORD_NS}}}r'):
        rPr = run.find(f'{{{WORD_NS}}}rPr')
        run_text = ''
        for t in run.findall(f'{{{WORD_NS}}}t'):
            run_text += (t.text or '')
        if run_text:
            rPr_copy = deepcopy(rPr) if rPr is not None else None
            segments.append((offset, offset + len(run_text), rPr_copy))
            offset += len(run_text)
    return segments


def create_formatted_runs(text, text_start, format_map):
    """按原始 run 格式边界切割文本，生成格式正确的 run 列表。

    对非公式文本，严格按原始 run 边界拆分，每段继承对应的 rPr。
    """
    if not text:
        return []

    text_end = text_start + len(text)
    runs = []

    for seg_start, seg_end, rPr in format_map:
        overlap_start = max(text_start, seg_start)
        overlap_end = min(text_end, seg_end)
        if overlap_start < overlap_end:
            chunk = text[overlap_start - text_start: overlap_end - text_start]
            runs.append(make_text_run(chunk, rPr))

    if not runs:
        runs.append(make_text_run(text))

    return runs


def process_paragraph(para, cache):
    """将段落中的 $...$ / $$...$$ 替换为 OMML 公式对象。

    保留策略：
    - pPr（段落属性）：不动
    - bookmarkStart/End：不动
    - 非公式文本：保留原始 run 格式（粗体/斜体/字号/颜色等）
    - 仅移除直接子 w:r 元素并重建

    Returns:
        None: 段落无公式
        (True, unconverted_count): 段落已处理
    """
    full_text = para.text
    formulas = find_formulas(full_text)
    if not formulas:
        return None

    elem = para._element
    format_map = get_run_format_map(elem)

    # 仅移除直接子 w:r 元素，保留 pPr / bookmarkStart / bookmarkEnd 等
    for run in list(elem.findall(f'{{{WORD_NS}}}r')):
        elem.remove(run)

    pos = 0
    unconverted = 0
    for start, end, latex, is_display in formulas:
        if pos < start:
            for r in create_formatted_runs(full_text[pos:start], pos, format_map):
                elem.append(r)

        key = (latex, is_display)
        if key in cache:
            elem.append(deepcopy(cache[key]))
        else:
            for r in create_formatted_runs(full_text[start:end], start, format_map):
                elem.append(r)
            unconverted += 1

        pos = end

    if pos < len(full_text):
        for r in create_formatted_runs(full_text[pos:], pos, format_map):
            elem.append(r)

    return True, unconverted


def iter_all_paragraphs(doc):
    """遍历文档所有段落：正文 + 表格 + 页眉页脚。去重防止合并单元格重复处理。"""
    seen = set()

    for para in doc.paragraphs:
        pid = id(para._element)
        if pid not in seen:
            seen.add(pid)
            yield para

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    pid = id(para._element)
                    if pid not in seen:
                        seen.add(pid)
                        yield para

    for section in doc.sections:
        for container in (section.header, section.footer):
            if container is not None and not container.is_linked_to_previous:
                for para in container.paragraphs:
                    pid = id(para._element)
                    if pid not in seen:
                        seen.add(pid)
                        yield para


def convert_docx_formulas(input_path, output_path=None):
    """主函数：转换 .docx 中所有 LaTeX 公式为 Word 公式对象。

    Args:
        input_path: 输入 .docx 路径
        output_path: 输出 .docx 路径。默认在原文件名后加 _公式版

    Returns:
        dict: 转换统计 {formulas, paragraphs, unconverted, output_path}
    """
    if output_path is None:
        base, ext = os.path.splitext(input_path)
        output_path = f'{base}_公式版{ext}'

    doc = Document(input_path)
    all_paragraphs = list(iter_all_paragraphs(doc))

    # 收集唯一公式
    all_formulas = set()
    para_with_formulas = 0
    for para in all_paragraphs:
        if '$' in para.text:
            found = find_formulas(para.text)
            if found:
                para_with_formulas += 1
                for _, _, latex, is_display in found:
                    all_formulas.add((latex, is_display))

    if not all_formulas:
        print('未找到任何 LaTeX 公式')
        return {'formulas': 0, 'paragraphs': 0, 'unconverted': 0, 'output_path': output_path}

    print(f'找到 {len(all_formulas)} 个唯一公式，分布在 {para_with_formulas} 个段落')

    # 批量转换
    print('通过 pandoc 批量转换...')
    cache = build_formula_cache(all_formulas)
    print(f'转换成功: {len(cache)}/{len(all_formulas)}')

    # 替换
    modified = 0
    total_unconverted = 0
    for para in all_paragraphs:
        if '$' in para.text:
            result = process_paragraph(para, cache)
            if result is not None:
                modified += 1
                total_unconverted += result[1]

    doc.save(output_path)
    print(f'已修改 {modified} 个段落，保存至: {output_path}')

    if total_unconverted > 0:
        print(f'警告: {total_unconverted} 个公式未能转换，已保留原文')

    return {
        'formulas': len(all_formulas),
        'paragraphs': modified,
        'unconverted': total_unconverted,
        'output_path': output_path,
    }


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print('用法: python3 convert_latex_to_omml.py input.docx [output.docx]')
        sys.exit(1)

    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else None

    if not os.path.exists(input_file):
        print(f'文件不存在: {input_file}')
        sys.exit(1)

    convert_docx_formulas(input_file, output_file)
