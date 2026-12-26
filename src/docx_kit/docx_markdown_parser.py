"""docx_kit.docx_markdown_parser — Word Markdown 块级文档与表格解析器

职责：
  - 流式解析 Markdown 块级语法（各级标题、有序/无序列表、引用块、段落与表格）
  - 自动应用段落对齐、首行缩进与法定段落小标题粗体强化
  - 统一暴露通用 Markdown 导出与最高法司法公文导出（门面与向后兼容）
"""

from __future__ import annotations

import re
from typing import Any

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor

from .docx_inline_parser import add_markdown_runs_to_paragraph
from .docx_judicial_parser import (
    parse_judicial_markdown_to_docx,
    sanitize_initial_headings,
)
from .docx_parse_helpers import (
    _HTML_ALIGN_TAG_PATTERN,
    _HTML_CLOSING_TAG_PATTERN,
    CLOSING_CUE_PATTERN,
    DATE_LINE_PATTERN,
    LEGAL_SECTION_SUBHEADING_PATTERN,
    POST_CUE_SIGNATURE_PATTERN,
    SIGNATURE_LINE_PATTERN,
    _apply_paragraph_alignment_and_indent,
    _apply_run_font,
    _clean_paragraph_text,
    _extract_alignment_from_line,
    add_table_to_doc,
    is_legal_closing_line,
    is_legal_section_subheading,
    normalize_legal_subheading_text,
)
from .docx_styles import resolve_effective_template
from .template_config import DocumentTemplateConfig


def parse_markdown_to_docx(
    doc: Any,
    content: str,
    tmpl: DocumentTemplateConfig | dict[str, Any] | None = None,
) -> None:
    """解析 Markdown 文档并渲染到 Word 中，全篇字体、字号与行距严格遵循模板配置。

    包含对标题、列表、表格、段落及引用块的流式处理，全面支持对齐方式与多级缩进。

    Args:
        doc (Document): python-docx 的 Document 对象实例。
        content (str): Markdown 格式的完整文本内容。
        tmpl: 可选文档模板配置，缺省时自动继承 doc 已配置的 Normal 样式。
    """
    cfg = resolve_effective_template(doc, tmpl)
    title_font = cfg.heading_font_family or cfg.font_family
    cleaned_content = sanitize_initial_headings(content)
    lines = cleaned_content.split("\n")
    i = 0
    active_block_align: str | None = None
    after_closing_cue: bool = False

    while i < len(lines):
        raw_line = lines[i]
        line = raw_line.strip()
        if not line or line.startswith("---") or line.startswith("***"):
            i += 1
            continue

        # 1. 提取 HTML 对齐指令与当前行有效内容
        line_align, line, active_block_align = _extract_alignment_from_line(
            line, active_block_align
        )
        if not line:
            i += 1
            continue

        # 2. 表格解析
        if "|" in line and i + 1 < len(lines) and "|" in lines[i + 1].strip():
            next_line_stripped = lines[i + 1].strip()
            if re.match(r"^[|\s\-:]+$", next_line_stripped) and "-" in next_line_stripped:
                table_lines = []
                while i < len(lines) and "|" in lines[i].strip():
                    table_lines.append(lines[i].strip())
                    i += 1
                if len(table_lines) >= 2:
                    add_table_to_doc(doc, table_lines, tmpl=cfg)
                continue

        # 3. 计算多级列表缩进层级
        leading_spaces = len(raw_line) - len(raw_line.lstrip(" \t"))
        indent_level = min(leading_spaces // 2, 4)

        # 4. 判断是否触发文末落款区
        if CLOSING_CUE_PATTERN.match(line):
            after_closing_cue = True

        # 5. 元素分类与渲染
        if line.startswith("# "):
            text = _clean_paragraph_text(line[2:], has_first_line_indent=False).strip()
            p = doc.add_heading("", level=1)
            if line_align == "right":
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            elif line_align == "left":
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.line_spacing = cfg.line_spacing
            add_markdown_runs_to_paragraph(p, text, tmpl=cfg)
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(cfg.h1_font_size_pt)
                _apply_run_font(run, title_font)
        elif line.startswith("## "):
            text = line[3:].strip()
            is_subheading = is_legal_section_subheading(text)
            if is_subheading:
                text = normalize_legal_subheading_text(text).strip("*")
            effective_align = line_align or ("center" if is_subheading else None)
            p = doc.add_heading("", level=2)
            if effective_align == "center":
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Pt(0)
            elif effective_align == "right":
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.line_spacing = cfg.line_spacing
            add_markdown_runs_to_paragraph(p, text, tmpl=cfg)
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(cfg.h2_font_size_pt)
                _apply_run_font(run, cfg.font_family)
        elif line.startswith("### "):
            text = line[4:].strip()
            is_subheading = is_legal_section_subheading(text)
            if is_subheading:
                text = normalize_legal_subheading_text(text).strip("*")
            effective_align = line_align or ("center" if is_subheading else None)
            p = doc.add_heading("", level=3)
            if effective_align == "center":
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Pt(0)
            elif effective_align == "right":
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.line_spacing = cfg.line_spacing
            add_markdown_runs_to_paragraph(p, text, tmpl=cfg)
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(cfg.h3_font_size_pt)
                _apply_run_font(run, cfg.font_family)
        elif line.startswith("#### "):
            text = line[5:].strip()
            is_subheading = is_legal_section_subheading(text)
            if is_subheading:
                text = normalize_legal_subheading_text(text).strip("*")
            effective_align = line_align or ("center" if is_subheading else None)
            p = doc.add_heading("", level=4)
            if effective_align == "center":
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Pt(0)
            elif effective_align == "right":
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.line_spacing = cfg.line_spacing
            add_markdown_runs_to_paragraph(p, text, tmpl=cfg)
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(cfg.body_font_size_pt)
                _apply_run_font(run, cfg.font_family)
        elif line.startswith(("- ", "* ", "+ ")):
            clean_text = re.sub(r"^[-*+]\s+", "", line).strip()
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.first_line_indent = Pt(0)
            if indent_level > 0:
                p.paragraph_format.left_indent = Pt(18 * (indent_level + 1))
            p.paragraph_format.line_spacing = cfg.line_spacing
            add_markdown_runs_to_paragraph(p, clean_text, tmpl=cfg)
            for run in p.runs:
                run.font.size = Pt(cfg.body_font_size_pt)
                _apply_run_font(run, cfg.font_family)
        elif re.match(r"^\d+\.\s+", line):
            match = re.match(r"^(\d+\.\s+)(.*)", line)
            clean_text = match.group(2).strip() if match else line
            p = doc.add_paragraph(style="List Number")
            p.paragraph_format.first_line_indent = Pt(0)
            if indent_level > 0:
                p.paragraph_format.left_indent = Pt(18 * (indent_level + 1))
            p.paragraph_format.line_spacing = cfg.line_spacing
            add_markdown_runs_to_paragraph(p, clean_text, tmpl=cfg)
            for run in p.runs:
                run.font.size = Pt(cfg.body_font_size_pt)
                _apply_run_font(run, cfg.font_family)
        elif line.startswith(">"):
            clean_text = re.sub(r"^>\s*", "", line).strip()
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(18)
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = cfg.line_spacing
            add_markdown_runs_to_paragraph(p, clean_text, tmpl=cfg)
            for run in p.runs:
                run.font.size = Pt(cfg.body_font_size_pt)
                _apply_run_font(run, cfg.font_family)
                run.italic = True
                run.font.color.rgb = RGBColor(100, 100, 100)
        else:
            p = doc.add_paragraph()
            is_closing = is_legal_closing_line(line, after_closing_cue=after_closing_cue)
            body_size = cfg.body_font_size_pt
            is_subheading = is_legal_section_subheading(line)
            effective_align = "center" if is_subheading else line_align
            _apply_paragraph_alignment_and_indent(
                p,
                line_align=effective_align,
                is_closing=is_closing,
                body_font_size_pt=body_size,
                default_indent=not is_subheading,
            )
            p.paragraph_format.line_spacing = cfg.line_spacing
            has_indent = bool(p.paragraph_format.first_line_indent and p.paragraph_format.first_line_indent.pt > 0)
            clean_line = _clean_paragraph_text(line, has_indent)
            if is_subheading:
                clean_line = normalize_legal_subheading_text(clean_line)
            add_markdown_runs_to_paragraph(p, clean_line, tmpl=cfg)
            for run in p.runs:
                run.font.size = Pt(body_size)
                _apply_run_font(run, cfg.font_family)
                if is_subheading:
                    run.bold = True
            p.paragraph_format.space_after = Pt(6)
        i += 1


__all__ = [
    "CLOSING_CUE_PATTERN",
    "DATE_LINE_PATTERN",
    "LEGAL_SECTION_SUBHEADING_PATTERN",
    "POST_CUE_SIGNATURE_PATTERN",
    "SIGNATURE_LINE_PATTERN",
    "_HTML_ALIGN_TAG_PATTERN",
    "_HTML_CLOSING_TAG_PATTERN",
    "_apply_paragraph_alignment_and_indent",
    "_apply_run_font",
    "_clean_paragraph_text",
    "_extract_alignment_from_line",
    "add_table_to_doc",
    "is_legal_closing_line",
    "is_legal_section_subheading",
    "parse_judicial_markdown_to_docx",
    "parse_markdown_to_docx",
    "sanitize_initial_headings",
]
