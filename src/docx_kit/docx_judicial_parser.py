"""docx_kit.docx_judicial_parser — Word 最高人民法院司法诉讼公文 Markdown 解析器

职责：
  - 清洗与去重 Markdown 文档开头的草稿冗余标题
  - 按照司法公文排版规范（字号字阶、黑体/楷体层级、仿宋正文、首行缩进、落款右对齐）渲染 Markdown
"""

from __future__ import annotations

import re
from typing import Any

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor

from .docx_inline_parser import add_markdown_runs_to_paragraph
from .docx_parse_helpers import (
    CLOSING_CUE_PATTERN,
    _apply_paragraph_alignment_and_indent,
    _apply_run_font,
    _clean_paragraph_text,
    _extract_alignment_from_line,
    add_table_to_doc,
    is_legal_closing_line,
    is_legal_section_subheading,
    normalize_legal_subheading_text,
)
from .template_config import (
    DocumentTemplateConfig,
    get_judicial_document_template,
)



def _strip_trailing_period(paragraph: Any) -> None:
    """剥离标题末尾句号（诉讼文书标题不带句读）。"""
    runs = [run for run in paragraph.runs if run.text]
    if runs and runs[-1].text.endswith(("。", ".")):
        runs[-1].text = runs[-1].text[:-1]


def sanitize_initial_headings(content: str) -> str:
    """清洗与去重 Markdown 文档开头的重复/草稿冗余标题。

    用于清理以下异常形态：
    1. 若文首第一个标题包含「- AI 建议」或「- AI分析建议」，而后续紧随正式文书标题，自动丢弃草稿冗余标题；
    2. 若文首连续出现两个相同或高度相似的一级标题（如两个「民事起诉状」），自动去重保留唯一正式标题。
    """
    if not content or not content.strip():
        return content

    lines = content.split("\n")
    heading_indices: list[tuple[int, str]] = []
    in_center = False

    for idx, raw_line in enumerate(lines):
        line = raw_line.strip()
        if not line:
            continue

        if "<div" in line.lower() and 'align="center"' in line.lower():
            in_center = True
            clean = re.sub(r"</?[^>]+>", "", line)
            clean = re.sub(r"^[#\s]+", "", clean).strip()
            if clean:
                heading_indices.append((idx, clean))
                if len(heading_indices) >= 2:
                    break
            continue

        if "</div>" in line.lower():
            in_center = False
            clean = re.sub(r"</?[^>]+>", "", line)
            clean = re.sub(r"^[#\s]+", "", clean).strip()
            if clean:
                heading_indices.append((idx, clean))
                if len(heading_indices) >= 2:
                    break
            continue

        clean = re.sub(r"</?[^>]+>", "", line)
        clean = re.sub(r"^[#\s]+", "", clean).strip()

        if line.startswith("# ") or "<h1" in line.lower() or (in_center and len(clean) <= 25):
            heading_indices.append((idx, clean))
            if len(heading_indices) >= 2:
                break
        elif len(heading_indices) == 1 and not line.startswith("<div") and not line.startswith("</div>"):
            if any(kw in line for kw in ("原告", "被告", "申请人", "被申请人", "上诉人", "被上诉人", "**")):
                break

    if len(heading_indices) >= 2:
        idx1, title1 = heading_indices[0]
        idx2, title2 = heading_indices[1]

        # 规则 1: 第一个标题包含 AI建议/AI分析建议 伪标题，直接剥离
        if re.search(r"AI\s*(?:分析)?建议", title1):
            del lines[idx1]
            return "\n".join(lines)

        # 规则 2: 两个标题文本完全相同（例如重复的一级大标题“民事起诉状”），去重保留一个
        clean1 = re.sub(r"[#\s\-_]+", "", title1)
        clean2 = re.sub(r"[#\s\-_]+", "", title2)
        if clean1 and clean1 == clean2:
            del lines[idx1]
            return "\n".join(lines)

    return content


def parse_judicial_markdown_to_docx(
    doc: Any,
    content: str,
    tmpl: DocumentTemplateConfig | dict[str, Any] | None = None,
) -> None:
    """按最高人民法院民事诉讼司法公文规范解析 Markdown 块级文档并渲染至 Word 文档。

    排版规范：
    1. 标题层级与字体：
       - 主标题 (# 标题)：小二号（18pt）标宋加粗居中对齐，段前 12pt，段后 12pt；
       - 一级结构标题 (## 标题)：三号（16pt）黑体加粗，首行缩进 2 字符，段前 6pt，段后 6pt；
       - 二级结构标题 (### 标题)：三号（16pt）楷体加粗，首行缩进 2 字符，段前 3pt，段后 3pt；
       - 其余标题 (#### 标题)：三号（16pt）加粗；
    2. 正文段落：
       - 三号（16pt）仿宋_GB2312（或用户自定义）；
       - 首行缩进 2 字符（居中/居右/落款自动清零）；
       - 行距 1.35 倍，段后 3pt；
    3. 表格与列表：
       - 支持 Markdown 复杂表格排版与多级嵌套列表。

    Args:
        doc (Document): python-docx 的 Document 对象实例。
        content (str): Markdown 格式文本内容。
        tmpl: 文档模板配置对象或用户偏好字典。
    """
    cfg = get_judicial_document_template(tmpl)
    use_real_styles = bool(cfg.genre_preset)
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

        # 5. 元素分类与渲染（全篇统一跟随主字体，以字号与加粗区分层级）
        title_font = cfg.heading_font_family or cfg.font_family
        if line.startswith("# "):
            text = _clean_paragraph_text(line[2:], has_first_line_indent=False).strip()
            p = doc.add_heading("", level=0) if use_real_styles else doc.add_paragraph()
            if line_align == "right":
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            elif line_align == "left":
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(12)
            p.paragraph_format.line_spacing = cfg.line_spacing
            add_markdown_runs_to_paragraph(p, text, tmpl=cfg)
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(cfg.h1_font_size_pt)
                _apply_run_font(run, title_font)
            if use_real_styles:
                _strip_trailing_period(p)
        elif line.startswith("## "):
            text = line[3:].strip()
            is_subheading = is_legal_section_subheading(text)
            if is_subheading:
                text = normalize_legal_subheading_text(text).strip("*")
            effective_align = line_align or ("center" if is_subheading else None)
            p = doc.add_heading("", level=1) if use_real_styles else doc.add_paragraph()
            if effective_align == "center":
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Pt(0)
            elif effective_align == "right":
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.paragraph_format.first_line_indent = Pt(0)
            else:
                p.paragraph_format.first_line_indent = Pt(cfg.body_font_size_pt * 2)
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = cfg.line_spacing
            add_markdown_runs_to_paragraph(p, text, tmpl=cfg)
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(cfg.h2_font_size_pt)
                _apply_run_font(run, cfg.font_family)
            if use_real_styles:
                _strip_trailing_period(p)
        elif line.startswith("### "):
            text = line[4:].strip()
            is_subheading = is_legal_section_subheading(text)
            if is_subheading:
                text = normalize_legal_subheading_text(text).strip("*")
            effective_align = line_align or ("center" if is_subheading else None)
            p = doc.add_heading("", level=2) if use_real_styles else doc.add_paragraph()
            if effective_align == "center":
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Pt(0)
            elif effective_align == "right":
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.paragraph_format.first_line_indent = Pt(0)
            else:
                p.paragraph_format.first_line_indent = Pt(cfg.body_font_size_pt * 2)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = cfg.line_spacing
            add_markdown_runs_to_paragraph(p, text, tmpl=cfg)
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(cfg.h3_font_size_pt)
                _apply_run_font(run, cfg.font_family)
            if use_real_styles:
                _strip_trailing_period(p)
        elif line.startswith("#### "):
            text = line[5:].strip()
            is_subheading = is_legal_section_subheading(text)
            if is_subheading:
                text = normalize_legal_subheading_text(text).strip("*")
            effective_align = line_align or ("center" if is_subheading else None)
            p = doc.add_heading("", level=3) if use_real_styles else doc.add_paragraph()
            if effective_align == "center":
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Pt(0)
            elif effective_align == "right":
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.paragraph_format.first_line_indent = Pt(0)
            else:
                p.paragraph_format.first_line_indent = Pt(cfg.body_font_size_pt * 2)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = cfg.line_spacing
            add_markdown_runs_to_paragraph(p, text, tmpl=cfg)
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(cfg.body_font_size_pt)
                _apply_run_font(run, cfg.font_family)
            if use_real_styles:
                _strip_trailing_period(p)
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
            is_subheading = is_legal_section_subheading(line)
            effective_align = "center" if is_subheading else line_align
            _apply_paragraph_alignment_and_indent(
                p,
                line_align=effective_align,
                is_closing=is_closing,
                body_font_size_pt=cfg.body_font_size_pt,
                default_indent=not is_subheading,
            )
            p.paragraph_format.line_spacing = cfg.line_spacing
            p.paragraph_format.space_after = Pt(3)
            has_indent = bool(p.paragraph_format.first_line_indent and p.paragraph_format.first_line_indent.pt > 0)
            clean_line = _clean_paragraph_text(line, has_indent)
            if is_subheading:
                clean_line = normalize_legal_subheading_text(clean_line)
            add_markdown_runs_to_paragraph(p, clean_line, tmpl=cfg)
            for run in p.runs:
                run.font.size = Pt(cfg.body_font_size_pt)
                _apply_run_font(run, cfg.font_family)
                if is_subheading:
                    run.bold = True
        i += 1


__all__ = [
    "parse_judicial_markdown_to_docx",
    "sanitize_initial_headings",
]
