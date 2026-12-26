"""
docx_kit.docx_tiptap_parser — Word Tiptap 富文本 JSON AST 解析器

职责：递归解析 Tiptap JSON 节点树（doc/heading/paragraph/blockquote/list/table 等），应用行内 marks 与批注，并执行表格智能列宽与版心保护排版。
"""
from dataclasses import replace
import logging
from typing import Any

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.shared import Pt, RGBColor
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

try:
    from configs import logger
except ImportError:
    logger = logging.getLogger("docx_kit.tiptap_parser")
from .docx_inline_parser import flush_active_comment, get_document
from .docx_parse_helpers import is_legal_section_subheading
from .docx_styles import resolve_effective_template, set_font, set_font_run
from .template_config import DOCUMENT_TEMPLATE_CONFIG as _TMPL
from .template_config import DocumentTemplateConfig


def _apply_tiptap_alignment_and_indent(
    p: Any,
    attrs: dict[str, Any],
    body_font_size_pt: float = _TMPL.body_font_size_pt,
) -> None:
    """提取并应用 Tiptap JSON 节点中的对齐方式与缩进。"""
    if not attrs:
        return

    # 1. 对齐方式解析（支持 textAlign, alignment, align）
    raw_align = (
        attrs.get("textAlign")
        or attrs.get("alignment")
        or attrs.get("align")
        or ""
    ).lower()
    if raw_align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Pt(0)
    elif raw_align == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.first_line_indent = Pt(0)
    elif raw_align == "justify":
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    elif raw_align == "left":
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.first_line_indent = Pt(0)

    # 2. 左缩进级别解析（Tiptap Indent 扩展: indent: 1, 2, 3...）
    raw_indent = attrs.get("indent")
    if raw_indent is not None:
        try:
            indent_level = int(raw_indent)
            if indent_level > 0:
                p.paragraph_format.left_indent = Pt(indent_level * 20)
        except (ValueError, TypeError):
            pass

    # 3. 首行缩进解析（firstLineIndent / textIndent）
    raw_first_line = attrs.get("firstLineIndent") or attrs.get("textIndent")
    if raw_first_line is not None:
        try:
            if isinstance(raw_first_line, (int, float)):
                p.paragraph_format.first_line_indent = Pt(float(raw_first_line))
            elif isinstance(raw_first_line, str) and raw_first_line.endswith("em"):
                em_val = float(raw_first_line.rstrip("em"))
                p.paragraph_format.first_line_indent = Pt(em_val * body_font_size_pt)
            elif isinstance(raw_first_line, str) and raw_first_line.endswith("pt"):
                pt_val = float(raw_first_line.rstrip("pt"))
                p.paragraph_format.first_line_indent = Pt(pt_val)
        except (ValueError, TypeError):
            pass


def _strip_trailing_empty_paragraphs(doc: Any) -> None:
    """移除正文尾部多余空段落（避免导出件尾页空白与落款错位）。"""
    body = getattr(doc, "_body", None)
    if body is None:
        return
    paragraphs = list(doc.paragraphs)
    for paragraph in reversed(paragraphs):
        if paragraph.text.strip():
            break
        element = paragraph._element
        parent = element.getparent()
        if parent is not None:
            parent.remove(element)


def _strip_heading_period(paragraph: Any) -> None:
    """剥离标题末尾句号（诉讼文书标题不带句读）。"""
    runs = [run for run in paragraph.runs if run.text]
    if not runs:
        return
    if not runs[-1].text.endswith("。") and not runs[-1].text.endswith("."):
        return
    runs[-1].text = runs[-1].text[:-1]


def _apply_break_run(paragraph: Any, cfg: Any) -> None:
    """在段落中插入一个软换行（`<w:br/>`，对应 Tiptap hardBreak）。"""
    run = paragraph.add_run()
    run.add_break()
    set_font_run(run, cfg)


def _add_horizontal_rule(doc: Any) -> None:
    """渲染一条横向分割线（空段落 + 底边框）。"""
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    paragraph = doc.add_paragraph()
    p_pr = paragraph._p.get_or_add_pPr()
    p_pr.append(
        parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            '<w:bottom w:val="single" w:sz="6" w:space="1" w:color="999999"/>'
            "</w:pBdr>"
        )
    )


def _render_code_block(doc: Any, node: dict[str, Any], cfg: Any) -> None:
    """渲染代码块（等宽字体 + 浅灰底纹）。"""
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.first_line_indent = Pt(0)
    p_pr = paragraph._p.get_or_add_pPr()
    p_pr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="F5F5F5" w:val="clear"/>'))
    text = "".join(
        str(child.get("text") or "")
        for child in node.get("content", [])
        if isinstance(child, dict)
    )
    run = paragraph.add_run(text)
    run.font.name = "Consolas"
    run.font.size = Pt(cfg.body_font_size_pt - 1)
    set_font_run(run, cfg)
    run.font.name = "Consolas"


def parse_json_to_docx(
    parent_doc: Any,
    node: Any,
    state: Any = None,
    tmpl: DocumentTemplateConfig | dict[str, Any] | None = None,
) -> None:
    """解析 Tiptap JSON 节点并递归渲染到 Word 文档中（字体/字号/行距遵循模板配置）。

    Args:
        parent_doc (Any): 父级 Document、Paragraph 或 Cell 对象。
        node (Any): Tiptap JSON 格式节点数据。
        state (Any, optional): 批注与模板状态收集器，默认为 None。
        tmpl: 可选文档模板配置，缺省时继承 doc Normal 样式配置。
    """
    if state is None:
        state = {
            "comments": [],
            "active_comment_text": None,
            "active_comment_runs": [],
        }

    cfg = state.get("_tmpl")
    if cfg is None or tmpl is not None:
        cfg = resolve_effective_template(parent_doc, tmpl)
        state["_tmpl"] = cfg

    node_type = node.get("type")
    content = node.get("content", [])
    attrs = node.get("attrs", {})

    if node_type == "doc":
        for child in content:
            parse_json_to_docx(parent_doc, child, state, cfg)
        _strip_trailing_empty_paragraphs(parent_doc)

    elif node_type == "heading":
        level = attrs.get("level", 1)
        p = parent_doc.add_heading("", level=level)
        p.paragraph_format.line_spacing = cfg.line_spacing
        if state.get("judicial_layout") and not (
            attrs.get("textAlign") or attrs.get("alignment") or attrs.get("align")
        ):
            plain_heading = "".join(
                str(c.get("text") or "") for c in content if isinstance(c, dict) and c.get("type") == "text"
            ).strip()
            if level == 1 or (level >= 2 and is_legal_section_subheading(plain_heading)):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Pt(0)
        _apply_tiptap_alignment_and_indent(p, attrs, body_font_size_pt=cfg.body_font_size_pt)
        for child in content:
            parse_json_to_docx(p, child, state, cfg)
        heading_font = (cfg.heading_font_family or cfg.font_family) if level == 1 else cfg.font_family
        heading_sizes = {
            1: cfg.h1_font_size_pt,
            2: cfg.h2_font_size_pt,
            3: cfg.h3_font_size_pt,
        }
        target_sz = heading_sizes.get(level, cfg.body_font_size_pt)
        set_font(p, replace(cfg, font_family=heading_font) if hasattr(cfg, "__dataclass_fields__") else cfg)
        for run in p.runs:
            run.bold = True
            run.font.size = Pt(target_sz)
        _strip_heading_period(p)

    elif node_type == "blockquote":
        for child in content:
            p = parent_doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(20)
            p.paragraph_format.line_spacing = cfg.line_spacing
            _apply_tiptap_alignment_and_indent(p, child.get("attrs", {}), body_font_size_pt=cfg.body_font_size_pt)
            para_state = {
                "comments": [],
                "is_blockquote": True,
                "active_comment_text": None,
                "active_comment_runs": [],
                "_tmpl": cfg,
            }
            for item in child.get("content", []):
                parse_json_to_docx(p, item, para_state, cfg)

            # 结算可能遗留的最后一个批注
            doc = get_document(p)
            flush_active_comment(para_state, doc)

            if para_state["comments"]:
                for comment_text in para_state["comments"]:  # type: ignore[attr-defined]
                    run = p.add_run(f" 【批注：{comment_text}】")
                    run.font.color.rgb = RGBColor(255, 0, 0)
                    set_font_run(run, cfg)

            set_font(p, cfg)
            for run in p.runs:
                run.font.size = Pt(cfg.body_font_size_pt)
            p.paragraph_format.space_after = Pt(6)

    elif node_type == "paragraph":
        p = parent_doc.add_paragraph()
        p.paragraph_format.line_spacing = cfg.line_spacing
        plain_para = "".join(
            str(c.get("text") or "") for c in content if isinstance(c, dict) and c.get("type") == "text"
        ).strip()
        is_subheading = bool(
            state.get("judicial_layout")
            and not isinstance(parent_doc, type(None))
            and hasattr(parent_doc, "styles")
            and is_legal_section_subheading(plain_para)
        )
        has_explicit_align = bool(attrs.get("textAlign") or attrs.get("alignment") or attrs.get("align"))
        if is_subheading and not has_explicit_align:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Pt(0)
        elif (
            state.get("judicial_layout")
            and not has_explicit_align
            and attrs.get("firstLineIndent") is None
            and attrs.get("textIndent") is None
        ):
            p.paragraph_format.first_line_indent = Pt(cfg.body_font_size_pt * 2)
        _apply_tiptap_alignment_and_indent(p, attrs, body_font_size_pt=cfg.body_font_size_pt)
        paragraph_comments: list[str] = []
        para_state = {
            "comments": paragraph_comments,
            "active_comment_text": None,
            "active_comment_runs": [],
            "_tmpl": cfg,
        }
        for child in content:
            parse_json_to_docx(p, child, para_state, cfg)

        # 结算可能遗留的最后一个批注
        doc = get_document(p)
        flush_active_comment(para_state, doc)

        if paragraph_comments:
            for comment_text in paragraph_comments:
                run = p.add_run(f" 【批注：{comment_text}】")
                run.font.color.rgb = RGBColor(255, 0, 0)
                set_font_run(run, cfg)

        set_font(p, cfg)
        for run in p.runs:
            run.font.size = Pt(cfg.body_font_size_pt)
            if is_subheading:
                run.bold = True
        p.paragraph_format.space_after = Pt(6)

    elif node_type == "text":
        text = node.get("text", "")
        if not text:
            return
        run = parent_doc.add_run(text)
        marks = node.get("marks", [])
        has_comment_mark = False
        comment_text = ""

        for mark in marks:
            m_type = mark.get("type")
            m_attrs = mark.get("attrs", {})

            if m_type == "bold":
                run.bold = True
            elif m_type == "italic":
                run.italic = True
            elif m_type == "underline":
                run.underline = True
            elif m_type == "strike":
                run.strike = True
            elif m_type == "textStyle":
                # Tiptap TextStyle 子扩展：颜色（前端 color 扩展会同时下发 textStyle.color）
                color_hex = str(m_attrs.get("color") or "").lstrip("#")
                if len(color_hex) == 6:
                    try:
                        run.font.color.rgb = RGBColor(
                            int(color_hex[0:2], 16),
                            int(color_hex[2:4], 16),
                            int(color_hex[4:6], 16),
                        )
                    except ValueError:
                        pass
            elif m_type == "link":
                run.underline = True
                run.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)
                href = str(m_attrs.get("href") or "").strip()
                if href:
                    paragraph = run._parent
                    r_id = paragraph.part.relate_to(href, RT.HYPERLINK, is_external=True)
                    hyperlink = OxmlElement("w:hyperlink")
                    hyperlink.set(qn("r:id"), r_id)
                    hyperlink.append(run._element)
                    paragraph._p.append(hyperlink)
            elif m_type == "code":
                run.font.name = "Consolas"
            elif m_type == "color":
                color_hex = m_attrs.get("color", "#000000").lstrip("#")
                if len(color_hex) == 6:
                    r = int(color_hex[0:2], 16)
                    g = int(color_hex[2:4], 16)
                    b = int(color_hex[4:6], 16)
                    run.font.color.rgb = RGBColor(r, g, b)
            elif m_type == "comment":
                comment_text = m_attrs.get("text", "")
                if comment_text:
                    has_comment_mark = True
                    run.font.highlight_color = WD_COLOR_INDEX.YELLOW

        set_font_run(run, cfg)

        # 原生批注的合并与绑定逻辑
        doc = get_document(parent_doc)
        if has_comment_mark:
            active_text = state.get("active_comment_text")
            if active_text == comment_text:
                if "active_comment_runs" not in state:
                    state["active_comment_runs"] = []
                state["active_comment_runs"].append(run)
            else:
                flush_active_comment(state, doc)
                state["active_comment_text"] = comment_text
                state["active_comment_runs"] = [run]
        else:
            flush_active_comment(state, doc)

    elif node_type == "hardBreak":
        if hasattr(parent_doc, "add_run"):
            _apply_break_run(parent_doc, cfg)

    elif node_type == "horizontalRule":
        target = get_document(parent_doc)
        if target is not None:
            _add_horizontal_rule(target)

    elif node_type == "codeBlock":
        target = get_document(parent_doc)
        if target is not None:
            _render_code_block(target, node, cfg)

    elif node_type in ["bulletList", "orderedList"]:
        style = "List Bullet" if node_type == "bulletList" else "List Number"
        list_level = state.get("list_level", 0)
        for list_item in content:
            for child in list_item.get("content", []):
                child_type = child.get("type")
                if child_type in ["bulletList", "orderedList"]:
                    # 递归处理嵌套子列表，层级递增
                    sub_state = dict(state)
                    sub_state["list_level"] = list_level + 1
                    parse_json_to_docx(parent_doc, child, sub_state, cfg)
                    continue

                p = parent_doc.add_paragraph(style=style)
                p.paragraph_format.first_line_indent = Pt(0)
                p.paragraph_format.line_spacing = cfg.line_spacing
                if list_level > 0:
                    p.paragraph_format.left_indent = Pt(18 * (list_level + 1))
                _apply_tiptap_alignment_and_indent(p, child.get("attrs", {}), body_font_size_pt=cfg.body_font_size_pt)

                para_state = {
                    "comments": [],
                    "active_comment_text": None,
                    "active_comment_runs": [],
                    "_tmpl": cfg,
                }
                for item_child in child.get("content", []):
                    parse_json_to_docx(p, item_child, para_state, cfg)

                # 结算可能遗留的最后一个批注
                doc = get_document(p)
                flush_active_comment(para_state, doc)

                if para_state["comments"]:
                    for comment_text in para_state["comments"]:  # type: ignore[attr-defined]
                        run = p.add_run(f" 【批注：{comment_text}】")
                        run.font.color.rgb = RGBColor(255, 0, 0)
                        set_font_run(run, cfg)
                set_font(p, cfg)
                for run in p.runs:
                    run.font.size = Pt(cfg.body_font_size_pt)

    elif node_type == "table":
        rows = content
        if not rows:
            return
        from .docx_table_merge import (
            build_table_grid,
            clear_cell_paragraphs,
            merge_grid_cells,
        )

        rows = [r for r in rows if isinstance(r, dict)]
        grid = build_table_grid(rows)
        num_rows = len(rows)
        if not num_rows:
            return
        num_cols = max(1, grid.width)

        table = parent_doc.add_table(rows=num_rows, cols=num_cols)
        table.style = "Table Grid"
        merge_grid_cells(table, grid)

        colwidth = attrs.get("colwidth")

        for r_idx in range(num_rows):
            for placement in grid.placements:
                if placement.row != r_idx:
                    continue
                c_idx = placement.col
                cell_node = placement.node
                cell = table.cell(r_idx, c_idx)
                clear_cell_paragraphs(cell)
                for cell_child in cell_node.get("content", []):
                    if len(cell.paragraphs) == 1 and not cell.paragraphs[0].text:
                        p = cell.paragraphs[0]
                    else:
                        p = cell.add_paragraph()

                    para_state = {
                        "comments": [],
                        "active_comment_text": None,
                        "active_comment_runs": [],
                        "_tmpl": cfg,
                    }
                    for item in cell_child.get("content", []):
                        parse_json_to_docx(p, item, para_state, cfg)

                    # 结算可能遗留的最后一个批注
                    doc = get_document(p)
                    flush_active_comment(para_state, doc)

                    if para_state["comments"]:
                        for comment_text in para_state["comments"]:  # type: ignore[attr-defined]
                            run = p.add_run(f" 【批注：{comment_text}】")
                            run.font.color.rgb = RGBColor(255, 0, 0)
                            set_font_run(run, cfg)

                    set_font(p, cfg)
                    # 表格内容统一使用表格字号（与前端显示一致）
                    _cell_font = (
                        cfg.table_header_font_size_pt
                        if r_idx == 0
                        else cfg.table_font_size_pt
                    )
                    for run in p.runs:
                        run.font.size = Pt(_cell_font)
                    p.paragraph_format.space_before = Pt(2)
                    p.paragraph_format.space_after = Pt(2)

        # 专业表格治理：表头底纹/tblHeader/cantSplit/垂直居中/内边距/边框与列语义对齐
        from .docx_table_renderer import apply_semantic_column_alignment
        from .docx_table_styler import (
            set_cell_margins,
            set_cell_no_indent,
            set_cell_shading,
            set_cell_valign,
            set_row_cant_split,
            set_row_tbl_header,
            set_table_borderless,
            set_table_borders,
        )

        raw_borderless = attrs.get("borderless", attrs.get("data-borderless"))
        borderless = (
            str(raw_borderless).strip().lower() in ("true", "1", "yes")
            if raw_borderless is not None
            else False
        )
        header_row = any(
            (placement.node.get("type") or "") == "tableHeader"
            for placement in grid.placements
            if placement.row == 0
        )
        for r_idx in range(num_rows):
            table_row = table.rows[r_idx]
            set_row_cant_split(table_row)
            if r_idx == 0 and header_row:
                set_row_tbl_header(table_row)
            for cell in table_row.cells:
                set_cell_margins(cell, top=100, bottom=100, left=108, right=108)
                set_cell_no_indent(cell)
                set_cell_valign(cell, "center")
                if r_idx == 0 and header_row:
                    set_cell_shading(cell, "F2F2F2")
        if borderless:
            set_table_borderless(table)
        else:
            set_table_borders(table)

        explicit_alignments: dict[int, str] = {}
        for placement in grid.placements:
            align = (placement.node.get("attrs") or {}).get("textAlign")
            if not isinstance(align, str) or not align.strip():
                continue
            align_key = align.strip().lower()
            explicit_alignments[placement.col] = align_key
            if placement.row == 0:
                continue
            cell = table.cell(placement.row, placement.col)
            for paragraph in cell.paragraphs:
                if align_key == "center":
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                elif align_key == "right":
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                elif align_key == "left":
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT

        if not grid.has_spans:
            from .docx_table_layout import analyze_column_details

            matrix = grid.text_matrix()
            _, _, _, col_types = analyze_column_details(matrix)
            apply_semantic_column_alignment(
                table,
                [col_types.get(col, "standard") for col in range(num_cols)],
                explicit_alignments,
            )

        # 智能列宽排版与版心边界保护：
        try:
            from .docx_table_layout import (
                apply_table_widths,
                layout_table_widths,
                resolve_max_table_width_inches,
                table_rows_from_json,
            )

            max_w = resolve_max_table_width_inches(table)

            has_valid_colwidth = (
                isinstance(colwidth, list)
                and any(
                    w
                    for w in colwidth
                    if isinstance(w, (int, float))
                    and not isinstance(w, bool)
                    and w > 0
                )
            )

            if has_valid_colwidth:
                clean_widths = [
                    float(w)
                    if isinstance(w, (int, float))
                    and not isinstance(w, bool)
                    and w > 0
                    else 1.0
                    for w in colwidth[:num_cols]
                ]
                while len(clean_widths) < num_cols:
                    clean_widths.append(1.0)
                total_px = sum(clean_widths)
                if total_px > 0:
                    widths_inches = [(w / total_px) * max_w for w in clean_widths]
                else:
                    widths_inches = [max_w / num_cols] * num_cols

                apply_table_widths(table, widths_inches, max_total_inches=max_w)
            else:
                extracted_rows = (
                    grid.text_matrix()
                    if grid.has_spans
                    else table_rows_from_json(rows, num_cols)
                )
                layout_table_widths(
                    extracted_rows, table, max_total_inches=max_w
                )
        except Exception as layout_err:
            logger.warning(f"[DocxTiptapParser] Tiptap 表格列宽排版执行失败: {layout_err}")
