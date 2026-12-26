"""
docx_kit.docx_to_html_blocks — 逐块反解析 `.docx` 为 HTML 片段

职责：把 python-docx 的正文子节点（段落/表格）按**顶层块序**转成 HTML 片段，
供前端按块映射定位（`index` 与 `tag`），并为 `docx_to_html` 提供单一块渲染实现。

约束：这是有损的「编辑视图」转换（图片、域、文本框等不可逆元素记入 `lossy_features`），
不是 Word 排版保真渲染。
"""

from __future__ import annotations

import html as html_lib
from typing import Any, Iterable

from docx.oxml.ns import qn
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph

_HEADING_STYLE_MAP = {
    "Title": 1,
    "Heading 1": 1,
    "Heading 2": 2,
    "Heading 3": 3,
    "Heading 4": 4,
}
_ALIGN_MAP = {
    "CENTER": "center",
    "RIGHT": "right",
    "JUSTIFY": "justify",
    "LEFT": "left",
}


def _escape(text: str) -> str:
    return html_lib.escape(text, quote=False).replace("\n", "<br/>")


def _merged_cell_span(tc: Any) -> tuple[int, str]:
    """读取单元格跨列与纵向合并标记。"""
    tc_pr = tc.find(qn("w:tcPr"))
    if tc_pr is None:
        return 1, ""
    grid_span = 1
    span_node = tc_pr.find(qn("w:gridSpan"))
    if span_node is not None:
        try:
            grid_span = max(1, int(span_node.get(qn("w:val")) or 1))
        except ValueError:
            grid_span = 1
    v_merge = tc_pr.find(qn("w:vMerge"))
    if v_merge is None:
        return grid_span, ""
    return grid_span, (v_merge.get(qn("w:val")) or "continue")


def _rowspan_of(row_index: int, grid_col: int, table: Table) -> int:
    """按逻辑网格列坐标统计从锚点起的纵向合并行数。"""
    rowspan = 1
    for probe_row in range(row_index + 1, len(table.rows)):
        try:
            tcs = table.rows[probe_row]._tr.tc_lst
        except Exception:  # noqa: BLE001
            break
        cursor = 0
        matched_marker = ""
        for tc in tcs:
            colspan, marker = _merged_cell_span(tc)
            if cursor <= grid_col < cursor + colspan:
                matched_marker = marker
                break
            cursor += colspan
        if matched_marker != "continue":
            break
        rowspan += 1
    return rowspan


def _table_is_borderless(table: Table) -> bool:
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        return False
    edges = [
        borders.find(qn(f"w:{edge}")) for edge in ("top", "left", "bottom", "right")
    ]
    present = [edge for edge in edges if edge is not None]
    return bool(present) and all(
        (edge.get(qn("w:val")) or "") == "none" for edge in present
    )


def _alignment_style(paragraph: Paragraph) -> str:
    """提取段落水平对齐样式（左对齐省略）。"""
    alignment = getattr(paragraph.paragraph_format, "alignment", None)
    if alignment is None:
        return ""
    align_key = getattr(alignment, "name", str(alignment))
    mapped = _ALIGN_MAP.get(align_key.upper())
    return f"text-align:{mapped}" if mapped and mapped != "left" else ""


def _cell_html(cell: Any) -> str:
    paragraphs = [p for p in cell.paragraphs]
    if not paragraphs:
        return ""
    parts = []
    for paragraph in paragraphs:
        inner = "".join(_run_html(run) for run in paragraph.runs) or _escape(
            paragraph.text
        )
        align = _alignment_style(paragraph)
        style_attr = f' style="{align}"' if align else ""
        parts.append(f"<p{style_attr}>{inner}</p>" if inner else "<p></p>")
    return "".join(parts)


def _run_html(run: Any) -> str:
    text = _escape(run.text or "")
    if not text:
        return ""
    if run.bold:
        text = f"<strong>{text}</strong>"
    if run.italic:
        text = f"<em>{text}</em>"
    if run.underline:
        text = f"<u>{text}</u>"
    if run.font is not None and run.font.strike:
        text = f"<s>{text}</s>"
    color = None
    try:
        if run.font.color is not None and run.font.color.rgb is not None:
            color = str(run.font.color.rgb)
    except (AttributeError, ValueError):
        color = None
    if color and color.upper() not in ("000000", "AUTO"):
        text = f'<span style="color:#{color}">{text}</span>'
    return text


def _table_to_html(table: Table) -> str:
    borderless_attr = ' data-borderless="true"' if _table_is_borderless(table) else ""
    is_header_table = _row_looks_like_header(table)
    rows_html: list[str] = []
    for row_index, row in enumerate(table.rows):
        cells_html: list[str] = []
        grid_col = 0
        for tc in row._tr.tc_lst:
            colspan, v_merge = _merged_cell_span(tc)
            if v_merge == "continue":
                grid_col += colspan
                continue
            cell = _Cell(tc, table)
            rowspan = (
                _rowspan_of(row_index, grid_col, table) if v_merge == "restart" else 1
            )
            attrs = ""
            if colspan > 1:
                attrs += f' colspan="{colspan}"'
            if rowspan > 1:
                attrs += f' rowspan="{rowspan}"'
            tag = "th" if row_index == 0 and is_header_table else "td"
            cells_html.append(f"<{tag}{attrs}>{_cell_html(cell)}</{tag}>")
            grid_col += colspan
        rows_html.append(f"<tr>{''.join(cells_html)}</tr>")
    return f"<table{borderless_attr}>{''.join(rows_html)}</table>"


def _row_looks_like_header(table: Table) -> bool:
    """首行是否表头：标记 `tblHeader` 或首行存在浅灰底纹。"""
    if not table.rows:
        return False
    first_row = table.rows[0]
    tr_pr = first_row._tr.find(qn("w:trPr"))
    if tr_pr is not None and tr_pr.find(qn("w:tblHeader")) is not None:
        return True
    for cell in first_row.cells:
        tc_pr = cell._tc.find(qn("w:tcPr"))
        if tc_pr is None:
            continue
        shd = tc_pr.find(qn("w:shd"))
        if shd is not None and (shd.get(qn("w:fill")) or "").upper() not in (
            "",
            "AUTO",
            "FFFFFF",
        ):
            return True
    return False


def _paragraph_to_html(paragraph: Paragraph) -> tuple[str, str]:
    """返回 (tag, 完整 HTML)。"""
    text_html = "".join(_run_html(run) for run in paragraph.runs)
    if not text_html:
        text_html = _escape(paragraph.text)
    style_name = paragraph.style.name if paragraph.style is not None else ""
    level = _HEADING_STYLE_MAP.get(style_name)
    style_parts: list[str] = []
    align = _alignment_style(paragraph)
    if align:
        style_parts.append(align)
    first_line = paragraph.paragraph_format.first_line_indent
    if first_line is not None and int(first_line) > 0:
        style_parts.append("text-indent:2em")
    style_attr = f' style="{";".join(style_parts)}"' if style_parts else ""

    if level is not None:
        return f"h{level}", f"<h{level}{style_attr}>{text_html}</h{level}>"
    if not text_html:
        return "p", "<p></p>"
    return "p", f"<p{style_attr}>{text_html}</p>"


def iter_body_blocks(doc: Any) -> Iterable[Any]:
    """按文档顺序产出正文顶层段落与表格。"""
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield Table(child, doc)


def detect_lossy_features(doc: Any) -> list[str]:
    """登记转换中有损的元素类别（去重后稳定排序）。"""
    from .docx_list_html import NumberingCatalog, has_multilevel_numbering_continuation

    features: set[str] = set()
    xml = doc.element.body.xml if hasattr(doc.element.body, "xml") else ""
    if "<w:drawing" in xml or "<w:pict" in xml:
        features.add("image")
    if "<w:txbxContent" in xml:
        features.add("textbox")
    if "w:fldSimple" in xml or "TOC \\o" in xml:
        features.add("field")
    if "w:commentReference" in xml:
        features.add("comment")

    catalog = NumberingCatalog.from_doc(doc)

    def _is_heading_el(p_el: Any) -> bool:
        p_obj = Paragraph(p_el, doc)
        s_name = p_obj.style.name if p_obj.style is not None else ""
        return s_name in _HEADING_STYLE_MAP

    if has_multilevel_numbering_continuation(doc, catalog, _is_heading_el):
        features.add("multilevel_numbering_continuation")
    return sorted(features)


def docx_to_html_blocks(doc: Any) -> list[dict[str, Any]]:
    """按顶层块序输出 `[{index, tag, html}]`（供前端按块定位映射）。"""
    from .docx_list_html import (
        NumberingCatalog,
        ParagraphListInfo,
        extract_paragraph_list_info,
        render_list_group_html,
    )

    catalog = NumberingCatalog.from_doc(doc)
    blocks: list[dict[str, Any]] = []
    pending_list: list[tuple[ParagraphListInfo, str]] = []

    def _flush_list() -> None:
        if not pending_list:
            return
        list_tag, list_html = render_list_group_html(pending_list)
        blocks.append({"index": len(blocks), "tag": list_tag, "html": list_html})
        pending_list.clear()

    for block in iter_body_blocks(doc):
        if isinstance(block, Table):
            _flush_list()
            blocks.append({
                "index": len(blocks),
                "tag": "table",
                "html": _table_to_html(block),
            })
            continue
        style_name = block.style.name if block.style is not None else ""
        list_info = extract_paragraph_list_info(
            block._p,
            catalog,
            is_heading=style_name in _HEADING_STYLE_MAP,
        )
        if list_info is not None:
            if (
                pending_list
                and list_info.ilvl == 0
                and list_info.num_id != pending_list[0][0].num_id
            ):
                _flush_list()
            text_html = "".join(_run_html(run) for run in block.runs) or _escape(
                block.text
            )
            pending_list.append((list_info, text_html))
            continue
        _flush_list()
        tag, fragment = _paragraph_to_html(block)
        blocks.append({"index": len(blocks), "tag": tag, "html": fragment})

    _flush_list()
    return blocks


__all__ = [
    "detect_lossy_features",
    "docx_to_html_blocks",
    "iter_body_blocks",
]
