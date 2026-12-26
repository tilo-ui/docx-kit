"""
docx_kit.docx_table_renderer — 专业表格渲染编排层

职责：编排 `docx_table_styler` 的 OOXML 原语与 `docx_table_layout.analyze_column_details`
的列语义分析，统一 Markdown / ProseMirror 双路径的表头治理、分页保护、列对齐与
无框签署表渲染。原语实现归 `docx_table_styler`，本模块只做编排，不重复写 XML。
"""
from typing import Any, Sequence

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from .docx_styles import resolve_effective_template, set_font_run
from .docx_table_layout import analyze_column_details, layout_table_widths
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

_HEADER_FILL_HEX = "F2F2F2"
_AMOUNT_HEADER_KEYWORDS = ("金额", "价款", "费用", "总价", "单价", "报价", "余额")
_SEMANTIC_ALIGNMENT = {
    "index": WD_ALIGN_PARAGRAPH.CENTER,
    "amount": WD_ALIGN_PARAGRAPH.RIGHT,
    "compact": WD_ALIGN_PARAGRAPH.LEFT,
    "long": WD_ALIGN_PARAGRAPH.LEFT,
    "standard": WD_ALIGN_PARAGRAPH.LEFT,
    "text": WD_ALIGN_PARAGRAPH.LEFT,
}
_EXPLICIT_ALIGNMENT = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def _normalize_rows(rows: Sequence[Sequence[Any]]) -> list[list[str]]:
    """把任意二维可迭代输入规整为字符串矩阵（补齐列数）。"""
    if not rows:
        return []
    num_cols = max(len(row) for row in rows)
    normalized: list[list[str]] = []
    for row in rows:
        cells = ["" if value is None else str(value) for value in row]
        cells.extend([""] * (num_cols - len(cells)))
        normalized.append(cells)
    return normalized


def _resolve_column_types(rows: list[list[str]], header_row: bool) -> list[str]:
    """按表头语义分析列类型（金额列在布局分析基础上额外识别）。"""
    if not rows:
        return []
    header = rows[0] if header_row else [""] * len(rows[0])
    _, num_cols, _, col_types = analyze_column_details(rows)
    resolved: list[str] = []
    for col in range(num_cols):
        header_text = header[col] if col < len(header) else ""
        if any(keyword in header_text for keyword in _AMOUNT_HEADER_KEYWORDS):
            resolved.append("amount")
            continue
        resolved.append(col_types.get(col, "standard"))
    return resolved


def apply_semantic_column_alignment(
    table: Any,
    column_types: Sequence[str],
    explicit_alignments: Any = None,
) -> None:
    """按列语义（序号居中/金额右对齐/文本左对齐）驱动整列对齐，显式对齐优先。

    Args:
        table: python-docx Table。
        column_types: 逐列语义标签（``index`` / ``amount`` / ``standard`` …）。
        explicit_alignments: 可选 ``{列索引: "left"|"center"|"right"}``，优先级高于语义标签。
    """
    explicit = explicit_alignments if isinstance(explicit_alignments, dict) else {}
    for row_index, row in enumerate(table.rows):
        if row_index == 0:
            continue  # 表头统一居中，不受语义对齐覆盖
        for col_index, cell in enumerate(row.cells):
            if col_index >= len(column_types):
                continue
            alignment = None
            override = explicit.get(col_index)
            if isinstance(override, str):
                alignment = _EXPLICIT_ALIGNMENT.get(override.strip().lower())
            if alignment is None:
                alignment = _SEMANTIC_ALIGNMENT.get(column_types[col_index])
            if alignment is None:
                continue
            for paragraph in cell.paragraphs:
                paragraph.alignment = alignment
                paragraph.paragraph_format.first_line_indent = Pt(0)


def _fill_cell(
    cell: Any,
    text: str,
    cfg: Any,
    *,
    font_size_pt: float,
    bold: bool,
    alignment: Any = None,
) -> None:
    """写入单元格文本并应用模板字体、字号、对齐与缩进清零。"""
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.clear()
    paragraph.paragraph_format.space_before = Pt(2)
    paragraph.paragraph_format.space_after = Pt(2)
    paragraph.paragraph_format.first_line_indent = Pt(0)
    paragraph.paragraph_format.left_indent = Pt(0)
    if alignment is not None:
        paragraph.alignment = alignment
    if text:
        run = paragraph.add_run(text)
        run.bold = bold
        run.font.size = Pt(font_size_pt)
        set_font_run(run, cfg)
    else:
        run = paragraph.add_run("")
        run.font.size = Pt(font_size_pt)
        set_font_run(run, cfg)


def render_table(
    doc: Any,
    rows: Sequence[Sequence[Any]],
    *,
    tmpl: Any = None,
    source: str = "markdown",
    header_row: bool = True,
    borderless: bool = False,
    column_types: Sequence[str] | None = None,
) -> Any:
    """渲染一张专业表格（`source` 区分 markdown / prosemirror 输入）。

    统一治理：表头 ``F2F2F2`` 底纹 + 加粗居中 + ``tblHeader`` 逐页重复、全行 ``cantSplit``
    禁跨页断裂、单元格垂直居中与 108 dxa 左右内边距、首行缩进清零、外框 1pt 内线 0.5pt；
    ``borderless=True`` 时全部边框置 ``none``（无框签署表）。
    """
    matrix = _normalize_rows(rows)
    if not matrix:
        raise ValueError("render_table 至少需要一行数据")

    cfg = resolve_effective_template(doc, tmpl)
    num_rows = len(matrix)
    num_cols = len(matrix[0])

    table = doc.add_table(rows=num_rows, cols=num_cols)
    table.style = "Table Grid"

    header_font = cfg.table_header_font_size_pt
    body_font = cfg.table_font_size_pt
    for row_index, row_values in enumerate(matrix):
        row = table.rows[row_index]
        is_header = header_row and row_index == 0
        for col_index in range(num_cols):
            cell = row.cells[col_index]
            _fill_cell(
                cell,
                row_values[col_index],
                cfg,
                font_size_pt=header_font if is_header else body_font,
                bold=is_header,
                alignment=WD_ALIGN_PARAGRAPH.CENTER if is_header else None,
            )
            set_cell_margins(cell, top=100, bottom=100, left=108, right=108)
            set_cell_no_indent(cell)
            if is_header:
                set_cell_shading(cell, _HEADER_FILL_HEX)
            set_cell_valign(cell, "center")
        set_row_cant_split(row)
        if is_header:
            set_row_tbl_header(row)

    if borderless:
        set_table_borderless(table)
    else:
        set_table_borders(table)

    try:
        layout_table_widths(matrix, table)
    except Exception:  # 列宽算法失败不应影响表格主体
        pass

    resolved_types = list(column_types) if column_types is not None else _resolve_column_types(
        matrix, header_row
    )
    apply_semantic_column_alignment(table, resolved_types)
    return table


__all__ = ["apply_semantic_column_alignment", "render_table"]
