"""docx_kit.docx_table_styler — Word 表格排版与样式渲染辅助模块

职责：
  - 封装 python-docx 表格样式修饰（表头加粗、字号与字体应用）
  - 跨行/跨列安全设置表格列宽（解决 Word/WPS 仅设 column 不生效缺陷）
  - 单元格内边距 (Margin/Padding) 与边框 (Border) XML 底层注入
  - 分组行合并格式化与数据行通用填充
  - 图片材料自适应等比缩放与居中嵌入
"""

import io
import logging
from typing import Any, Dict, List, Optional, Sequence

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt

from .draftsman import Draftsman

logger = logging.getLogger(__name__)


def set_table_col_widths(table: Any, col_widths: Sequence[Any]) -> None:
    """设置表格各列列宽，逐行写入每个单元格以保证 Word/WPS 严格生效。

    Args:
        table: python-docx 的 Table 实例。
        col_widths: 对应每列宽度的 Sequence（如 [Cm(1.2), Cm(5.0)]）。
    """
    for col_idx, width in enumerate(col_widths):
        if col_idx < len(table.columns):
            table.columns[col_idx].width = width

    for row in table.rows:
        for idx, width in enumerate(col_widths):
            if idx < len(row.cells):
                row.cells[idx].width = width


def apply_table_header(
    row: Any,
    headers: List[str],
    font_size_pt: float = 10.0,
    bold: bool = True,
    user_settings: Optional[Dict[str, Any]] = None,
    *,
    fill_hex: Optional[str] = None,
    align_center: bool = False,
) -> None:
    """格式化并填充表格表头行。

    Args:
        row: 表格行对象 (Row)。
        headers: 表头文字列表。
        font_size_pt: 字体大小（磅值），默认 10.0。
        bold: 是否加粗，默认 True。
        user_settings: 用户自定义样式偏好。
        fill_hex: 可选表头底纹色（如 ``F2F2F2``）；缺省不写入底纹（兼容历史调用）。
        align_center: 是否将表头段落居中（专业文书表格默认居中）。
    """
    for i, header_text in enumerate(headers):
        if i >= len(row.cells):
            break
        cell = row.cells[i]
        cell.text = header_text
        if fill_hex:
            set_cell_shading(cell, fill_hex)
        for paragraph in cell.paragraphs:
            if align_center:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                paragraph.paragraph_format.first_line_indent = Pt(0)
            for run in paragraph.runs:
                run.bold = bold
                run.font.size = Pt(font_size_pt)
                Draftsman._set_font_run(run, user_settings)


def set_cell_shading(cell: Any, fill_hex: str) -> None:
    """设置单元格底纹填充色（OOXML `<w:shd w:fill="..." w:val="clear"/>`）。"""
    tc_pr = cell._tc.get_or_add_tcPr()
    existing = tc_pr.find(qn("w:shd"))
    if existing is not None:
        tc_pr.remove(existing)
    shading = parse_xml(
        f'<w:shd {nsdecls("w")} w:fill="{fill_hex}" w:val="clear"/>'
    )
    tc_pr.append(shading)


def set_cell_valign(cell: Any, val: str = "center") -> None:
    """设置单元格垂直对齐（`center` / `top` / `bottom`）。"""
    tc_pr = cell._tc.get_or_add_tcPr()
    existing = tc_pr.find(qn("w:vAlign"))
    if existing is not None:
        tc_pr.remove(existing)
    tc_pr.append(parse_xml(f'<w:vAlign {nsdecls("w")} w:val="{val}"/>'))


def set_row_cant_split(row: Any) -> None:
    """禁止行内容跨页断裂（`<w:cantSplit/>`）。"""
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))


def set_row_tbl_header(row: Any) -> None:
    """标记表头行在跨页时逐页重复（`<w:tblHeader/>`）。"""
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:tblHeader")) is None:
        tr_pr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))


def set_cell_no_indent(cell: Any) -> None:
    """清零单元格段落首行缩进与左缩进，避免继承正文首行缩进造成表格错位。"""
    for paragraph in cell.paragraphs:
        paragraph.paragraph_format.first_line_indent = Pt(0)
        paragraph.paragraph_format.left_indent = Pt(0)


def set_table_borders(
    table: Any,
    *,
    outer_sz: int = 8,
    inner_sz: int = 4,
    color: str = "000000",
) -> None:
    """写入表格边框（外框 1pt / 内线 0.5pt，单位 1/8 pt）。"""
    tbl_pr = table._tbl.tblPr
    existing = tbl_pr.find(qn("w:tblBorders"))
    if existing is not None:
        tbl_pr.remove(existing)
    borders = parse_xml(f'<w:tblBorders {nsdecls("w")}/>')
    for edge, size in (
        ("top", outer_sz),
        ("left", outer_sz),
        ("bottom", outer_sz),
        ("right", outer_sz),
        ("insideH", inner_sz),
        ("insideV", inner_sz),
    ):
        borders.append(
            parse_xml(
                f'<w:{edge} {nsdecls("w")} w:val="single" w:sz="{size}" '
                f'w:space="0" w:color="{color}"/>'
            )
        )
    tbl_pr.append(borders)


def set_table_borderless(table: Any) -> None:
    """将表格全部边框置为 `none`（无框签署表）。"""
    tbl_pr = table._tbl.tblPr
    existing = tbl_pr.find(qn("w:tblBorders"))
    if existing is not None:
        tbl_pr.remove(existing)
    borders = parse_xml(f'<w:tblBorders {nsdecls("w")}/>')
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(
            parse_xml(f'<w:{edge} {nsdecls("w")} w:val="none" w:sz="0" w:space="0" w:color="auto"/>')
        )
    tbl_pr.append(borders)


def populate_row_cells(
    row_or_cells: Any,
    values: List[str],
    font_size_pt: float = 9.0,
    bold: bool = False,
    italic: bool = False,
    user_settings: Optional[Dict[str, Any]] = None,
) -> None:
    """填充表格数据行单元格文本并统一应用字体样式。

    Args:
        row_or_cells: 行对象 (Row) 或单元格列表 (row.cells)。
        values: 填充到各单元格的文本列表。
        font_size_pt: 字体大小，默认 9.0。
        bold: 是否加粗。
        italic: 是否斜体。
        user_settings: 用户自定义样式偏好。
    """
    cells = row_or_cells.cells if hasattr(row_or_cells, "cells") else row_or_cells
    for i, val in enumerate(values):
        if i >= len(cells):
            break
        cells[i].text = str(val if val is not None else "")

    for cell in cells:
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.bold = bold
                run.italic = italic
                run.font.size = Pt(font_size_pt)
                Draftsman._set_font_run(run, user_settings)


def merge_and_format_group_row(
    row: Any,
    group_text: str,
    font_size_pt: float = 10.0,
    bold: bool = True,
    user_settings: Optional[Dict[str, Any]] = None,
) -> None:
    """将表格某行第一列合并到最后一列，作为分组标题行并应用样式。

    Args:
        row: 表格行对象 (Row)。
        group_text: 分组文本（如 "【主体资格证据】"）。
        font_size_pt: 字体大小，默认 10.0。
        bold: 是否加粗，默认 True。
        user_settings: 用户自定义样式偏好。
    """
    cells = row.cells
    if not cells:
        return
    first_cell = cells[0]
    first_cell.text = group_text
    if len(cells) > 1:
        first_cell.merge(cells[-1])
    for paragraph in first_cell.paragraphs:
        for run in paragraph.runs:
            run.bold = bold
            run.font.size = Pt(font_size_pt)
            Draftsman._set_font_run(run, user_settings)


def set_cell_margins(
    cell: Any,
    top: int = 100,
    bottom: int = 100,
    left: int = 108,
    right: int = 108,
) -> None:
    """设置单元格内边距 (Padding/Margin)，单位为 dxa (1 pt = 20 dxa)；默认左右 108 dxa。

    Args:
        cell: python-docx 的 Cell 对象。
        top: 上边距 (dxa)。
        bottom: 下边距 (dxa)。
        left: 左边距 (dxa)。
        right: 右边距 (dxa)。
    """
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f"</w:tcMar>"
    )
    tcPr.append(tcMar)


def set_cell_border(cell: Any, **kwargs: Any) -> None:
    """设置单元格边框样式。

    Args:
        cell: python-docx 的 Cell 对象。
        kwargs: 边框配置，如 top={"sz": 4, "val": "single", "color": "D3D3D3"}。
    """
    tcPr = cell._tc.get_or_add_tcPr()
    tag = "w:tcBorders"
    element = parse_xml(f'<{tag} {nsdecls("w")}/>')
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        edge_data = kwargs.get(edge)
        if edge_data:
            val = edge_data.get("val", "single")
            color = edge_data.get("color", "auto")
            sz = edge_data.get("sz", "4")
            space = edge_data.get("space", "0")
            border = parse_xml(
                f'<w:{edge} {nsdecls("w")} w:val="{val}" w:sz="{sz}" w:space="{space}" w:color="{color}"/>'
            )
            element.append(border)
    tcPr.append(element)


def insert_evidence_image_preview(
    doc: Any,
    image_bytes: bytes,
    caption: str = "",
    max_width_cm: float = 14.5,
    max_height_cm: float = 16.0,
    user_settings: Optional[Dict[str, Any]] = None,
) -> bool:
    """自适应缩放并向 Word 文档插入居中的图片预览与图注。

    Args:
        doc: python-docx 的 Document 对象。
        image_bytes: 图片文件的原始二进制字节流。
        caption: 图片下方展示的图注说明文字。
        max_width_cm: 页面最大允许显示宽度（厘米）。
        max_height_cm: 页面最大允许显示高度（厘米）。
        user_settings: 用户自定义样式配置。

    Returns:
        bool: 插入成功返回 True，格式非法或插入异常返回 False。
    """
    if not image_bytes:
        return False

    try:
        from PIL import Image as PILImage

        pil_img = PILImage.open(io.BytesIO(image_bytes))
        img_w, img_h = pil_img.size
        if img_w <= 0 or img_h <= 0:
            return False

        aspect = img_h / img_w
        target_width_cm = min(max_width_cm, max_height_cm / aspect if aspect > 0 else max_width_cm)

        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(6)
        p_img.paragraph_format.space_after = Pt(4)
        run_img = p_img.add_run()
        run_img.add_picture(io.BytesIO(image_bytes), width=Cm(target_width_cm))

        if caption:
            p_caption = doc.add_paragraph()
            p_caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_caption.paragraph_format.space_after = Pt(8)
            r_cap = p_caption.add_run(caption)
            r_cap.font.size = Pt(8.5)
            r_cap.font.italic = True
            Draftsman._set_font_run(r_cap, user_settings)

        return True
    except Exception as e:
        logger.warning(f"[docx_table_styler] 图像材料插入预览异常: {e}")
        return False
