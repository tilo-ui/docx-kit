"""docx_kit.template_style_profile — 标准版式样板生成、双模式版式特征提取与套版强制覆盖。

能力：
  1. `build_starter_template_docx`：生成内置锚点文字的标准版式样板（用户不改文字、仅改格式后上传）；
  2. `extract_template_style_profile`：双模式提取 `.docx`/`.dotx` 的纸张、页边距、各级字体/字号/加粗/颜色/对齐/行距/段间距/首行缩进、表格边框与页眉页脚（兼容中文 `eastAsia`、`firstLineChars`、样式继承链与直接格式）；
  3. `apply_style_profile_to_document`：无论锚点模式还是通用识别模式，均将提取到的版式参数强制应用到目标 `Document` 的页面设置、命名样式、段落/Run 与表格。
"""

from __future__ import annotations

import io
import re
from collections import Counter
from pathlib import Path
from typing import Any, Iterator, Union

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt, RGBColor

STARTER_TEMPLATE_FILENAME = "Tilo_标准版式样板.docx"
STARTER_TEMPLATE_MARKER = "TILO-TEMPLATE-V1"
STYLE_PROFILE_SCHEMA_VERSION = "1.0"

ANCHOR_PREFIXES: dict[str, str] = {
    "title": "【主标题示例】",
    "h1": "【一级标题示例】",
    "h2": "【二级标题示例】",
    "h3": "【三级标题示例】",
    "body": "【正文示例】",
    "table_header": "【表头示例】",
    "table_body": "【表格正文示例】",
    "signature": "【落款示例】",
    "header": "【页眉示例】",
    "footer": "【页脚示例】",
}

_BODY_LEVEL_ANCHORS = ("title", "h1", "h2", "h3", "body", "signature")
_STYLE_KEYS = ("title", "h1", "h2", "h3", "body", "table_header", "table_body", "signature")
_THEME_FONT_ATTRS = ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme")

_ALIGN_FROM_XML: dict[str, str] = {
    "left": "left",
    "start": "left",
    "center": "center",
    "right": "right",
    "end": "right",
    "both": "justify",
    "distribute": "justify",
}
_ALIGN_TO_WD: dict[str, Any] = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

_HEADING_1_RE = re.compile(r"^[一二三四五六七八九十]+、")
_HEADING_2_RE = re.compile(r"^（[一二三四五六七八九十]+）")
_HEADING_3_RE = re.compile(r"^\d+[\.．、]")
_SIGNATURE_RE = re.compile(
    r"^(?:此致|具状人|起诉人|申请人|上诉人|答辩人|被上诉人|委托代理人|代理人|法定代表人|负责人|签字|盖章|日期)"
)

_BORDER_SIDES = ("top", "left", "bottom", "right", "insideH", "insideV")


def _twips_to_pt(raw: str | None) -> float | None:
    if not raw:
        return None
    try:
        return round(int(raw) / 20.0, 2)
    except (TypeError, ValueError):
        return None


def _emu_to_mm(val: Any) -> float | None:
    if val is None:
        return None
    try:
        return round(float(val) / 36000.0, 1)
    except (TypeError, ValueError):
        return None


def _hex_color(raw: str | None) -> str | None:
    if not raw:
        return None
    cleaned = raw.strip().lstrip("#").upper()
    if cleaned in ("", "AUTO") or not re.fullmatch(r"[0-9A-F]{6}", cleaned):
        return None
    return f"#{cleaned}"


def _parse_bool_toggle(el: Any) -> bool | None:
    if el is None:
        return None
    val = el.get(qn("w:val"))
    if val is None:
        return True
    return str(val).strip().lower() not in ("0", "false", "off", "none")


def _clean_font_name(val: str | None) -> str | None:
    if not val:
        return None
    cleaned = val.strip()
    return cleaned or None


def _load_docx_for_read(source: Union[Path, str, bytes, bytearray]) -> Any:
    from .docx_template_norm import normalize_template_bytes

    if isinstance(source, (bytes, bytearray)):
        raw = bytes(source)
        normalized, _ = normalize_template_bytes(raw)
        return Document(io.BytesIO(normalized))
    path = Path(source)
    raw = path.read_bytes()
    normalized, _ = normalize_template_bytes(raw, filename=path.name)
    return Document(io.BytesIO(normalized))


def _set_xml_rfonts(r_pr: Any, east_asia: str | None, latin: str | None = None) -> None:
    if not east_asia and not latin:
        return
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for attr in _THEME_FONT_ATTRS:
        if r_fonts.get(qn(f"w:{attr}")) is not None:
            del r_fonts.attrib[qn(f"w:{attr}")]
    primary = east_asia or latin
    ascii_font = latin or primary
    if primary:
        r_fonts.set(qn("w:eastAsia"), primary)
        r_fonts.set(qn("w:cs"), primary)
    if ascii_font:
        r_fonts.set(qn("w:ascii"), ascii_font)
        r_fonts.set(qn("w:hAnsi"), ascii_font)


def _apply_run_font(run: Any, font_family: str | None, latin_font_family: str | None = None) -> None:
    if not font_family and not latin_font_family:
        return
    r_pr = run._r.get_or_add_rPr()
    _set_xml_rfonts(r_pr, font_family, latin_font_family)
    if latin_font_family or font_family:
        run.font.name = latin_font_family or font_family


def _set_table_borders(table: Any, border_pt: float, color_hex: str = "#333333") -> None:
    sz = max(2, min(48, round(border_pt * 8)))
    color = color_hex.lstrip("#").upper() or "333333"
    tbl_pr = table._tbl.tblPr
    existing = tbl_pr.find(qn("w:tblBorders"))
    if existing is not None:
        tbl_pr.remove(existing)
    borders = parse_xml(
        f"<w:tblBorders {nsdecls('w')}>"
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        "</w:tblBorders>"
    )
    tbl_pr.append(borders)


def _append_page_field(paragraph: Any, font_family: str = "宋体", size_pt: float = 10.5) -> None:
    """在页脚段落写入原生 PAGE 与 NUMPAGES 页码域（第 X 页 共 Y 页）。"""
    def _add_field(fld_name: str) -> None:
        r_begin = paragraph.add_run()
        _apply_run_font(r_begin, font_family)
        r_begin.font.size = Pt(size_pt)
        fld_begin = OxmlElement("w:fldChar")
        fld_begin.set(qn("w:fldCharType"), "begin")
        r_begin._r.append(fld_begin)

        r_instr = paragraph.add_run()
        _apply_run_font(r_instr, font_family)
        r_instr.font.size = Pt(size_pt)
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = f" {fld_name} "
        r_instr._r.append(instr)

        r_sep = paragraph.add_run()
        _apply_run_font(r_sep, font_family)
        r_sep.font.size = Pt(size_pt)
        fld_sep = OxmlElement("w:fldChar")
        fld_sep.set(qn("w:fldCharType"), "separate")
        r_sep._r.append(fld_sep)

        r_val = paragraph.add_run("1")
        _apply_run_font(r_val, font_family)
        r_val.font.size = Pt(size_pt)

        r_end = paragraph.add_run()
        _apply_run_font(r_end, font_family)
        r_end.font.size = Pt(size_pt)
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")
        r_end._r.append(fld_end)

    r_prefix = paragraph.add_run("第 ")
    _apply_run_font(r_prefix, font_family)
    r_prefix.font.size = Pt(size_pt)
    _add_field("PAGE")
    r_mid = paragraph.add_run(" 页 共 ")
    _apply_run_font(r_mid, font_family)
    r_mid.font.size = Pt(size_pt)
    _add_field("NUMPAGES")
    r_suffix = paragraph.add_run(" 页")
    _apply_run_font(r_suffix, font_family)
    r_suffix.font.size = Pt(size_pt)


def _set_paragraph_bottom_border(paragraph: Any, color_hex: str = "D1D5DB", sz: int = 4) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    existing = p_pr.find(qn("w:pBdr"))
    if existing is not None:
        p_pr.remove(existing)
    p_bdr = parse_xml(
        f"<w:pBdr {nsdecls('w')}>"
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color_hex}"/>'
        "</w:pBdr>"
    )
    p_pr.append(p_bdr)


def _set_cell_shading(cell: Any, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    existing = tc_pr.find(qn("w:shd"))
    if existing is not None:
        tc_pr.remove(existing)
    tc_pr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>'))


def _set_cell_margins(cell: Any, top_twips: int = 80, bottom_twips: int = 80, left_twips: int = 120, right_twips: int = 120) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    existing = tc_pr.find(qn("w:tcMar"))
    if existing is not None:
        tc_pr.remove(existing)
    tc_pr.append(
        parse_xml(
            f"<w:tcMar {nsdecls('w')}>"
            f'<w:top w:w="{top_twips}" w:type="dxa"/>'
            f'<w:left w:w="{left_twips}" w:type="dxa"/>'
            f'<w:bottom w:w="{bottom_twips}" w:type="dxa"/>'
            f'<w:right w:w="{right_twips}" w:type="dxa"/>'
            "</w:tcMar>"
        )
    )


def _mark_row_flags(row: Any, *, is_header: bool = False, cant_split: bool = True) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if is_header and tr_pr.find(qn("w:tblHeader")) is None:
        tr_pr.append(OxmlElement("w:tblHeader"))
    if cant_split and tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(OxmlElement("w:cantSplit"))


def _set_table_col_widths_mm(table: Any, widths_mm: list[float]) -> None:
    table.autofit = False
    for row in table.rows:
        for idx, width_mm in enumerate(widths_mm):
            if idx < len(row.cells):
                row.cells[idx].width = Mm(width_mm)


def _set_first_line_indent_chars(paragraph: Any, chars: float, font_size_pt: float | None = None) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    ind = p_pr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        p_pr.append(ind)
    if chars <= 0:
        ind.set(qn("w:firstLineChars"), "0")
        ind.set(qn("w:firstLine"), "0")
        return
    ind.set(qn("w:firstLineChars"), str(round(chars * 100)))
    base_pt = font_size_pt if font_size_pt and font_size_pt > 0 else 14.0
    ind.set(qn("w:firstLine"), str(round(chars * base_pt * 20)))


def _style_paragraph_format(
    paragraph: Any,
    *,
    font_family: str,
    size_pt: float,
    bold: bool = False,
    alignment: Any = WD_ALIGN_PARAGRAPH.LEFT,
    line_spacing: float = 1.5,
    space_before_pt: float = 0.0,
    space_after_pt: float = 0.0,
    first_line_chars: float = 0.0,
    keep_with_next: bool = False,
) -> None:
    paragraph.alignment = alignment
    pf = paragraph.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = line_spacing
    pf.space_before = Pt(space_before_pt)
    pf.space_after = Pt(space_after_pt)
    pf.keep_with_next = keep_with_next
    _set_first_line_indent_chars(paragraph, first_line_chars, size_pt)
    for run in paragraph.runs:
        _apply_run_font(run, font_family)
        run.font.size = Pt(size_pt)
        run.font.bold = bold
        run.font.color.rgb = RGBColor(0x1F, 0x29, 0x37)


def _configure_base_named_style(doc: Any, name: str, font_family: str, size_pt: float, bold: bool) -> None:
    try:
        st = doc.styles[name]
    except KeyError:
        return
    st.font.name = font_family
    st.font.size = Pt(size_pt)
    st.font.bold = bold
    r_pr = st.element.get_or_add_rPr()
    _set_xml_rfonts(r_pr, font_family)


def build_starter_template_docx() -> bytes:
    """生成内容完整、带固定锚点文字的系统标准版式样板 `.docx` 字节流。"""
    doc = Document()
    doc.core_properties.title = "Tilo 标准版式样板"
    doc.core_properties.keywords = STARTER_TEMPLATE_MARKER
    doc.core_properties.comments = (
        "请勿修改示例文字前缀，仅调整字体、字号、颜色、行距、段间距、缩进、页边距、表格边框与页眉页脚后保存上传。"
    )

    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(25.4)
    section.bottom_margin = Mm(25.4)
    section.left_margin = Mm(31.8)
    section.right_margin = Mm(31.8)
    section.header_distance = Mm(15.0)
    section.footer_distance = Mm(17.5)

    _configure_base_named_style(doc, "Normal", "宋体", 14.0, False)
    _configure_base_named_style(doc, "Title", "宋体", 22.0, True)
    _configure_base_named_style(doc, "Heading 1", "宋体", 16.0, True)
    _configure_base_named_style(doc, "Heading 2", "宋体", 14.0, True)
    _configure_base_named_style(doc, "Heading 3", "宋体", 14.0, True)

    # 页眉 / 页脚（含底线与 PAGE / NUMPAGES 域）
    header_p = section.header.paragraphs[0]
    header_p.text = f"{ANCHOR_PREFIXES['header']}某某律师事务所 · 诉讼文书专用"
    _style_paragraph_format(
        header_p,
        font_family="宋体",
        size_pt=9.5,
        alignment=WD_ALIGN_PARAGRAPH.RIGHT,
        line_spacing=1.0,
    )
    _set_paragraph_bottom_border(header_p, "CBD5E1", sz=4)

    footer_p = section.footer.paragraphs[0]
    footer_p.text = f"{ANCHOR_PREFIXES['footer']}内部办案底稿 · "
    _style_paragraph_format(
        footer_p,
        font_family="宋体",
        size_pt=9.5,
        alignment=WD_ALIGN_PARAGRAPH.CENTER,
        line_spacing=1.0,
    )
    _append_page_field(footer_p, font_family="宋体", size_pt=9.5)

    # 1. 主标题
    p_title = doc.add_paragraph(f"{ANCHOR_PREFIXES['title']}民事起诉状", style="Title")
    _style_paragraph_format(
        p_title,
        font_family="宋体",
        size_pt=22.0,
        bold=True,
        alignment=WD_ALIGN_PARAGRAPH.CENTER,
        line_spacing=1.5,
        space_before_pt=0.0,
        space_after_pt=14.0,
        keep_with_next=True,
    )

    # 2. 当事人信息块示例
    party_lines = (
        ("原告：", "示例科技有限责任公司，统一社会信用代码：91110000XXXXXXXXXX，住所地：北京市海淀区示例路 1 号。"),
        ("法定代表人：", "张三，职务：执行董事，联系电话：13800000001。"),
        ("被告：", "示例商贸有限责任公司，统一社会信用代码：91310000XXXXXXXXXX，住所地：上海市浦东新区示例大道 88 号。"),
        ("法定代表人：", "李四，职务：总经理，联系电话：13900000002。"),
    )
    for label, rest in party_lines:
        p = doc.add_paragraph()
        r_label = p.add_run(label)
        _apply_run_font(r_label, "宋体")
        r_label.font.size = Pt(14.0)
        r_label.font.bold = True
        r_label.font.color.rgb = RGBColor(0x1F, 0x29, 0x37)
        r_rest = p.add_run(rest)
        _apply_run_font(r_rest, "宋体")
        r_rest.font.size = Pt(14.0)
        r_rest.font.bold = False
        r_rest.font.color.rgb = RGBColor(0x1F, 0x29, 0x37)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf = p.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = 1.5
        pf.space_before = Pt(0.0)
        pf.space_after = Pt(2.0)
        _set_first_line_indent_chars(p, 0.0)

    # 3. 一级标题：诉讼请求
    p_h1_claims = doc.add_paragraph(f"{ANCHOR_PREFIXES['h1']}一、诉讼请求", style="Heading 1")
    _style_paragraph_format(
        p_h1_claims,
        font_family="宋体",
        size_pt=16.0,
        bold=True,
        line_spacing=1.5,
        space_before_pt=12.0,
        space_after_pt=6.0,
        keep_with_next=True,
    )
    claim_items = (
        "1. 判令被告向原告偿还借款本金人民币 1,000,000.00 元；",
        "2. 判令被告向原告支付截至实际清偿之日止的逾期利息（以本金人民币 1,000,000.00 元为基数，按年利率 6.0% 计算，暂计至 2026 年 12 月 26 日为人民币 45,000.00 元）；",
        "3. 判令本案案件受理费、保全费等诉讼费用由被告承担。",
    )
    for text in claim_items:
        p = doc.add_paragraph(text)
        _style_paragraph_format(
            p,
            font_family="宋体",
            size_pt=14.0,
            bold=False,
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            line_spacing=1.5,
            space_before_pt=0.0,
            space_after_pt=3.0,
            first_line_chars=2.0,
        )

    # 4. 一级标题：事实与理由
    p_h1_facts = doc.add_paragraph("二、事实与理由", style="Heading 1")
    _style_paragraph_format(
        p_h1_facts,
        font_family="宋体",
        size_pt=16.0,
        bold=True,
        line_spacing=1.5,
        space_before_pt=12.0,
        space_after_pt=6.0,
        keep_with_next=True,
    )

    # 5. 二级标题 & 三级标题
    p_h2 = doc.add_paragraph(f"{ANCHOR_PREFIXES['h2']}（一）合同订立与款项交付经过", style="Heading 2")
    _style_paragraph_format(
        p_h2,
        font_family="宋体",
        size_pt=14.0,
        bold=True,
        line_spacing=1.5,
        space_before_pt=8.0,
        space_after_pt=4.0,
        keep_with_next=True,
    )

    p_h3 = doc.add_paragraph(f"{ANCHOR_PREFIXES['h3']}1. 借款合意达成与银行转账交付", style="Heading 3")
    _style_paragraph_format(
        p_h3,
        font_family="宋体",
        size_pt=14.0,
        bold=True,
        line_spacing=1.5,
        space_before_pt=4.0,
        space_after_pt=2.0,
        keep_with_next=True,
    )

    # 6. 正文示例（多行，便于直观调整行距/段距/首行缩进/字号）
    p_body = doc.add_paragraph(
        f"{ANCHOR_PREFIXES['body']}2025 年 1 月 15 日，原告与被告签订《借款合同》（编号：JK-2025-001），"
        "明确约定原告向被告出借资金人民币壹佰万元整（¥1,000,000.00），借款期限自 2025 年 1 月 16 日起"
        "至 2026 年 1 月 15 日止，逾期还款应按合同约定承担违约利息。合同签署当日，原告即通过"
        "银行对公账户向被告指定收款账户足额汇入借款本金人民币壹佰万元整，全面履行了出借义务。"
    )
    _style_paragraph_format(
        p_body,
        font_family="宋体",
        size_pt=14.0,
        bold=False,
        alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
        line_spacing=1.5,
        space_before_pt=0.0,
        space_after_pt=4.0,
        first_line_chars=2.0,
    )

    p_h3_2 = doc.add_paragraph("2. 逾期违约及书面催告情况", style="Heading 3")
    _style_paragraph_format(
        p_h3_2,
        font_family="宋体",
        size_pt=14.0,
        bold=True,
        line_spacing=1.5,
        space_before_pt=6.0,
        space_after_pt=2.0,
        keep_with_next=True,
    )
    p_body_2 = doc.add_paragraph(
        "借款期限届满后，被告未能依约偿还任何本金及利息。原告于 2026 年 2 月 10 日、2026 年 6 月 18 日"
        "两次通过邮政特快专递向被告住所地寄送《催收通知书》，并通过微信工作群多次提醒，被告均未予以积极回应，"
        "其行为已构成根本违约，严重损害了原告的合法财产权益。"
    )
    _style_paragraph_format(
        p_body_2,
        font_family="宋体",
        size_pt=14.0,
        bold=False,
        alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
        line_spacing=1.5,
        space_before_pt=0.0,
        space_after_pt=4.0,
        first_line_chars=2.0,
    )

    # 7. 二级标题：证据清单表格示例（4 列 × 表头 + 4 行数据）
    p_h2_evi = doc.add_paragraph("（二）主要证据清单", style="Heading 2")
    _style_paragraph_format(
        p_h2_evi,
        font_family="宋体",
        size_pt=14.0,
        bold=True,
        line_spacing=1.5,
        space_before_pt=8.0,
        space_after_pt=4.0,
        keep_with_next=True,
    )

    table = doc.add_table(rows=5, cols=4)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(table, 0.5, "#333333")
    col_widths_mm = [16.0, 44.0, 32.0, 54.0]
    _set_table_col_widths_mm(table, col_widths_mm)

    hdr_texts = ("序号", f"{ANCHOR_PREFIXES['table_header']}证据名称", "证据来源", "证明目的")
    _mark_row_flags(table.rows[0], is_header=True, cant_split=True)
    for idx, text in enumerate(hdr_texts):
        cell = table.rows[0].cells[idx]
        _set_cell_shading(cell, "F3F4F6")
        _set_cell_margins(cell, 90, 90, 100, 100)
        cell_p = cell.paragraphs[0]
        cell_p.text = text
        _style_paragraph_format(
            cell_p,
            font_family="宋体",
            size_pt=10.5,
            bold=True,
            alignment=WD_ALIGN_PARAGRAPH.CENTER,
            line_spacing=1.25,
        )

    evidence_rows = (
        ("1", f"{ANCHOR_PREFIXES['table_body']}《借款合同》", "原件复印件", "证明双方借贷合意、本金金额及还款期限"),
        ("2", "银行电子回单", "银行网银导出", "证明原告已足额交付借款 1,000,000.00 元"),
        ("3", "《催收通知书》及快递回执", "邮政记录", "证明原告已多次履行书面催告义务"),
        ("4", "微信沟通记录截图", "当事人手机", "证明被告认可欠款事实及逾期未还状态"),
    )
    for r_idx, row_vals in enumerate(evidence_rows, start=1):
        row = table.rows[r_idx]
        _mark_row_flags(row, is_header=False, cant_split=True)
        for c_idx, text in enumerate(row_vals):
            cell = row.cells[c_idx]
            _set_cell_margins(cell, 75, 75, 100, 100)
            cell_p = cell.paragraphs[0]
            cell_p.text = text
            _style_paragraph_format(
                cell_p,
                font_family="宋体",
                size_pt=10.5,
                bold=False,
                alignment=WD_ALIGN_PARAGRAPH.CENTER if c_idx == 0 else WD_ALIGN_PARAGRAPH.LEFT,
                line_spacing=1.25,
            )

    # 8. 二级标题：法律依据
    p_h2_law = doc.add_paragraph("（三）法律依据", style="Heading 2")
    _style_paragraph_format(
        p_h2_law,
        font_family="宋体",
        size_pt=14.0,
        bold=True,
        line_spacing=1.5,
        space_before_pt=10.0,
        space_after_pt=4.0,
        keep_with_next=True,
    )
    p_law_body = doc.add_paragraph(
        "依据《中华人民共和国民法典》第六百七十五条、第六百七十六条及《中华人民共和国民事诉讼法》"
        "相关规定，特向贵院提起民事诉讼，恳请依法支持原告全部诉讼请求。"
    )
    _style_paragraph_format(
        p_law_body,
        font_family="宋体",
        size_pt=14.0,
        bold=False,
        alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
        line_spacing=1.5,
        space_before_pt=0.0,
        space_after_pt=10.0,
        first_line_chars=2.0,
    )

    # 9. 落款签署区
    p_cizhi = doc.add_paragraph("此致")
    _style_paragraph_format(
        p_cizhi,
        font_family="宋体",
        size_pt=14.0,
        bold=False,
        alignment=WD_ALIGN_PARAGRAPH.LEFT,
        line_spacing=1.5,
        space_before_pt=10.0,
        space_after_pt=0.0,
        first_line_chars=2.0,
        keep_with_next=True,
    )
    p_court = doc.add_paragraph("北京市海淀区人民法院")
    _style_paragraph_format(
        p_court,
        font_family="宋体",
        size_pt=14.0,
        bold=False,
        alignment=WD_ALIGN_PARAGRAPH.LEFT,
        line_spacing=1.5,
        space_before_pt=0.0,
        space_after_pt=16.0,
        keep_with_next=True,
    )
    p_sig = doc.add_paragraph(f"{ANCHOR_PREFIXES['signature']}具状人：示例科技有限责任公司（盖章）")
    _style_paragraph_format(
        p_sig,
        font_family="宋体",
        size_pt=14.0,
        bold=False,
        alignment=WD_ALIGN_PARAGRAPH.RIGHT,
        line_spacing=1.5,
        space_before_pt=4.0,
        space_after_pt=2.0,
    )
    for extra_sig in ("法定代表人：张三", "委托诉讼代理人：王律师", "2026 年 12 月 26 日"):
        p_s = doc.add_paragraph(extra_sig)
        _style_paragraph_format(
            p_s,
            font_family="宋体",
            size_pt=14.0,
            bold=False,
            alignment=WD_ALIGN_PARAGRAPH.RIGHT,
            line_spacing=1.5,
            space_before_pt=0.0,
            space_after_pt=2.0,
        )

    # 10. 附件清单
    p_att = doc.add_paragraph("附：1. 本起诉状副本 2 份；2. 证据目录及证据材料复印件 1 套。")
    _style_paragraph_format(
        p_att,
        font_family="宋体",
        size_pt=12.0,
        bold=False,
        alignment=WD_ALIGN_PARAGRAPH.LEFT,
        line_spacing=1.4,
        space_before_pt=14.0,
        space_after_pt=14.0,
    )

    # 11. 底部使用说明卡片（不含任何示例锚点前缀，不影响提取）
    tip_tbl = doc.add_table(rows=1, cols=1)
    tip_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tip_tbl, 0.5, "#CBD5E1")
    tip_cell = tip_tbl.rows[0].cells[0]
    _set_cell_shading(tip_cell, "F8FAFC")
    _set_cell_margins(tip_cell, 110, 110, 160, 160)
    _mark_row_flags(tip_tbl.rows[0], cant_split=True)
    tip_title_p = tip_cell.paragraphs[0]
    tip_title_p.text = "模板修改指引（上传前请阅读）"
    _style_paragraph_format(
        tip_title_p,
        font_family="宋体",
        size_pt=10.5,
        bold=True,
        alignment=WD_ALIGN_PARAGRAPH.LEFT,
        line_spacing=1.4,
        space_after_pt=2.0,
    )
    for tip_line in (
        "1. 请勿修改或删除带有「【……示例】」前缀的文字，系统依靠这些位置精准识别各级格式。",
        "2. 直接在 Word 或 WPS 中调整纸张大小、页边距、各级字体/字号/加粗/颜色、行间距、段前段后间距、首行缩进、表格边框、页眉与页脚。",
        "3. 保存为 .docx 或 .dotx 后回到「设置 → 文档模板」上传并启用，后续起草与导出将自动套用此排版规范。",
    ):
        tp = tip_cell.add_paragraph(tip_line)
        _style_paragraph_format(
            tp,
            font_family="宋体",
            size_pt=9.5,
            bold=False,
            alignment=WD_ALIGN_PARAGRAPH.LEFT,
            line_spacing=1.35,
            space_after_pt=1.0,
        )

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _iter_style_chain(style: Any) -> Iterator[Any]:
    seen: set[int] = set()
    cur = style
    while cur is not None and id(cur) not in seen:
        seen.add(id(cur))
        yield cur
        cur = getattr(cur, "base_style", None)


def _get_doc_defaults(doc: Any) -> tuple[Any | None, Any | None]:
    styles_el = getattr(getattr(doc, "styles", None), "element", None)
    if styles_el is None:
        return None, None
    defaults = styles_el.find(qn("w:docDefaults"))
    if defaults is None:
        return None, None
    r_pr_def = defaults.find(qn("w:rPrDefault"))
    p_pr_def = defaults.find(qn("w:pPrDefault"))
    return (
        r_pr_def.find(qn("w:rPr")) if r_pr_def is not None else None,
        p_pr_def.find(qn("w:pPr")) if p_pr_def is not None else None,
    )


def _extract_rpr_props(r_pr: Any | None) -> dict[str, Any]:
    if r_pr is None:
        return {}
    out: dict[str, Any] = {}
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is not None:
        ea = _clean_font_name(r_fonts.get(qn("w:eastAsia")))
        asc = _clean_font_name(r_fonts.get(qn("w:ascii")) or r_fonts.get(qn("w:hAnsi")))
        cs = _clean_font_name(r_fonts.get(qn("w:cs")))
        if ea or asc or cs:
            out["font_family"] = ea or asc or cs
        if asc and ea and asc != ea:
            out["latin_font_family"] = asc
    sz = r_pr.find(qn("w:sz"))
    if sz is not None:
        raw_sz = sz.get(qn("w:val"))
        try:
            pt = round(int(str(raw_sz)) / 2.0, 1)
            if 5.0 <= pt <= 72.0:
                out["font_size_pt"] = pt
        except (TypeError, ValueError):
            pass
    b = _parse_bool_toggle(r_pr.find(qn("w:b")))
    if b is not None:
        out["bold"] = b
    i = _parse_bool_toggle(r_pr.find(qn("w:i")))
    if i is not None:
        out["italic"] = i
    color = r_pr.find(qn("w:color"))
    if color is not None:
        hex_val = _hex_color(color.get(qn("w:val")))
        if hex_val:
            out["color_hex"] = hex_val
    return out


def _extract_ppr_props(p_pr: Any | None) -> dict[str, Any]:
    if p_pr is None:
        return {}
    out: dict[str, Any] = {}
    jc = p_pr.find(qn("w:jc"))
    if jc is not None:
        align = _ALIGN_FROM_XML.get(str(jc.get(qn("w:val")) or "").strip().lower())
        if align:
            out["alignment"] = align

    spacing = p_pr.find(qn("w:spacing"))
    if spacing is not None:
        before_pt = _twips_to_pt(spacing.get(qn("w:before")))
        if before_pt is not None and before_pt >= 0:
            out["space_before_pt"] = before_pt
        after_pt = _twips_to_pt(spacing.get(qn("w:after")))
        if after_pt is not None and after_pt >= 0:
            out["space_after_pt"] = after_pt
        raw_line = spacing.get(qn("w:line"))
        if raw_line is not None:
            rule = str(spacing.get(qn("w:lineRule")) or "auto").strip().lower()
            try:
                line_num = int(str(raw_line))
            except (TypeError, ValueError):
                line_num = 0
            if line_num > 0:
                if rule in ("exact", "atleast"):
                    out["line_spacing_mode"] = "exact" if rule == "exact" else "at_least"
                    out["line_spacing_value"] = round(line_num / 20.0, 2)
                else:
                    out["line_spacing_mode"] = "multiple"
                    out["line_spacing_value"] = round(line_num / 240.0, 2)

    ind = p_pr.find(qn("w:ind"))
    if ind is not None:
        raw_fl_chars = ind.get(qn("w:firstLineChars"))
        raw_fl = ind.get(qn("w:firstLine"))
        if raw_fl_chars is not None:
            try:
                out["first_line_indent_chars"] = round(int(str(raw_fl_chars)) / 100.0, 2)
            except (TypeError, ValueError):
                pass
        if raw_fl is not None:
            fl_pt = _twips_to_pt(raw_fl)
            if fl_pt is not None and fl_pt >= 0:
                out["first_line_indent_pt"] = fl_pt
    return out


def _extract_effective_paragraph_style(
    doc: Any,
    paragraph: Any,
    *,
    source_label: str,
) -> dict[str, Any]:
    """按「docDefaults → 段落样式继承链 → 段落 pPr/rPr → 主体 Run」逐层覆盖解析最终格式。"""
    doc_rpr_def, doc_ppr_def = _get_doc_defaults(doc)
    merged: dict[str, Any] = {}
    merged.update(_extract_ppr_props(doc_ppr_def))
    merged.update(_extract_rpr_props(doc_rpr_def))

    p_style = getattr(paragraph, "style", None)
    for st in reversed(list(_iter_style_chain(p_style))):
        st_el = getattr(st, "element", None)
        if st_el is None:
            continue
        merged.update(_extract_ppr_props(st_el.find(qn("w:pPr"))))
        merged.update(_extract_rpr_props(st_el.find(qn("w:rPr"))))

    p_pr = paragraph._p.find(qn("w:pPr"))
    if p_pr is not None:
        merged.update(_extract_ppr_props(p_pr))
        merged.update(_extract_rpr_props(p_pr.find(qn("w:rPr"))))

    # 选最长非空文本 run 作为该段直接格式代表（避免空白符或句末标点 run 误导）
    non_empty_runs = [r for r in paragraph.runs if (r.text or "").strip()]
    primary_run = max(non_empty_runs, key=lambda r: len((r.text or "").strip()), default=None)
    if primary_run is not None:
        r_style = getattr(primary_run, "style", None)
        for st in reversed(list(_iter_style_chain(r_style))):
            st_el = getattr(st, "element", None)
            if st_el is not None:
                merged.update(_extract_rpr_props(st_el.find(qn("w:rPr"))))
        merged.update(_extract_rpr_props(primary_run._r.find(qn("w:rPr"))))

    if (
        "first_line_indent_chars" not in merged
        and merged.get("first_line_indent_pt")
        and merged.get("font_size_pt")
    ):
        pt_val = float(merged["first_line_indent_pt"])
        fs_val = float(merged["font_size_pt"])
        if fs_val > 0 and pt_val > 0:
            merged["first_line_indent_chars"] = round(pt_val / fs_val, 2)

    merged["source"] = source_label
    return merged


def _extract_named_style_entry(doc: Any, candidate_names: tuple[str, ...]) -> dict[str, Any] | None:
    doc_rpr_def, doc_ppr_def = _get_doc_defaults(doc)
    for name in candidate_names:
        try:
            st = doc.styles[name]
        except KeyError:
            continue
        merged: dict[str, Any] = {}
        merged.update(_extract_ppr_props(doc_ppr_def))
        merged.update(_extract_rpr_props(doc_rpr_def))
        for chain_st in reversed(list(_iter_style_chain(st))):
            el = getattr(chain_st, "element", None)
            if el is None:
                continue
            merged.update(_extract_ppr_props(el.find(qn("w:pPr"))))
            merged.update(_extract_rpr_props(el.find(qn("w:rPr"))))
        if merged:
            merged["source"] = "style"
            return merged
    return None


def _extract_table_border(table: Any) -> tuple[float | None, str | None]:
    def _pick_from(borders_el: Any) -> tuple[float | None, str | None]:
        if borders_el is None:
            return None, None
        for side in _BORDER_SIDES:
            el = borders_el.find(qn(f"w:{side}"))
            if el is None:
                continue
            val = str(el.get(qn("w:val")) or "").strip().lower()
            if val in ("none", "nil", ""):
                continue
            raw_sz = el.get(qn("w:sz"))
            try:
                border_pt = round(int(str(raw_sz)) / 8.0, 2)
            except (TypeError, ValueError):
                continue
            color_hex = _hex_color(el.get(qn("w:color")))
            return border_pt, color_hex
        return None, None

    tbl_pr = table._tbl.tblPr
    if tbl_pr is not None:
        res = _pick_from(tbl_pr.find(qn("w:tblBorders")))
        if res[0] is not None:
            return res
    for row in table.rows[:2]:
        for cell in row.cells[:2]:
            tc_pr = cell._tc.tcPr
            if tc_pr is not None:
                res = _pick_from(tc_pr.find(qn("w:tcBorders")))
                if res[0] is not None:
                    return res
    return None, None


def _extract_page_info(doc: Any) -> dict[str, Any]:
    if not doc.sections:
        return {}
    sec = doc.sections[0]
    width_mm = _emu_to_mm(sec.page_width)
    height_mm = _emu_to_mm(sec.page_height)
    orientation = "landscape" if (width_mm and height_mm and width_mm > height_mm) else "portrait"
    return {
        "width_mm": width_mm,
        "height_mm": height_mm,
        "margin_top_mm": _emu_to_mm(sec.top_margin),
        "margin_bottom_mm": _emu_to_mm(sec.bottom_margin),
        "margin_left_mm": _emu_to_mm(sec.left_margin),
        "margin_right_mm": _emu_to_mm(sec.right_margin),
        "orientation": orientation,
    }


def _extract_header_footer_info(doc: Any) -> dict[str, Any]:
    header_texts: list[str] = []
    footer_texts: list[str] = []
    has_page_field = False
    for sec in doc.sections:
        for hdr in (sec.header, sec.first_page_header):
            try:
                for p in hdr.paragraphs:
                    t = (p.text or "").strip()
                    if t and t not in header_texts:
                        header_texts.append(t)
            except Exception:  # noqa: BLE001
                continue
        for ftr in (sec.footer, sec.first_page_footer):
            try:
                for p in ftr.paragraphs:
                    t = (p.text or "").strip()
                    if t and t not in footer_texts:
                        footer_texts.append(t)
                    for node in p._p.iter(qn("w:instrText")):
                        if re.search(r"\bPAGE\b", node.text or ""):
                            has_page_field = True
            except Exception:  # noqa: BLE001
                continue
    return {
        "has_header": bool(header_texts),
        "header_text": " / ".join(header_texts)[:120],
        "has_footer": bool(footer_texts),
        "footer_text": " / ".join(footer_texts)[:120],
        "has_page_field": has_page_field,
    }


def _match_anchor_styles(doc: Any) -> tuple[dict[str, dict[str, Any]], dict[str, Any], list[str]]:
    styles: dict[str, dict[str, Any]] = {}
    table_info: dict[str, Any] = {}
    matched: list[str] = []

    for p in doc.paragraphs:
        text = (p.text or "").strip()
        if not text:
            continue
        for key in _BODY_LEVEL_ANCHORS:
            prefix = ANCHOR_PREFIXES[key]
            if text.startswith(prefix) and key not in styles:
                styles[key] = _extract_effective_paragraph_style(doc, p, source_label="anchor")
                matched.append(key)
                break

    for tbl in doc.tables:
        border_pt, border_color = _extract_table_border(tbl)
        for r_idx, row in enumerate(tbl.rows):
            for cell in row.cells:
                for p in cell.paragraphs:
                    t = (p.text or "").strip()
                    if t.startswith(ANCHOR_PREFIXES["table_header"]) and "table_header" not in styles:
                        styles["table_header"] = _extract_effective_paragraph_style(doc, p, source_label="anchor")
                        matched.append("table_header")
                        if border_pt is not None and "border_pt" not in table_info:
                            table_info["border_pt"] = border_pt
                        if border_color and "border_color_hex" not in table_info:
                            table_info["border_color_hex"] = border_color
                    elif t.startswith(ANCHOR_PREFIXES["table_body"]) and "table_body" not in styles:
                        styles["table_body"] = _extract_effective_paragraph_style(doc, p, source_label="anchor")
                        matched.append("table_body")
                        if border_pt is not None and "border_pt" not in table_info:
                            table_info["border_pt"] = border_pt
                        if border_color and "border_color_hex" not in table_info:
                            table_info["border_color_hex"] = border_color
            if r_idx >= 5:
                break

    return styles, table_info, matched


def _infer_heuristic_styles(doc: Any, styles: dict[str, dict[str, Any]], table_info: dict[str, Any]) -> None:
    non_empty = [p for p in doc.paragraphs if (p.text or "").strip()]
    style_candidates: dict[str, tuple[str, ...]] = {
        "title": ("Title", "标题"),
        "h1": ("Heading 1", "标题 1"),
        "h2": ("Heading 2", "标题 2"),
        "h3": ("Heading 3", "标题 3"),
        "body": ("Normal", "正文"),
    }

    # 先从真实段落直接格式启发式采样
    body_samples: list[dict[str, Any]] = []
    for idx, p in enumerate(non_empty):
        text = (p.text or "").strip()
        st_name = str(getattr(getattr(p, "style", None), "name", "") or "")
        if "title" not in styles and re.search(r"(^Title$|^标题$)", st_name, re.I):
            styles["title"] = _extract_effective_paragraph_style(doc, p, source_label="style")
        elif "h1" not in styles and re.search(r"(Heading\s*1|标题\s*1)", st_name, re.I):
            styles["h1"] = _extract_effective_paragraph_style(doc, p, source_label="style")
        elif "h2" not in styles and re.search(r"(Heading\s*2|标题\s*2)", st_name, re.I):
            styles["h2"] = _extract_effective_paragraph_style(doc, p, source_label="style")
        elif "h3" not in styles and re.search(r"(Heading\s*3|标题\s*3)", st_name, re.I):
            styles["h3"] = _extract_effective_paragraph_style(doc, p, source_label="style")
        elif "h1" not in styles and _HEADING_1_RE.match(text) and len(text) <= 45:
            styles["h1"] = _extract_effective_paragraph_style(doc, p, source_label="inferred")
        elif "h2" not in styles and _HEADING_2_RE.match(text) and len(text) <= 45:
            styles["h2"] = _extract_effective_paragraph_style(doc, p, source_label="inferred")
        elif "h3" not in styles and _HEADING_3_RE.match(text) and len(text) <= 45:
            styles["h3"] = _extract_effective_paragraph_style(doc, p, source_label="inferred")
        elif "signature" not in styles and _SIGNATURE_RE.match(text) and len(text) <= 40:
            styles["signature"] = _extract_effective_paragraph_style(doc, p, source_label="inferred")
        elif idx >= 1 and len(text) >= 15 and not _SIGNATURE_RE.match(text):
            body_samples.append(_extract_effective_paragraph_style(doc, p, source_label="inferred"))

    if "body" not in styles:
        if body_samples:
            chosen = dict(body_samples[0])
            for field in (
                "font_family",
                "font_size_pt",
                "line_spacing_mode",
                "line_spacing_value",
                "first_line_indent_chars",
                "alignment",
                "space_before_pt",
                "space_after_pt",
            ):
                vals = [s[field] for s in body_samples if field in s and s[field] is not None]
                if vals:
                    chosen[field] = Counter(vals).most_common(1)[0][0]
            chosen["source"] = "inferred"
            styles["body"] = chosen
        else:
            named_body = _extract_named_style_entry(doc, style_candidates["body"])
            if named_body:
                styles["body"] = named_body

    # 若首段未命中 Title 样式，检查首段是否为居中/大号/加粗短标题
    if "title" not in styles and non_empty:
        first_p = non_empty[0]
        first_text = (first_p.text or "").strip()
        first_props = _extract_effective_paragraph_style(doc, first_p, source_label="inferred")
        body_fs = float((styles.get("body") or {}).get("font_size_pt") or 12.0)
        first_fs = float(first_props.get("font_size_pt") or 0.0)
        is_short_title = 2 <= len(first_text) <= 40 and not first_text.endswith(("。", "；", "："))
        if is_short_title and (
            first_props.get("alignment") == "center"
            or first_fs >= body_fs + 2.0
            or first_props.get("bold") is True
        ):
            styles["title"] = first_props

    # 命名样式兜底补齐缺失层级
    for key, names in style_candidates.items():
        if key not in styles:
            fallback = _extract_named_style_entry(doc, names)
            if fallback:
                styles[key] = fallback

    # 表格兜底采样
    if doc.tables:
        tbl = doc.tables[0]
        border_pt, border_color = _extract_table_border(tbl)
        if border_pt is not None and "border_pt" not in table_info:
            table_info["border_pt"] = border_pt
        if border_color and "border_color_hex" not in table_info:
            table_info["border_color_hex"] = border_color
        if tbl.rows and "table_header" not in styles:
            for cell in tbl.rows[0].cells:
                p = next((cp for cp in cell.paragraphs if (cp.text or "").strip()), None)
                if p is not None:
                    styles["table_header"] = _extract_effective_paragraph_style(doc, p, source_label="inferred")
                    break
        if len(tbl.rows) >= 2 and "table_body" not in styles:
            for cell in tbl.rows[1].cells:
                p = next((cp for cp in cell.paragraphs if (cp.text or "").strip()), None)
                if p is not None:
                    styles["table_body"] = _extract_effective_paragraph_style(doc, p, source_label="inferred")
                    break


def extract_template_style_profile_from_document(doc: Any) -> dict[str, Any]:
    """从已打开的 `python-docx` Document 对象提取完整版式特征（避免重复解包 ZIP）。"""
    keywords = str(getattr(doc.core_properties, "keywords", "") or "")
    has_marker = STARTER_TEMPLATE_MARKER in keywords

    anchor_styles, table_info, matched_anchors = _match_anchor_styles(doc)
    body_anchor_hits = sum(1 for a in matched_anchors if a in _BODY_LEVEL_ANCHORS)
    is_starter = has_marker or body_anchor_hits >= 2
    extraction_mode = "starter_anchor" if is_starter else "heuristic"

    styles: dict[str, dict[str, Any]] = dict(anchor_styles)
    _infer_heuristic_styles(doc, styles, table_info)

    hdr_style = styles.get("table_header") or {}
    t_body_style = styles.get("table_body") or {}
    for k in ("font_family", "font_size_pt", "bold"):
        if k in hdr_style:
            table_info.setdefault(f"header_{k}", hdr_style[k])
    for k in ("font_family", "font_size_pt"):
        if k in t_body_style:
            table_info.setdefault(f"body_{k}", t_body_style[k])

    expected_anchors = list(ANCHOR_PREFIXES.keys())
    header_footer = _extract_header_footer_info(doc)
    if header_footer.get("header_text", "").startswith(ANCHOR_PREFIXES["header"]):
        matched_anchors.append("header")
    if header_footer.get("footer_text", "").startswith(ANCHOR_PREFIXES["footer"]):
        matched_anchors.append("footer")
    missing_anchors = [a for a in expected_anchors if a not in matched_anchors] if is_starter else []

    return {
        "schema_version": STYLE_PROFILE_SCHEMA_VERSION,
        "extraction_mode": extraction_mode,
        "is_starter_template": is_starter,
        "page": _extract_page_info(doc),
        "styles": {k: v for k, v in styles.items() if k in _STYLE_KEYS and isinstance(v, dict)},
        "table": table_info,
        "header_footer": header_footer,
        "matched_anchors": sorted(set(matched_anchors)),
        "missing_anchors": missing_anchors,
    }


def extract_template_style_profile(source: Union[Path, str, bytes, bytearray]) -> dict[str, Any]:
    """提取 `.docx` / `.dotx` 模板的完整版式特征（锚点精准模式 + 通用兜底模式）。"""
    return extract_template_style_profile_from_document(_load_docx_for_read(source))


def _apply_paragraph_spec(paragraph: Any, spec: dict[str, Any], *, allow_indent: bool) -> None:
    align_key = spec.get("alignment")
    if isinstance(align_key, str) and align_key in _ALIGN_TO_WD:
        paragraph.alignment = _ALIGN_TO_WD[align_key]

    pf = paragraph.paragraph_format
    ls_mode = spec.get("line_spacing_mode")
    ls_val = spec.get("line_spacing_value")
    if isinstance(ls_val, (int, float)) and ls_val > 0:
        if ls_mode == "exact":
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.line_spacing = Pt(float(ls_val))
        elif ls_mode == "at_least":
            pf.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
            pf.line_spacing = Pt(float(ls_val))
        else:
            pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            pf.line_spacing = float(ls_val)

    space_before = spec.get("space_before_pt")
    if isinstance(space_before, (int, float)) and space_before >= 0:
        pf.space_before = Pt(float(space_before))
    space_after = spec.get("space_after_pt")
    if isinstance(space_after, (int, float)) and space_after >= 0:
        pf.space_after = Pt(float(space_after))

    if allow_indent:
        fl_chars = spec.get("first_line_indent_chars")
        fl_pt = spec.get("first_line_indent_pt")
        fs_pt = spec.get("font_size_pt")
        if isinstance(fl_chars, (int, float)) and fl_chars >= 0:
            _set_first_line_indent_chars(
                paragraph,
                float(fl_chars),
                float(fs_pt) if isinstance(fs_pt, (int, float)) else None,
            )
        elif isinstance(fl_pt, (int, float)) and fl_pt >= 0:
            p_pr = paragraph._p.get_or_add_pPr()
            ind = p_pr.find(qn("w:ind"))
            if ind is None:
                ind = OxmlElement("w:ind")
                p_pr.append(ind)
            if ind.get(qn("w:firstLineChars")) is not None:
                del ind.attrib[qn("w:firstLineChars")]
            ind.set(qn("w:firstLine"), str(round(float(fl_pt) * 20)))
    else:
        _set_first_line_indent_chars(paragraph, 0.0)

    font_family = _clean_font_name(spec.get("font_family"))
    latin_font = _clean_font_name(spec.get("latin_font_family"))
    font_size = spec.get("font_size_pt")
    bold = spec.get("bold")
    italic = spec.get("italic")
    color_hex = _hex_color(spec.get("color_hex"))

    for run in paragraph.runs:
        if font_family or latin_font:
            _apply_run_font(run, font_family, latin_font)
        if isinstance(font_size, (int, float)) and 5.0 <= float(font_size) <= 72.0:
            run.font.size = Pt(float(font_size))
        if isinstance(bold, bool):
            run.font.bold = bold
        if isinstance(italic, bool):
            run.font.italic = italic
        if color_hex:
            run.font.color.rgb = RGBColor(
                int(color_hex[1:3], 16),
                int(color_hex[3:5], 16),
                int(color_hex[5:7], 16),
            )


def _classify_paragraph_role(paragraph: Any, index: int) -> str:
    style_name = str(getattr(getattr(paragraph, "style", None), "name", "") or "")
    text = (paragraph.text or "").strip()
    if re.search(r"(^Title$|^标题$)", style_name, re.I):
        return "title"
    if re.search(r"(Heading\s*1|标题\s*1)", style_name, re.I):
        return "h1"
    if re.search(r"(Heading\s*2|标题\s*2)", style_name, re.I):
        return "h2"
    if re.search(r"(Heading\s*3|标题\s*3)", style_name, re.I):
        return "h3"
    if index == 0 and 2 <= len(text) <= 40 and not text.endswith(("。", "；", "：")):
        return "title"
    if _SIGNATURE_RE.match(text) and len(text) <= 60:
        return "signature"
    if _HEADING_1_RE.match(text) and len(text) <= 45:
        return "h1"
    if _HEADING_2_RE.match(text) and len(text) <= 45:
        return "h2"
    if _HEADING_3_RE.match(text) and len(text) <= 45:
        return "h3"
    return "body"


def apply_style_profile_to_document(doc: Any, style_profile: dict[str, Any] | None) -> None:
    """无论提取模式为何，均按提取的 `style_profile` 覆盖文档页面、样式、段落与表格格式。"""
    if not isinstance(style_profile, dict):
        return

    page = style_profile.get("page")
    if isinstance(page, dict):
        for sec in doc.sections:
            for key, attr in (
                ("width_mm", "page_width"),
                ("height_mm", "page_height"),
                ("margin_top_mm", "top_margin"),
                ("margin_bottom_mm", "bottom_margin"),
                ("margin_left_mm", "left_margin"),
                ("margin_right_mm", "right_margin"),
            ):
                val = page.get(key)
                if isinstance(val, (int, float)) and val > 0:
                    setattr(sec, attr, Mm(float(val)))

    styles = style_profile.get("styles")
    if not isinstance(styles, dict):
        styles = {}

    # 同步回写命名样式定义，保证 Word 打开时样式面板一致
    for profile_key, style_names in (
        ("body", ("Normal",)),
        ("title", ("Title",)),
        ("h1", ("Heading 1",)),
        ("h2", ("Heading 2",)),
        ("h3", ("Heading 3",)),
    ):
        spec = styles.get(profile_key)
        if not isinstance(spec, dict):
            continue
        for name in style_names:
            try:
                st = doc.styles[name]
            except KeyError:
                continue
            r_pr = st.element.get_or_add_rPr()
            _set_xml_rfonts(
                r_pr,
                _clean_font_name(spec.get("font_family")),
                _clean_font_name(spec.get("latin_font_family")),
            )
            fs = spec.get("font_size_pt")
            if isinstance(fs, (int, float)) and 5.0 <= float(fs) <= 72.0:
                st.font.size = Pt(float(fs))
            if isinstance(spec.get("bold"), bool):
                st.font.bold = spec["bold"]

    # 遍历正文段落按角色强覆盖格式
    non_empty_idx = 0
    for paragraph in doc.paragraphs:
        if not (paragraph.text or "").strip():
            continue
        role = _classify_paragraph_role(paragraph, non_empty_idx)
        non_empty_idx += 1
        spec = styles.get(role) or styles.get("body")
        if isinstance(spec, dict):
            _apply_paragraph_spec(paragraph, spec, allow_indent=(role == "body"))

    # 覆盖表格边框与单元格段落格式
    table_info = style_profile.get("table") if isinstance(style_profile.get("table"), dict) else {}
    border_pt = table_info.get("border_pt")
    border_color = _hex_color(table_info.get("border_color_hex")) or "#333333"
    hdr_spec = styles.get("table_header")
    t_body_spec = styles.get("table_body")
    for tbl in doc.tables:
        if isinstance(border_pt, (int, float)) and 0.25 <= float(border_pt) <= 6.0:
            _set_table_borders(tbl, float(border_pt), border_color)
        for r_idx, row in enumerate(tbl.rows):
            cell_spec = hdr_spec if r_idx == 0 and isinstance(hdr_spec, dict) else t_body_spec
            if not isinstance(cell_spec, dict):
                continue
            for cell in row.cells:
                for p in cell.paragraphs:
                    if (p.text or "").strip():
                        _apply_paragraph_spec(p, cell_spec, allow_indent=False)


__all__ = [
    "ANCHOR_PREFIXES",
    "STARTER_TEMPLATE_FILENAME",
    "STARTER_TEMPLATE_MARKER",
    "STYLE_PROFILE_SCHEMA_VERSION",
    "apply_style_profile_to_document",
    "build_starter_template_docx",
    "extract_template_style_profile",
    "extract_template_style_profile_from_document",
]
