"""test_word_skill_layout — 配置三层优先级、分页连续性、表格治理与双字体（T01 Red）

覆盖 tasks.md T01：
  1. 用户显式配置 > 文种版式预设 > #545 默认基线 的三层优先级；
  2. 附件独立新页分页与落款 keep_with_next；
  3. 表格治理原语（tblHeader/cantSplit/浅灰表头/垂直居中/缩进清零/108 dxa 边距）与列语义对齐；
  4. 可选双字体（中文 eastAsia + 西文 ascii/hAnsi）与单字体白名单豁免。
"""

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt

from docx_kit.docx_pagination import (
    apply_attachment_page_breaks,
    apply_signature_keep_with_next,
)
from docx_kit.docx_styles import setup_styles, set_font_run
from docx_kit.docx_table_renderer import (
    apply_semantic_column_alignment,
    render_table,
)
from docx_kit.docx_font_sanitizer import apply_rfonts_element, sanitize_docx_fonts
from docx_kit.genre_profiles import GENRE_PRESETS
from docx_kit.template_config import (
    JUDICIAL_BODY_FONT_SIZE_PT,
    _extract_explicit_user_overrides,
    get_judicial_document_template,
    resolve_genre_template,
)


# ─── 1. 三层配置优先级 ───────────────────────────────────────────────
def test_explicit_user_override_beats_genre_preset():
    cfg = resolve_genre_template(
        "complaint", {"bodyFontSizePt": 15.0, "fontFamily": "仿宋"}
    )
    assert cfg.body_font_size_pt == 15.0
    assert cfg.font_family == "仿宋"
    # 未显式覆盖的键由文种预设填充（而非 #545 基线）
    preset = GENRE_PRESETS["complaint"]
    assert cfg.margin_left_mm == preset["margin_left_mm"]
    assert cfg.genre_preset == "complaint"


def test_genre_preset_beats_hash545_baseline():
    base = get_judicial_document_template(None)
    letter = resolve_genre_template("letter")
    assert letter.genre_preset == "letter"
    assert letter.body_font_size_pt == GENRE_PRESETS["letter"]["body_font_size_pt"]
    assert letter.body_font_size_pt != JUDICIAL_BODY_FONT_SIZE_PT
    assert base.genre_preset == ""


def test_general_genre_falls_back_to_hash545_defaults():
    base = get_judicial_document_template(None)
    general = resolve_genre_template("general")
    assert general.body_font_size_pt == base.body_font_size_pt
    assert general.font_family == base.font_family
    assert general.margin_left_mm == base.margin_left_mm


def test_explicit_keys_only_are_tracked():
    overrides, explicit_keys = _extract_explicit_user_overrides(
        {"body_font_size_pt": 15, "unknown_key": "x"}
    )
    assert overrides == {"body_font_size_pt": 15.0, "body_font_size_px": 20.0}
    assert explicit_keys == {"body_font_size_pt"}

    assert _extract_explicit_user_overrides(None) == ({}, set())
    assert _extract_explicit_user_overrides({}) == ({}, set())


def test_user_partial_override_keeps_other_preset_keys():
    cfg = resolve_genre_template("contract", {"marginLeftMm": 25.0})
    preset = GENRE_PRESETS["contract"]
    assert cfg.margin_left_mm == 25.0
    assert cfg.body_font_size_pt == preset["body_font_size_pt"]


# ─── 2. 分页连续性与落款 ─────────────────────────────────────────────
def test_attachment_section_starts_new_page():
    doc = Document()
    doc.add_paragraph("正文第一段")
    doc.add_paragraph("附件一：证据清单")
    doc.add_paragraph("1. 借条")
    doc.add_paragraph("附件二：送达回证")
    doc.add_paragraph("—")

    count = apply_attachment_page_breaks(doc)
    paragraphs = [p.text for p in doc.paragraphs]
    target_idx = [i for i, t in enumerate(paragraphs) if t.startswith("附件一")]
    assert count == 2
    for idx in target_idx:
        assert doc.paragraphs[idx].paragraph_format.page_break_before is True


def test_attachment_page_break_is_idempotent():
    doc = Document()
    doc.add_paragraph("正文")
    doc.add_paragraph("附件1：清单")
    first = apply_attachment_page_breaks(doc)
    second = apply_attachment_page_breaks(doc)
    assert first == 1
    assert second == 1
    assert doc.paragraphs[1].paragraph_format.page_break_before is True


def test_signature_block_keep_with_next():
    doc = Document()
    doc.add_paragraph("此致")
    doc.add_paragraph("南京市鼓楼区人民法院")
    doc.add_paragraph("具状人：张三")
    doc.add_paragraph("二〇二五年三月一日")

    count = apply_signature_keep_with_next(doc)
    assert count >= 1
    signature = [p for p in doc.paragraphs if p.text.startswith("具状人")][0]
    assert signature.paragraph_format.keep_with_next is True


# ─── 3. 表格治理 ─────────────────────────────────────────────────────
def _tbl_flags(table):
    tbl_pr = table._tbl.tblPr
    return tbl_pr


def _cell_margins(cell):
    tc_pr = cell._tc.get_or_add_tcPr()
    return tc_pr.find(qn("w:tcMar"))


def test_table_header_governance():
    doc = Document()
    rows = [
        ["序号", "证据名称", "金额"],
        ["1", "借条", "500000"],
        ["2", "转账凭证", "500000"],
    ]
    table = render_table(doc, rows, source="markdown")

    assert table.style is not None
    header_row = table.rows[0]
    tr_pr = header_row._tr.get_or_add_trPr()
    assert tr_pr.find(qn("w:tblHeader")) is not None, "表头行必须标记 tblHeader"
    assert tr_pr.find(qn("w:cantSplit")) is not None, "表头行必须禁止跨页断裂"

    for cell in header_row.cells:
        tc_pr = cell._tc.get_or_add_tcPr()
        shd = tc_pr.find(qn("w:shd"))
        assert shd is not None and shd.get(qn("w:fill")) == "F2F2F2"
        tc_mar = _cell_margins(cell)
        assert tc_mar is not None, "单元格必须显式设置内边距"
        assert tc_mar.find(qn("w:left")).get(qn("w:w")) == "108"
        assert tc_mar.find(qn("w:right")).get(qn("w:w")) == "108"
        valign = tc_pr.find(qn("w:vAlign"))
        assert valign is not None and valign.get(qn("w:val")) == "center"
        for paragraph in cell.paragraphs:
            assert paragraph.alignment is not None
            assert paragraph.paragraph_format.first_line_indent == Pt(0)
        for run in cell.paragraphs[0].runs:
            assert run.bold is True


def test_table_data_rows_cannot_split():
    doc = Document()
    rows = [["序号", "名称"], ["1", "借条"]]
    table = render_table(doc, rows, source="prosemirror")
    for row in table.rows[1:]:
        assert row._tr.get_or_add_trPr().find(qn("w:cantSplit")) is not None


def test_borderless_signature_table():
    doc = Document()
    rows = [["甲方（签字）", "乙方（签字）"], ["", ""]]
    table = render_table(doc, rows, source="markdown", header_row=False, borderless=True)
    tbl_borders = table._tbl.tblPr.find(qn("w:tblBorders"))
    assert tbl_borders is not None
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = tbl_borders.find(qn(f"w:{edge}"))
        assert node is not None and node.get(qn("w:val")) == "none"


def test_semantic_column_alignment():
    doc = Document()
    rows = [["序号", "证据名称", "金额"], ["1", "借条", "500000"]]
    table = render_table(doc, rows, source="markdown")

    apply_semantic_column_alignment(table, ["index", "standard", "amount"])
    # 表头不受语义对齐覆盖（默认居中），数据行按列语义对齐
    data_row = table.rows[1]
    assert data_row.cells[0].paragraphs[0].alignment.value == 1  # CENTER
    assert data_row.cells[2].paragraphs[0].alignment.value == 2  # RIGHT

    # 显式对齐优先
    apply_semantic_column_alignment(table, ["index", "standard", "amount"], {0: "right"})
    assert table.rows[1].cells[0].paragraphs[0].alignment.value == 2


# ─── 4. 双字体与样式基线 ────────────────────────────────────────────
def test_bilingual_rfonts():
    doc = Document()
    p = doc.add_paragraph()
    run = p.add_run("Tilo 2025 合同")
    from docx_kit.template_config import get_judicial_document_template

    cfg = get_judicial_document_template({"latin_font_family": "Times New Roman"})
    set_font_run(run, cfg)
    r_fonts = run._r.get_or_add_rPr().get_or_add_rFonts()
    assert r_fonts.get(qn("w:eastAsia")) == "宋体"
    assert r_fonts.get(qn("w:ascii")) == "Times New Roman"
    assert r_fonts.get(qn("w:hAnsi")) == "Times New Roman"

    sanitize_docx_fonts(doc, primary_font="宋体", latin_font="Times New Roman")
    r_fonts = run._r.get_or_add_rPr().get_or_add_rFonts()
    assert r_fonts.get(qn("w:ascii")) == "Times New Roman"


def test_single_font_default_unchanged():
    r_fonts = Document().element.new_rFonts() if False else None  # noqa: F841
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    node = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
    apply_rfonts_element(node, "宋体")
    assert node.get(qn("w:ascii")) == "宋体"
    assert node.get(qn("w:eastAsia")) == "宋体"


def test_title_heading_pure_black_and_pagination_guards():
    doc = Document()
    setup_styles(doc, {"genrePreset": "legal_opinion"})
    assert doc.styles["Normal"].paragraph_format.widow_control is True
    for level in (1, 2, 3):
        style = doc.styles[f"Heading {level}"]
        assert style.paragraph_format.keep_with_next is True
        assert style.font.color.rgb is not None
        assert str(style.font.color.rgb) == "000000"
    # Title 无下边框
    title_pr = doc.styles["Title"].element.get_or_add_pPr()
    assert title_pr.find(qn("w:pBdr")) is None
    assert str(doc.styles["Title"].font.color.rgb) == "000000"


def test_setup_footer_wires_pagination_without_clobbering_default_baseline():
    from docx_kit.docx_header_footer import setup_footer, setup_judicial_footer
    from docx_kit.template_config import DOCUMENT_TEMPLATE_CONFIG

    # 1. 默认无参路径保持 #545 与模板同步基线不变
    default_doc = Document()
    setup_styles(default_doc)
    setup_footer(default_doc)
    assert default_doc.sections[0].footer.paragraphs[0].text == DOCUMENT_TEMPLATE_CONFIG.footer_full
    default_instr = [n.text or "" for n in default_doc.sections[0].footer._element.iter(qn("w:instrText"))]
    assert default_instr == []

    # 2. 启用 genrePreset + showPageNumberOnFirstPage=False 时接入页码域与首页不同
    genre_doc = Document()
    setup_styles(genre_doc, {"genrePreset": "legal_opinion", "showPageNumberOnFirstPage": False})
    setup_footer(genre_doc, {"genrePreset": "legal_opinion", "showPageNumberOnFirstPage": False})
    footer = genre_doc.sections[0].footer
    assert footer.paragraphs[0].text == DOCUMENT_TEMPLATE_CONFIG.footer_full
    instr = [n.text or "" for n in footer._element.iter(qn("w:instrText"))]
    assert any("PAGE" in txt and "NUMPAGES" not in txt for txt in instr)
    assert genre_doc.sections[0].different_first_page_header_footer is True
    assert genre_doc.sections[0].first_page_footer.paragraphs[0].text == ""

    # 3. 司法文书启用文种时同样自动注入页码域
    judicial_doc = Document()
    cfg = resolve_genre_template("complaint", {"pageNumberFormat": "simple_slash"})
    setup_judicial_footer(judicial_doc, cfg)
    j_instr = [n.text or "" for n in judicial_doc.sections[0].footer._element.iter(qn("w:instrText"))]
    assert any("NUMPAGES" in txt for txt in j_instr)

