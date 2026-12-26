"""template_style_profile 单元测试：标准样板生成、锚点/通用双模式提取与套版强覆盖。"""

from __future__ import annotations

import io

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from docx_kit.docx_inspector import TEMPLATE_RULE_VERSION, inspect_template_docx
from docx_kit.template_style_profile import (
    ANCHOR_PREFIXES,
    apply_style_profile_to_document,
    build_starter_template_docx,
    extract_template_style_profile,
)


def _set_east_asia_font(run, font_name: str) -> None:
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:eastAsia"), font_name)
    r_fonts.set(qn("w:ascii"), font_name)
    r_fonts.set(qn("w:hAnsi"), font_name)


def test_starter_template_anchor_extraction_preserves_direct_formatting():
    raw = build_starter_template_docx()
    doc = Document(io.BytesIO(raw))

    # 模拟用户仅在 Word/WPS 里改页边距与段落直接格式，未修改文字前缀
    doc.sections[0].left_margin = Mm(28.0)
    doc.sections[0].right_margin = Mm(26.0)
    for p in doc.paragraphs:
        if p.text.startswith(ANCHOR_PREFIXES["body"]):
            p.paragraph_format.line_spacing = 1.75
            p.paragraph_format.space_after = Pt(8)
            for run in p.runs:
                _set_east_asia_font(run, "仿宋")
                run.font.size = Pt(12)
        elif p.text.startswith(ANCHOR_PREFIXES["title"]):
            for run in p.runs:
                _set_east_asia_font(run, "黑体")
                run.font.size = Pt(20)
                run.font.bold = True

    buf = io.BytesIO()
    doc.save(buf)

    profile = extract_template_style_profile(buf.getvalue())
    assert profile["extraction_mode"] == "starter_anchor"
    assert profile["is_starter_template"] is True
    assert profile["page"]["margin_left_mm"] == 28.0
    assert profile["page"]["margin_right_mm"] == 26.0
    assert profile["styles"]["body"]["font_family"] == "仿宋"
    assert profile["styles"]["body"]["font_size_pt"] == 12.0
    assert profile["styles"]["body"]["line_spacing_value"] == 1.75
    assert profile["styles"]["body"]["space_after_pt"] == 8.0
    assert profile["styles"]["title"]["font_family"] == "黑体"
    assert profile["styles"]["title"]["font_size_pt"] == 20.0
    assert profile["header_footer"]["has_page_field"] is True
    assert profile["table"]["border_pt"] == 0.5


def test_heuristic_extraction_and_force_apply_override():
    # 构造未采用 Word Title/Heading 样式的普通文档
    src = Document()
    src.sections[0].top_margin = Mm(20.0)
    title_p = src.add_paragraph("民事起诉状")
    title_p.alignment = 1
    _set_east_asia_font(title_p.runs[0], "黑体")
    title_p.runs[0].font.size = Pt(18)
    title_p.runs[0].font.bold = True

    body_p = src.add_paragraph("原告与被告于二零二五年签订书面借款协议并完成全部款项交付。")
    body_p.paragraph_format.line_spacing = 1.6
    _set_east_asia_font(body_p.runs[0], "仿宋")
    body_p.runs[0].font.size = Pt(13)
    p_pr = body_p._p.get_or_add_pPr()
    ind = OxmlElement("w:ind")
    ind.set(qn("w:firstLineChars"), "200")
    p_pr.append(ind)

    buf = io.BytesIO()
    src.save(buf)
    raw = buf.getvalue()

    profile = extract_template_style_profile(raw)
    assert profile["extraction_mode"] == "heuristic"
    assert profile["styles"]["title"]["font_family"] == "黑体"
    assert profile["styles"]["title"]["font_size_pt"] == 18.0
    assert profile["styles"]["body"]["font_family"] == "仿宋"
    assert profile["styles"]["body"]["font_size_pt"] == 13.0
    assert profile["styles"]["body"]["line_spacing_value"] == 1.6
    assert profile["styles"]["body"]["first_line_indent_chars"] == 2.0

    # 将提取结果强制覆盖到一个默认生成的目标文档
    target = Document()
    target.add_paragraph("测试起诉状")
    target.add_paragraph("这是需要被套用提取格式的正文段落内容，字数足够长以识别为正文。")
    apply_style_profile_to_document(target, profile)

    assert round(target.sections[0].top_margin.mm, 1) == 20.0
    t_run = target.paragraphs[0].runs[0]
    b_run = target.paragraphs[1].runs[0]
    assert t_run._r.rPr.find(qn("w:rFonts")).get(qn("w:eastAsia")) == "黑体"
    assert round(t_run.font.size.pt, 1) == 18.0
    assert b_run._r.rPr.find(qn("w:rFonts")).get(qn("w:eastAsia")) == "仿宋"
    assert round(b_run.font.size.pt, 1) == 13.0
    assert target.paragraphs[1].paragraph_format.line_spacing == 1.6
    assert target.paragraphs[1]._p.pPr.find(qn("w:ind")).get(qn("w:firstLineChars")) == "200"


def test_inspect_template_includes_style_profile_v2():
    raw = build_starter_template_docx()
    result = inspect_template_docx(raw, render_pdf=False, filename="starter.docx")
    assert TEMPLATE_RULE_VERSION == "template-check.v2"
    assert result.summary["style_profile_mode"] == "starter_anchor"
    assert result.summary["is_starter_template"] is True
    assert result.summary["style_profile"]["header_footer"]["has_page_field"] is True
