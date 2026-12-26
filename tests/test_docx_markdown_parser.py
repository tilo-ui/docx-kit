"""docx_kit — Markdown 与司法文书解析器排版回归测试

覆盖：
1. 通用 Markdown 解析器中法定段落小标题（诉讼请求、事实与理由）加粗；
2. 司法文书解析器中 HTML align 标签与文末落款右对齐无首行缩进；
3. 行内文字颜色标注 <span style="color:red"> 映射为红色字体 Run（核对提醒保真）。
"""

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import RGBColor
from docx_kit.docx_markdown_parser import (
    parse_judicial_markdown_to_docx,
    parse_markdown_to_docx,
)


def _run_color(run) -> str | None:
    """读取 run 字体颜色十六进制（未设置时返回 None）。"""
    if run.font.color is None or run.font.color.rgb is None:
        return None
    return str(run.font.color.rgb)


def test_color_span_rendered_as_red_run():
    """红色核对提醒 span 应映射为红色字体 Run，标签不留字面残留，正文不受影响。"""
    doc = Document()
    parse_markdown_to_docx(
        doc,
        "借款事由：<span style=\"color:red\">被告于2025年1月借款未还</span>，请核对。",
    )

    p = [p for p in doc.paragraphs if "核对" in p.text][0]
    assert "<span" not in p.text and "</span>" not in p.text, "颜色标签不得字面残留"

    red_runs = [r for r in p.runs if _run_color(r) == "FF0000"]
    assert [r.text for r in red_runs] == ["被告于2025年1月借款未还"]
    normal_runs = [r for r in p.runs if _run_color(r) is None]
    assert "".join(r.text for r in normal_runs) == "借款事由：，请核对。"


def test_color_span_bold_mix_and_hex_form():
    """加粗 + 颜色叠加，以及 hex 色值形态均正确解析为红色 Run。"""
    doc = Document()
    parse_markdown_to_docx(
        doc,
        '- <span style="color:#FF0000">**逾期 90 天**</span>：已构成严重违约',
    )
    p = [p for p in doc.paragraphs if "逾期" in p.text][0]
    red_bold_runs = [r for r in p.runs if _run_color(r) == "FF0000" and r.bold]
    assert [r.text for r in red_bold_runs] == ["逾期 90 天"]


def test_color_span_unclosed_degrades_without_literal_tag():
    """未闭合 color span 容错降级：标签剥离、文本保留、不上色。"""
    doc = Document()
    parse_markdown_to_docx(doc, "未闭合降级 <span style=\"color:red\">片段保留文本")

    texts = [p.text for p in doc.paragraphs]
    assert any("片段保留文本" in t for t in texts)
    assert all("<span" not in t for t in texts)


def test_color_span_in_judicial_markdown_preserved():
    """司法文书解析器正文中的红色核对提醒同样映射为红色 Run。"""
    md = (
        "# 民事起诉状\n\n"
        "原告：张三。\n\n"
        "借款事由：<span style=\"color:red\">被告借款未还，存在虚假陈述</span>，请核对。\n\n"
        "此致\n南京市建邺区人民法院"
    )
    doc = Document()
    parse_judicial_markdown_to_docx(doc, md)

    p = [p for p in doc.paragraphs if "核对" in p.text][0]
    red_runs = [r for r in p.runs if _run_color(r) == "FF0000"]
    assert [r.text for r in red_runs] == ["被告借款未还，存在虚假陈述"]


def test_legal_section_subheadings_are_bold():
    """裸文本与已带粗体标记的法定大标题均加粗、自动居中并去除尾部冒号，普通正文不受影响。"""
    doc = Document()
    parse_markdown_to_docx(
        doc,
        "# 民事起诉状\n\n诉讼请求：\n1. 判令被告清偿借款本金。\n\n**事实与理由：**\n双方订立借款合同。\n\n正文说明。",
    )

    for label in ("诉讼请求", "事实与理由"):
        matches = [p for p in doc.paragraphs if p.text.strip() == label]
        assert len(matches) == 1, f"{label} 应作为独立段落存在（已自动剔除冒号）"
        assert matches[0].runs
        assert all(run.bold is True for run in matches[0].runs), f"{label} 小标题应加粗"
        assert matches[0].alignment == WD_ALIGN_PARAGRAPH.CENTER, f"{label} 大标题应居中"

    body = [p for p in doc.paragraphs if p.text.startswith("正文说明")]
    assert body
    assert all(run.bold is not True for run in body[0].runs), "正文段落不应被误加粗"


def test_center_tag_and_red_span_in_legal_sections():
    """专案 199 验收：<center>**诉讼请求**</center> 居中加粗且无冒号，<span style="color:red"> 映射为红色字体 Run。"""
    doc = Document()
    md = (
        "# 民事起诉状\n\n"
        "<center>**诉讼请求**</center>\n"
        "1. 判令被告清偿借款本金。\n\n"
        "<center>**事实与理由**</center>\n"
        "2025年1月1日被告因<span style=\"color:red\">[事由：资金周转]</span>向原告借款。\n"
    )
    parse_markdown_to_docx(doc, md)

    claim_p = [p for p in doc.paragraphs if p.text.strip() == "诉讼请求"][0]
    assert claim_p.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert all(run.bold is True for run in claim_p.runs)

    facts_p = [p for p in doc.paragraphs if p.text.strip() == "事实与理由"][0]
    assert facts_p.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert all(run.bold is True for run in facts_p.runs)

    # 验证红色字体
    reason_p = [p for p in doc.paragraphs if "[事由：资金周转]" in p.text][0]
    red_runs = [r for r in reason_p.runs if "[事由：资金周转]" in r.text]
    assert red_runs, "应包含事由文本的 Run"
    assert red_runs[0].font.color.rgb == RGBColor(255, 0, 0), "事由文字必须为红色 (255, 0, 0)"


def test_parse_judicial_markdown_align_tags():
    """验证包含 HTML align 标签与司法落款时的排版正确性。"""
    md = """# 民事起诉状

原告：张三，男，汉族。

诉讼请求：
1. 判令被告支付欠款。

事实与理由：
被告借款逾期未还。

此致
南京市建邺区人民法院

<div align="right">
具状人：张三（签名或盖章）
2025年11月9日
</div>
"""
    doc = Document()
    parse_judicial_markdown_to_docx(doc, md)

    # 验证标题居中
    title_p = [p for p in doc.paragraphs if "民事起诉状" in p.text][0]
    assert title_p.alignment == WD_ALIGN_PARAGRAPH.CENTER

    # 验证事实与理由独立成行小标题加粗
    subheadings = [p for p in doc.paragraphs if "事实与理由" in p.text]
    assert len(subheadings) > 0
    assert any(run.bold for run in subheadings[0].runs)

    # 验证落款右对齐无首行缩进
    signer_p = [p for p in doc.paragraphs if "具状人" in p.text][0]
    assert signer_p.alignment == WD_ALIGN_PARAGRAPH.RIGHT
    assert signer_p.paragraph_format.first_line_indent.pt == 0

    date_p = [p for p in doc.paragraphs if "2025年11月9日" in p.text][0]
    assert date_p.alignment == WD_ALIGN_PARAGRAPH.RIGHT
    assert date_p.paragraph_format.first_line_indent.pt == 0


def test_draftsman_looks_like_html_distinguishes_petition_markdown_and_tiptap_html(tmp_path, monkeypatch):
    """验证 Draftsman._looks_like_html 与 export_to_docx 正确区分起诉状混排 Markdown 与 Tiptap HTML。"""
    from docx_kit.draftsman import Draftsman, _looks_like_html

    petition_md = """<div align="center">**民事起诉状**</div>

原告：吴梅
被告：洁高全屋定制工厂

<div align="center">**诉讼请求**</div>

1. 判令被告偿还欠款 21744 元；

<div align="right">
具状人：___________
待补充年待补充月待补充日
</div>"""

    tiptap_html = (
        '<p style="text-align: center"><strong>民事起诉状</strong></p>'
        "<p>原告：吴梅<br>被告：洁高全屋定制工厂</p>"
        '<p style="text-align: center"><strong>诉讼请求</strong></p>'
        "<ol><li><p>判令被告偿还欠款 21744 元；</p></li></ol>"
        '<p style="text-align: right">具状人：___________<br>待补充年待补充月待补充日</p>'
    )

    assert _looks_like_html(petition_md) is False
    assert _looks_like_html(tiptap_html) is True

    monkeypatch.setenv("OUTPUT_DIR", str(tmp_path))

    md_path = Draftsman.export_to_docx("sess-md", petition_md, title="民事起诉状")
    md_doc = Document(md_path)
    md_texts = [p.text.strip() for p in md_doc.paragraphs if p.text.strip()]
    assert not any("**" in t for t in md_texts)
    assert "民事起诉状" in md_texts
    assert "原告：吴梅" in md_texts
    assert "被告：洁高全屋定制工厂" in md_texts

    html_path = Draftsman.export_to_docx("sess-html", tiptap_html, title="民事起诉状")
    html_doc = Document(html_path)
    html_texts = [p.text.strip() for p in html_doc.paragraphs if p.text.strip()]
    assert "民事起诉状" in html_texts
    assert any("原告：吴梅" in t for t in html_texts)
