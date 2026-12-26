"""HTML → DOCX 直转与合并单元格断言（222 T05/T07）。"""

from __future__ import annotations

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from docx_kit import DocxBuilder, parse_html_to_docx

HTML = """
<h1>证据目录</h1>
<p>本案共提交三组证据。</p>
<table>
  <thead>
    <tr><th colspan="2">证据名称</th><th>来源</th><th>页数</th></tr>
  </thead>
  <tbody>
    <tr><td rowspan="2">第一组</td><td>合同</td><td>原件</td><td>3</td></tr>
    <tr><td colspan="2">补充协议</td><td>2</td></tr>
  </tbody>
</table>
"""


def test_parse_html_to_docx_renders_heading_and_table():
    doc = Document()
    parse_html_to_docx(doc, HTML)

    assert any(p.text == "证据目录" for p in doc.paragraphs)
    assert len(doc.tables) == 1
    table = doc.tables[0]
    assert len(table.columns) == 4
    assert table.cell(0, 0).text == "证据名称"
    assert table.cell(0, 0)._tc.grid_span == 2
    assert table.cell(1, 0).text == "第一组"
    assert table.cell(2, 0).text == "第一组"


def test_parse_html_to_docx_emits_gridspan_and_vmerge():
    doc = Document()
    parse_html_to_docx(doc, HTML)
    table = doc.tables[0]

    grid_spans = table._tbl.findall(f".//{qn('w:gridSpan')}")
    v_merges = table._tbl.findall(f".//{qn('w:vMerge')}")
    assert len(grid_spans) == 2
    assert {el.get(qn("w:val")) for el in grid_spans} == {"2"}
    assert len(v_merges) == 2
    assert v_merges[0].get(qn("w:val")) == "restart"
    assert v_merges[1].get(qn("w:val")) in (None, "continue")


def test_parse_html_to_docx_empty_html_is_noop():
    doc = Document()
    parse_html_to_docx(doc, "   ")
    assert not doc.tables
    assert not doc.paragraphs


def test_parse_html_to_docx_judicial_and_margin_presets():
    doc = Document()
    judicial_html = (
        "<h1>民事起诉状</h1>"
        "<p>原告主张判令被告支付货款人民币285000元。</p>"
        '<div align="right"><p>此致</p><p>具状人：张某</p></div>'
    )
    DocxBuilder.parse_html_to_docx(
        doc,
        judicial_html,
        delivery_spec={"doc_genre": "complaint", "margin_preset": "official"},
    )
    assert round(doc.sections[0].top_margin.mm, 1) == 37.0
    assert round(doc.sections[0].left_margin.mm, 1) == 28.0
    h1_para = next(p for p in doc.paragraphs if p.text == "民事起诉状")
    assert h1_para.alignment == WD_ALIGN_PARAGRAPH.CENTER
    closing_para = next(p for p in doc.paragraphs if p.text == "具状人：张某")
    assert closing_para.alignment == WD_ALIGN_PARAGRAPH.RIGHT
    body_para = next(p for p in doc.paragraphs if "285000" in p.text)
    assert body_para.paragraph_format.first_line_indent is not None
    assert body_para.paragraph_format.first_line_indent.pt > 0
