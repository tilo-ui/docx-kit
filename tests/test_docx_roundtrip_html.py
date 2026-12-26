"""test_docx_roundtrip_html — 反向解析与往返保真（T09c Red）

覆盖：`docx_metadata` 写入/读取、`docx_to_html` 有损清单与纯文本、
`docx_to_html_blocks` 块映射，以及 docx → HTML → docx 的 colspan / 无框签署 / 颜色往返。
"""

from docx import Document
from docx.oxml.ns import qn

from docx_kit.docx_metadata import read_docx_metadata, write_docx_metadata
from docx_kit.docx_to_html import docx_to_html
from docx_kit.docx_to_html_blocks import docx_to_html_blocks
from docx_kit.docx_tiptap_parser import parse_json_to_docx
from docx_kit.docx_html_parser import parse_html_to_docx


def _para(*children):
    return {"type": "paragraph", "content": list(children)}


def _text(value, *marks):
    node = {"type": "text", "text": value}
    if marks:
        node["marks"] = list(marks)
    return node


def _build_v1(path):
    ast = {
        "type": "doc",
        "content": [
            {
                "type": "heading",
                "attrs": {"level": 1},
                "content": [_text("民事起诉状")],
            },
            _para(
                _text("红色文字", {"type": "textStyle", "attrs": {"color": "#FF0000"}})
            ),
            {
                "type": "table",
                "attrs": {},
                "content": [
                    {
                        "type": "tableRow",
                        "content": [
                            {"type": "tableHeader", "content": [_para(_text("序号"))]},
                            {"type": "tableHeader", "content": [_para(_text("名称"))]},
                        ],
                    },
                    {
                        "type": "tableRow",
                        "content": [
                            {
                                "type": "tableCell",
                                "attrs": {"colspan": 2},
                                "content": [_para(_text("合计"))],
                            },
                        ],
                    },
                ],
            },
            {
                "type": "table",
                "attrs": {"borderless": True},
                "content": [
                    {
                        "type": "tableRow",
                        "content": [
                            {
                                "type": "tableCell",
                                "content": [_para(_text("甲方（签字）"))],
                            },
                            {
                                "type": "tableCell",
                                "content": [_para(_text("乙方（签字）"))],
                            },
                        ],
                    }
                ],
            },
            _para(_text("正文段落")),
        ],
    }
    doc = Document()
    parse_json_to_docx(doc, ast, tmpl={"font_family": "宋体"})
    doc.save(path)
    write_docx_metadata(
        path,
        {"tilo_managed": True, "tilo_genre": "complaint", "snapshot_version": "1.0"},
        settings_snapshot={"fontFamily": "宋体", "bodyFontSizePt": 14},
    )
    return path


def test_metadata_write_and_read_roundtrip(tmp_path):
    path = _build_v1(tmp_path / "v1.docx")
    metadata = read_docx_metadata(path)
    assert metadata is not None
    assert metadata["tilo_managed"] is True
    assert metadata["tilo_genre"] == "complaint"
    assert metadata["snapshot_version"] == "1.0"
    assert metadata["template_snapshot"]["fontFamily"] == "宋体"

    # 幂等覆盖：再次写入不应产生第二个同名属性
    write_docx_metadata(
        path, {"tilo_managed": True, "tilo_genre": "appeal", "snapshot_version": "2.0"}
    )
    assert read_docx_metadata(path)["tilo_genre"] == "appeal"

    # 非 Tilo 托管件返回 None
    plain = tmp_path / "plain.docx"
    Document().save(plain)
    assert read_docx_metadata(plain) is None


def test_docx_to_html_blocks_and_plain_text(tmp_path):
    path = _build_v1(tmp_path / "v1.docx")
    result = docx_to_html(path)
    assert result.is_tilo_managed is True
    assert result.tilo_genre == "complaint"
    assert result.snapshot_version == "1.0"
    assert "民事起诉状" in result.plain_text
    assert "正文段落" in result.plain_text
    assert "<h1>" in result.html and "民事起诉状" in result.html
    assert 'colspan="2"' in result.html
    assert 'data-borderless="true"' in result.html
    assert "<th>" in result.html or "<th " in result.html

    doc = Document(str(path))
    blocks = docx_to_html_blocks(doc)
    assert [b["tag"] for b in blocks] == ["h1", "p", "table", "table", "p"]
    assert [b["index"] for b in blocks] == list(range(5))


def test_roundtrip_preserves_spans_color_and_borderless(tmp_path):
    v1 = _build_v1(tmp_path / "v1.docx")
    html = docx_to_html(v1).html

    v2_doc = Document()
    parse_html_to_docx(
        v2_doc, html, tmpl={"font_family": "宋体", "genre_preset": "complaint"}
    )
    v2 = tmp_path / "v2.docx"
    v2_doc.save(v2)

    doc = Document(str(v2))
    heading = [p for p in doc.paragraphs if p.text == "民事起诉状"][0]
    assert heading.style.name == "Heading 1"

    colored = [run for p in doc.paragraphs for run in p.runs if run.text == "红色文字"][
        0
    ]
    assert str(colored.font.color.rgb) == "FF0000"

    assert len(doc.tables) == 2
    grid_span = doc.tables[0].cell(1, 0)._tc.get_or_add_tcPr().find(qn("w:gridSpan"))
    assert grid_span is not None and grid_span.get(qn("w:val")) == "2"

    borders = doc.tables[1]._tbl.tblPr.find(qn("w:tblBorders"))
    assert borders is not None
    assert borders.find(qn("w:top")).get(qn("w:val")) == "none"


def test_docx_to_html_preserves_multilevel_numbering_and_flags_continuation():
    """真实多级 w:numPr（ul/ol 嵌套）还原与 multilevel_numbering_continuation 登记。"""
    from docx import Document
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import nsdecls, qn

    from docx_kit.docx_to_html import docx_to_html
    from docx_kit.docx_to_html_blocks import docx_to_html_blocks

    doc = Document()
    # 注入 numbering 部件，定义 numId=101（多级十进制 %1.%2）与 numId=102（无序圆点）
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.opc.packuri import PackURI
    from docx.opc.part import XmlPart

    try:
        numbering_root = doc.part.numbering_part.numbering_definitions._numbering
    except Exception:
        part = XmlPart(
            PackURI("/word/numbering.xml"),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
            parse_xml(f"<w:numbering {nsdecls('w')}/>"),
            doc.part.package,
        )
        doc.part.relate_to(part, RT.NUMBERING)
        numbering_root = doc.part.numbering_part.numbering_definitions._numbering

    # 使用高编号 ID（101/102）追加自定义多级编号，避免与默认模板 numbering 冲突
    for snippet in (
        f'<w:abstractNum {nsdecls("w")} w:abstractNumId="110">'
        '<w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>'
        '<w:lvl w:ilvl="1"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>'
        "</w:abstractNum>",
        f'<w:abstractNum {nsdecls("w")} w:abstractNumId="120">'
        '<w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>'
        '<w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/><w:lvlText w:val="◦"/></w:lvl>'
        "</w:abstractNum>",
        f'<w:num {nsdecls("w")} w:numId="101"><w:abstractNumId w:val="110"/></w:num>',
        f'<w:num {nsdecls("w")} w:numId="102"><w:abstractNumId w:val="120"/></w:num>',
    ):
        el = parse_xml(snippet)
        # w:abstractNum 需位于 w:num 之前以符合 OOXML 结构
        if el.tag.endswith("abstractNum"):
            first_num = numbering_root.find(qn("w:num"))
            if first_num is not None:
                first_num.addprevious(el)
                continue
        numbering_root.append(el)

    def _add_list_p(text: str, *, num_id: int, ilvl: int, bold: bool = False) -> None:
        p = doc.add_paragraph()
        run = p.add_run(text)
        run.bold = bold
        p_pr = p._p.get_or_add_pPr()
        num_pr = OxmlElement("w:numPr")
        ilvl_el = OxmlElement("w:ilvl")
        ilvl_el.set(qn("w:val"), str(ilvl))
        num_id_el = OxmlElement("w:numId")
        num_id_el.set(qn("w:val"), str(num_id))
        num_pr.append(ilvl_el)
        num_pr.append(num_id_el)
        p_pr.append(num_pr)

    doc.add_heading("外部律所来文", level=1)
    _add_list_p("一级有序条款", num_id=101, ilvl=0, bold=True)
    _add_list_p("二级子条款", num_id=101, ilvl=1)
    doc.add_paragraph("过渡正文段落")
    _add_list_p("续编条款", num_id=101, ilvl=0)
    _add_list_p("无序主项", num_id=102, ilvl=0)
    _add_list_p("无序子项", num_id=102, ilvl=1)

    import io

    buf = io.BytesIO()
    doc.save(buf)

    blocks = docx_to_html_blocks(Document(io.BytesIO(buf.getvalue())))
    assert blocks[0]["tag"] == "h1"
    assert blocks[1]["tag"] == "ol"
    assert (
        "<ol><li><strong>一级有序条款</strong><ol><li>二级子条款</li></ol></li></ol>"
        == blocks[1]["html"]
    )
    assert blocks[-2]["tag"] == "ol"
    assert blocks[-1]["tag"] == "ul"
    assert "<ul><li>无序主项<ul><li>无序子项</li></ul></li></ul>" == blocks[-1]["html"]

    converted = docx_to_html(buf.getvalue())
    assert converted.is_tilo_managed is False
    assert "multilevel_numbering_continuation" in converted.lossy_features
    assert "<ol><li><strong>一级有序条款</strong>" in converted.html
    assert "<ul><li>无序主项<ul><li>无序子项</li></ul></li></ul>" in converted.html


def test_docx_to_html_preserves_colspan_sibling_cell_and_alignment(tmp_path):
    """colspan 行紧随的单元格文本不得丢失或重复，且保留单元格内水平对齐样式。"""
    src_html = """
    <table>
      <tr><th>分类</th><th>名称</th><th>周期</th><th>金额</th></tr>
      <tr><td rowspan="2">部署</td><td>授权</td><td>3天</td><td>80,000</td></tr>
      <tr><td>适配</td><td>2天</td><td>40,000</td></tr>
      <tr><td colspan="3" style="text-align:right"><strong>合计</strong></td><td><strong>120,000</strong></td></tr>
    </table>
    """
    doc = Document()
    parse_html_to_docx(doc, src_html)
    out = tmp_path / "merged.docx"
    doc.save(out)

    roundtrip = docx_to_html(out).html
    assert (
        '<td colspan="3"><p style="text-align:right"><strong>合计</strong></p></td>'
        in roundtrip
    )
    assert "<td><p><strong>120,000</strong></p></td>" in roundtrip
    assert roundtrip.count("合计") == 1
