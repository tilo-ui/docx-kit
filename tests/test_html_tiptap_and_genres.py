"""test_html_tiptap_and_genres — HTML/Tiptap 缺口、真实标题、无框签署与文种（T02 Red）

覆盖 tasks.md T02：
  1. Tiptap AST 缺失节点（textStyle / hardBreak / horizontalRule / link / codeBlock /
     单元格对齐 / 尾部空段）与 `th` 表头样式；
  2. 司法解析器标题落入真实 `Title` / `Heading 1-3` 样式，且剥离标题末尾句号；
  3. 无框签署表与附件独立分页、`include_toc` 原生 TOC 接入；
  4. `doc_genre` > `title` > `doc_category` 文种映射。
"""

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from docx_kit.docx_html_parser import parse_html_to_docx
from docx_kit.docx_judicial_parser import parse_judicial_markdown_to_docx
from docx_kit.docx_tiptap_parser import parse_json_to_docx
from docx_kit.genre_profiles import DocGenre, resolve_doc_genre


def _doc_ast(*children):
    return {"type": "doc", "content": list(children)}


def _para(*children, **attrs):
    return {"type": "paragraph", "attrs": attrs, "content": list(children)}


def _text(value, *marks):
    node = {"type": "text", "text": value}
    if marks:
        node["marks"] = list(marks)
    return node


def _find_run(doc, text):
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            if run.text == text:
                return run
    return None


# ─── 1. Tiptap 节点补齐 ─────────────────────────────────────────────
def test_text_style_color_mark():
    doc = Document()
    ast = _doc_ast(
        _para(
            _text("红色文字", {"type": "textStyle", "attrs": {"color": "#FF0000"}})
        )
    )
    parse_json_to_docx(doc, ast, tmpl={"font_family": "宋体"})
    run = _find_run(doc, "红色文字")
    assert run is not None
    assert str(run.font.color.rgb) == "FF0000"


def test_hard_break_emits_line_break():
    doc = Document()
    ast = _doc_ast(_para(_text("第一行"), {"type": "hardBreak"}, _text("第二行")))
    parse_json_to_docx(doc, ast, tmpl={"font_family": "宋体"})
    paragraph = doc.paragraphs[0]
    assert paragraph.text.replace("\n", "") == "第一行第二行"
    assert paragraph._p.findall(".//" + qn("w:br")) or any(
        br is not None for br in paragraph._p.iter(qn("w:br"))
    )


def test_horizontal_rule_bottom_border():
    doc = Document()
    ast = _doc_ast(_para(_text("上文")), {"type": "horizontalRule"}, _para(_text("下文")))
    parse_json_to_docx(doc, ast, tmpl={"font_family": "宋体"})
    hr_candidates = [
        p for p in doc.paragraphs if p._p.find(qn("w:pPr")) is not None
        and p._p.find(qn("w:pPr")).find(qn("w:pBdr")) is not None
    ]
    assert hr_candidates, "horizontalRule 必须落为带底边框的空段落"
    bottom = hr_candidates[0]._p.find(qn("w:pPr")).find(qn("w:pBdr")).find(qn("w:bottom"))
    assert bottom is not None and bottom.get(qn("w:val")) in ("single", "solid")


def test_link_mark_underline():
    doc = Document()
    ast = _doc_ast(
        _para(
            _text(
                "案例链接",
                {"type": "link", "attrs": {"href": "https://example.com", "target": "_blank"}},
            )
        )
    )
    parse_json_to_docx(doc, ast, tmpl={"font_family": "宋体"})
    paragraph = doc.paragraphs[-1]
    hyperlink = paragraph._p.find(qn("w:hyperlink"))
    assert hyperlink is not None
    rel_id = hyperlink.get(qn("r:id"))
    rel = doc.part.rels[rel_id]
    assert rel.is_external and rel.target_ref == "https://example.com"
    underline = hyperlink.find(qn("w:r")).find(qn("w:rPr")).find(qn("w:u"))
    assert underline is not None and underline.get(qn("w:val")) == "single"


def test_code_block_monospace_and_no_extra_empty_paragraph():
    doc = Document()
    ast = _doc_ast(
        {"type": "codeBlock", "content": [_text("print(1)")]},
        _para(),
    )
    parse_json_to_docx(doc, ast, tmpl={"font_family": "宋体"})
    texts = [p.text for p in doc.paragraphs]
    assert "print(1)" in texts
    assert "" not in texts, "尾部空段落必须被清理"
    code_para = [p for p in doc.paragraphs if p.text == "print(1)"][0]
    assert code_para.runs[0].font.name in ("Consolas", "Monospace")


def test_table_cell_alignment_and_header():
    doc = Document()
    ast = _doc_ast(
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
                        {"type": "tableCell", "attrs": {"textAlign": "center"}, "content": [_para(_text("1"))]},
                        {
                            "type": "tableCell",
                            "attrs": {"textAlign": "right"},
                            "content": [_para(_text("500000"))],
                        },
                    ],
                },
            ],
        }
    )
    parse_json_to_docx(doc, ast, tmpl={"font_family": "宋体"})
    table = doc.tables[0]
    assert table.rows[0]._tr.get_or_add_trPr().find(qn("w:tblHeader")) is not None
    assert table.cell(1, 0).paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert table.cell(1, 1).paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.RIGHT


def test_borderless_signature_table_from_ast():
    doc = Document()
    ast = _doc_ast(
        {
            "type": "table",
            "attrs": {"borderless": True},
            "content": [
                {
                    "type": "tableRow",
                    "content": [
                        {"type": "tableCell", "content": [_para(_text("甲方（签字）"))]},
                        {"type": "tableCell", "content": [_para(_text("乙方（签字）"))]},
                    ],
                },
                {
                    "type": "tableRow",
                    "content": [
                        {"type": "tableCell", "content": [_para(_text(""))]},
                        {"type": "tableCell", "content": [_para(_text(""))]},
                    ],
                },
            ],
        }
    )
    parse_json_to_docx(doc, ast, tmpl={"font_family": "宋体"})
    tbl_borders = doc.tables[0]._tbl.tblPr.find(qn("w:tblBorders"))
    assert tbl_borders is not None
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = tbl_borders.find(qn(f"w:{edge}"))
        assert node is not None and node.get(qn("w:val")) == "none"


# ─── 2. 司法标题真实样式 ────────────────────────────────────────────
def test_judicial_headings_use_real_styles_and_strip_period():
    doc = Document()
    md = "# 民事起诉状。\n\n## 诉讼请求。\n\n### 一、事实与理由。\n\n正文段落。"
    parse_judicial_markdown_to_docx(
        doc, md, tmpl={"font_family": "宋体", "genre_preset": "complaint"}
    )

    styled = [p for p in doc.paragraphs if p.text]
    assert styled[0].style.name == "Title"
    assert styled[0].text == "民事起诉状"
    heading1 = [p for p in styled if p.text == "诉讼请求"][0]
    assert heading1.style.name == "Heading 1"
    heading2 = [p for p in styled if p.text == "一、事实与理由"][0]
    assert heading2.style.name == "Heading 2"


def test_html_export_include_toc_and_attachment_break():
    doc = Document()
    html = (
        "<h1>民事起诉状</h1><p>正文第一段。</p>"
        "<h2>附件一：证据清单</h2><p>借条一份。</p>"
    )
    parse_html_to_docx(
        doc,
        html,
        delivery_spec={"include_toc": True, "doc_genre": "complaint"},
    )
    instructions = [node.text or "" for node in doc.element.iter(qn("w:instrText"))]
    assert any("TOC" in text for text in instructions), "include_toc=True 必须写入 TOC 域"
    attachment = [p for p in doc.paragraphs if p.text.startswith("附件一")][0]
    assert attachment.paragraph_format.page_break_before is True


# ─── 3. 文种映射优先级 ──────────────────────────────────────────────
def test_genre_mapping_priority():
    assert resolve_doc_genre(doc_genre="appeal", doc_category="合同") == DocGenre.APPEAL
    assert resolve_doc_genre(doc_category="民事上诉状") == DocGenre.APPEAL
    assert resolve_doc_genre(doc_category="答辩状") == DocGenre.DEFENSE
    assert resolve_doc_genre(doc_category="保全申请书") == DocGenre.PROCEDURAL
    assert resolve_doc_genre(doc_category="法律服务合同") == DocGenre.CONTRACT
    assert resolve_doc_genre(doc_category="法律意见书") == DocGenre.LEGAL_OPINION
    assert resolve_doc_genre(doc_category="律师函") == DocGenre.LETTER
    assert resolve_doc_genre(doc_category="审查意见") == DocGenre.REVIEW_OPINION
    assert resolve_doc_genre(doc_category="证据目录") == DocGenre.EVIDENCE_CATALOG
    # title 比 doc_category 更具体：上诉状标题优先于"诉讼文书"类别
    assert resolve_doc_genre(doc_category="诉讼文书", title="民事上诉状") == DocGenre.APPEAL
    assert resolve_doc_genre(title="民事起诉状") == DocGenre.COMPLAINT
    assert resolve_doc_genre(title="") == DocGenre.GENERAL
    # doc_category 仍生效（仅传类别的既有调用行为不变）
    assert resolve_doc_genre(doc_category="诉讼文书", title="未命名的文稿") == DocGenre.GENERAL
    assert resolve_doc_genre(title="民事反诉状") == DocGenre.COMPLAINT
    assert resolve_doc_genre(title="内部团队会议纪要") == DocGenre.GENERAL
    assert resolve_doc_genre() == DocGenre.GENERAL


def test_expanded_legal_section_headings_and_genre_px_sync():
    from docx_kit.template_config import resolve_genre_template

    # 1. Markdown 中带/不带冒号且未显式声明对齐的扩展小节标题均应自动居中加粗、剥离冒号
    md_doc = Document()
    parse_judicial_markdown_to_docx(
        md_doc,
        "# 民事答辩状\n\n## 答辩请求：\n\n1. 驳回诉讼请求。\n\n### 事实和理由\n\n双方已清偿完毕。",
        tmpl={"font_family": "宋体", "genre_preset": "defense"},
    )
    req_para = [p for p in md_doc.paragraphs if p.text == "答辩请求"][0]
    reason_para = [p for p in md_doc.paragraphs if p.text == "事实和理由"][0]
    assert req_para.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert reason_para.alignment == WD_ALIGN_PARAGRAPH.CENTER

    # 2. Tiptap AST 中的 heading/paragraph 独立小节标题在司法排版模式下同样自动居中并加粗
    ast_doc = Document()
    ast = _doc_ast(
        {"type": "heading", "attrs": {"level": 2}, "content": [_text("仲裁请求：")]},
        _para(_text("仲裁庭意见：", {"type": "bold"})),
    )
    parse_json_to_docx(
        ast_doc,
        ast,
        state={
            "judicial_layout": True,
            "comments": [],
            "active_comment_text": None,
            "active_comment_runs": [],
        },
        tmpl={"font_family": "宋体"},
    )
    arb_heading = [p for p in ast_doc.paragraphs if p.text.startswith("仲裁请求")][0]
    arb_opinion = [p for p in ast_doc.paragraphs if p.text.startswith("仲裁庭意见")][0]
    assert arb_heading.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert arb_opinion.alignment == WD_ALIGN_PARAGRAPH.CENTER

    # 3. resolve_genre_template 覆盖 pt 时应同步重算对应 *_font_size_px
    contract_cfg = resolve_genre_template("contract")
    assert contract_cfg.genre_preset == "contract"
    assert contract_cfg.body_font_size_pt == 12.0
    assert contract_cfg.body_font_size_px == 16.0
    assert contract_cfg.h1_font_size_pt == 18.0
    assert contract_cfg.h1_font_size_px == 24.0
    assert contract_cfg.h2_font_size_pt == 14.0
    assert contract_cfg.h2_font_size_px == 18.67
    assert contract_cfg.h3_font_size_pt == 12.0
    assert contract_cfg.h3_font_size_px == 16.0
    assert contract_cfg.line_spacing == 1.4
