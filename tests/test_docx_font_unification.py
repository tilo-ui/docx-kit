"""test_docx_font_unification — 验证 Word 导出全链路字体统一与 #545 排版标准"""

from __future__ import annotations

import io
import os
import xml.etree.ElementTree as ET
import zipfile

from docx import Document
from docx_kit.docx_builder import DocxBuilder
from docx_kit.draftsman import Draftsman
from docx_kit.template_config import (
    DOCUMENT_TEMPLATE_CONFIG,
    get_judicial_document_template,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
THEME_ATTRS = {"asciiTheme", "eastAsiaTheme", "hAnsiTheme", "cstheme"}

SAMPLE_LEGAL_OPINION_MD = """# 一审实体审理开庭代理意见（焦点攻防稿）

**案件**：胡某诉某公司劳动争议案
**案号**：（2026）苏0192民初808号

## 一、程序态势预判

| 序号 | 既定优势 | 法律性质 |
| --- | --- | --- |
| 1 | 终审裁定已确认**初步证据** | 生效裁判确认事项 |
| 2 | 庭审笔录自认在京办公 | 证明力高于一般证言 |

### （一）要件拆解与举证矩阵

> 注：本表围绕《劳动争议司法解释》核心要件展开。

- 书面合同未签：用人单位应承担**双倍工资**责任。
- 考勤记录与钉钉打卡：已由公证处固定。

1. 核对银行流水与工资发放科目；
2. 申请调取社保缴纳明细（计算基数 3 * 4 = 12 个月）。

此致
南京市某区人民法院

<div align="right">
代理律师：张律师
2026年11月12日
</div>

---

*本意见基于在卷三份文书及案情档案作出，供开庭举证与辩论阶段内部参考使用。*
"""


def _assert_all_xml_fonts_strictly_unified(docx_bytes: bytes, expected_font: str) -> None:
    """断言 docx 包内所有文本 run 与样式表仅使用 expected_font，无主题回退与杂乱字体残留。"""
    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as z:
        for xml_part in (
            "word/document.xml",
            "word/styles.xml",
            "word/header1.xml",
            "word/footer1.xml",
            "word/numbering.xml",
        ):
            if xml_part not in z.namelist():
                continue
            root = ET.fromstring(z.read(xml_part))

            # 1. 所有 <w:rFonts> 均不得携带 *Theme 属性，且四脚本全部指向 expected_font
            for el in root.iter(f"{{{W_NS}}}rFonts"):
                short = {k.split("}")[-1]: v for k, v in el.attrib.items()}
                leaked_themes = THEME_ATTRS & set(short.keys())
                assert not leaked_themes, f"{xml_part} 存在未清除的主题字体属性: {short}"
                for slot in ("ascii", "hAnsi", "eastAsia", "cs"):
                    assert short.get(slot) == expected_font, (
                        f"{xml_part} 存在非预期字体 {slot}={short.get(slot)!r}, 期望 {expected_font!r}: {short}"
                    )

            # 2. 正文/页眉/页脚中所有有效 run 均须显式携带 <w:rFonts>
            if xml_part in ("word/document.xml", "word/header1.xml", "word/footer1.xml"):
                for r in root.iter(f"{{{W_NS}}}r"):
                    # 跳过含 vml/pict 等非文本图形 run
                    if r.find(f"{{{W_NS}}}pict") is not None:
                        continue
                    rpr = r.find(f"{{{W_NS}}}rPr")
                    rf = rpr.find(f"{{{W_NS}}}rFonts") if rpr is not None else None
                    assert rf is not None, f"{xml_part} 中存在未绑定 <w:rFonts> 的 run"

        # 3. theme1.xml 不得残留 Calibri / Cambria / MS 日文字体
        if "word/theme/theme1.xml" in z.namelist():
            theme_xml = z.read("word/theme/theme1.xml").decode("utf-8")
            for forbidden in ("Calibri", "Cambria", "ゴシック", "明朝"):
                assert forbidden not in theme_xml, f"theme1.xml 残留禁字 {forbidden}"

        # 4. fontTable.xml 必含 expected_font，不含杂乱字体
        if "word/fontTable.xml" in z.namelist():
            ft_xml = z.read("word/fontTable.xml").decode("utf-8")
            assert expected_font in ft_xml
            for forbidden in ("Calibri", "Cambria", "Symbol", "Courier", "ゴシック", "明朝"):
                assert forbidden not in ft_xml, f"fontTable.xml 残留禁字 {forbidden}"


def test_default_judicial_docx_unifies_all_fonts_to_songti_and_545_sizes():
    """默认司法/文书导出：全篇标题、正文、表格、列表、引用块、页眉页脚均统一为宋体（二号/四号/1.5倍）。"""
    doc = Document()
    tmpl = get_judicial_document_template(None)
    assert tmpl.font_family == "宋体"
    assert tmpl.h1_font_size_pt == 22.0
    assert tmpl.h2_font_size_pt == 16.0
    assert tmpl.h3_font_size_pt == 14.0
    assert tmpl.body_font_size_pt == 14.0
    assert tmpl.line_spacing == 1.5

    DocxBuilder.setup_judicial_styles(doc, tmpl=tmpl)
    DocxBuilder.setup_judicial_header(doc, tmpl=tmpl)
    DocxBuilder.parse_judicial_markdown_to_docx(doc, SAMPLE_LEGAL_OPINION_MD, tmpl=tmpl)
    DocxBuilder.setup_judicial_footer(doc, tmpl=tmpl)

    buf = io.BytesIO()
    doc.save(buf)
    _assert_all_xml_fonts_strictly_unified(buf.getvalue(), "宋体")

    # 校验标题与正文字号、行距及斜体解析、乘号保留
    h1 = next(p for p in doc.paragraphs if "一审实体审理开庭代理意见" in p.text)
    assert h1.runs[0].font.size.pt == 22.0
    assert h1.paragraph_format.line_spacing == 1.5

    h2 = next(p for p in doc.paragraphs if "一、程序态势预判" in p.text)
    assert h2.runs[0].font.size.pt == 16.0

    italic_p = next(p for p in doc.paragraphs if "本意见基于在卷三份文书" in p.text)
    assert "*" not in italic_p.text
    assert italic_p.runs[0].italic is True

    calc_p = next(p for p in doc.paragraphs if "计算基数" in p.text)
    assert "3 * 4 = 12" in calc_p.text


def test_custom_user_settings_unifies_every_element_including_header_footer_and_tables():
    """用户自定义字体（如 仿宋）与页眉页脚时，主标题/小标题/表格/列表/页眉页脚全篇严格跟随。"""
    user_settings = {
        "fontFamily": "仿宋",
        "bodyFontSizePt": 12.0,
        "headerRight": "某律师事务所 · 专用文书",
        "footerFull": "仅供法庭提交使用",
        "watermarkWordText": "内部审阅",
    }
    doc = Document()
    tmpl = get_judicial_document_template(user_settings)
    DocxBuilder.setup_judicial_styles(doc, tmpl=tmpl)
    DocxBuilder.setup_judicial_header(doc, tmpl=user_settings)
    DocxBuilder.parse_judicial_markdown_to_docx(doc, SAMPLE_LEGAL_OPINION_MD, tmpl=tmpl)
    DocxBuilder.setup_judicial_footer(doc, tmpl=user_settings)

    buf = io.BytesIO()
    doc.save(buf)
    _assert_all_xml_fonts_strictly_unified(buf.getvalue(), "仿宋")


def test_draftsman_normal_markdown_and_tiptap_respect_user_font():
    """普通 Markdown 导出与 Tiptap JSON 导出均全量透传用户字体，不再回退微软雅黑。"""
    path = Draftsman.export_to_docx(
        session_id="test_unify_kaiti",
        content=SAMPLE_LEGAL_OPINION_MD,
        user_settings={"font_family": "楷体", "header_right": "楷体页眉", "footer_full": "楷体页脚"},
    )
    try:
        with open(path, "rb") as f:
            _assert_all_xml_fonts_strictly_unified(f.read(), "楷体")
    finally:
        if os.path.exists(path):
            os.remove(path)

    # 验证 Tiptap JSON 导出
    tiptap_doc = {
        "type": "doc",
        "content": [
            {"type": "heading", "attrs": {"level": 1}, "content": [{"type": "text", "text": "代理词"}]},
            {"type": "paragraph", "content": [{"type": "text", "text": "正文段落内容。"}]},
            {
                "type": "bulletList",
                "content": [
                    {"type": "listItem", "content": [{"type": "paragraph", "content": [{"type": "text", "text": "证据一"}]}]}
                ],
            },
            {
                "type": "table",
                "content": [
                    {
                        "type": "tableRow",
                        "content": [
                            {"type": "tableCell", "content": [{"type": "paragraph", "content": [{"type": "text", "text": "表头"}]}]},
                        ],
                    }
                ],
            },
        ],
    }
    tpath = Draftsman.export_tiptap_to_docx(
        record_id="test_unify_tiptap",
        tiptap_json=tiptap_doc,
        user_settings={"font_family": "仿宋", "header_right": "仿宋页眉", "footer_full": "仿宋页脚"},
    )
    try:
        with open(tpath, "rb") as f:
            _assert_all_xml_fonts_strictly_unified(f.read(), "仿宋")
    finally:
        if os.path.exists(tpath):
            os.remove(tpath)


def test_document_template_config_matches_545_defaults():
    """验证 SSOT 默认模板参数已统一对齐 #545 标准。"""
    assert DOCUMENT_TEMPLATE_CONFIG.font_family == "宋体"
    assert DOCUMENT_TEMPLATE_CONFIG.h1_font_size_pt == 22.0
    assert DOCUMENT_TEMPLATE_CONFIG.body_font_size_pt == 14.0
    assert DOCUMENT_TEMPLATE_CONFIG.line_spacing == 1.5
