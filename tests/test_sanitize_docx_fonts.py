"""test_sanitize_docx_fonts — 验证导出的 Word 文档字体净化，防止第三方软件报缺失字体"""

import io
import xml.etree.ElementTree as ET
import zipfile

from docx import Document
from docx_kit.docx_styles import setup_styles
from docx_kit.draftsman import Draftsman


def test_sanitize_docx_fonts_removes_unwanted_fonts():
    """验证直接对空白 Document 执行字体净化后，底层 XML 均无日文及过时字体。"""
    doc = Document()
    setup_styles(doc)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)

    with zipfile.ZipFile(buf) as z:
        # 1. 检查 fontTable.xml
        font_table_data = z.read("word/fontTable.xml").decode("utf-8")
        assert "ゴシック" not in font_table_data
        assert "明朝" not in font_table_data
        # 确保 OpenXML 核心命名空间未被 ElementTree 破坏
        assert "<w:fonts" in font_table_data
        assert "xmlns:w14=" in font_table_data
        assert "ns0:" not in font_table_data
        root = ET.fromstring(font_table_data)
        w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        font_names = [f.attrib.get(f"{{{w_ns}}}name") for f in root]
        assert "Courier" not in font_names
        assert "宋体" in font_names

        # 2. 检查 theme1.xml
        theme_data = z.read("word/theme/theme1.xml").decode("utf-8")
        assert "ゴシック" not in theme_data
        assert "明朝" not in theme_data

        # 3. 检查 styles.xml 与 stylesWithEffects.xml 中的 Courier
        styles_data = z.read("word/styles.xml").decode("utf-8")
        assert 'w:ascii="Courier"' not in styles_data
        assert 'w:hAnsi="Courier"' not in styles_data

        if "word/stylesWithEffects.xml" in z.namelist():
            swe_data = z.read("word/stylesWithEffects.xml").decode("utf-8")
            assert 'w:ascii="Courier"' not in swe_data
            assert 'w:hAnsi="Courier"' not in swe_data


def test_draftsman_export_docx_is_sanitized():
    """验证 Draftsman.export_to_docx 真实导出的文档不含缺失字体。"""
    path = Draftsman.export_to_docx(
        session_id="test_font_sanitization",
        content="# 案情分析与法律意见\n\n根据《民法典》相关规定，本案事实清楚，证据确实充分。",
        title="测试法律文书",
    )
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if any(k in name for k in ("fontTable", "theme", "styles")):
                    content = z.read(name).decode("utf-8", errors="ignore")
                    assert "ゴシック" not in content, f"Found ゴシック in {name}"
                    assert "明朝" not in content, f"Found 明朝 in {name}"
                    # 确保没有独立的 Courier (排除 Courier New)
                    lines_with_courier = [
                        line for line in content.split("\n")
                        if "Courier" in line and "Courier New" not in line
                    ]
                    assert not lines_with_courier, f"Found bare Courier in {name}: {lines_with_courier}"
    finally:
        import os
        if os.path.exists(path):
            os.remove(path)
