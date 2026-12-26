"""
test_docx_template_sync — 验证 Word 导出流水线与前端显示保持一致

覆盖内容：
  1. setup_header 页眉文案与 template_config 一致
  2. setup_footer 页脚文案与 template_config 一致
  3. 正文样式字号与 template_config 一致
  4. 表格字号与 template_config 一致
  5. 完整导出流程中页眉/页脚/字号均保持一致
"""

from __future__ import annotations

from docx import Document
from docx_kit.docx_builder import DocxBuilder
from docx_kit.draftsman import Draftsman
from docx_kit.template_config import DOCUMENT_TEMPLATE_CONFIG


class TestHeaderFooterSync:
    """页眉/页脚与 template_config 一致性"""

    def test_header_text_matches_config(self):
        doc = Document()
        DocxBuilder.setup_styles(doc)
        DocxBuilder.setup_header(doc)
        header_text = doc.sections[0].header.paragraphs[0].text
        assert header_text == DOCUMENT_TEMPLATE_CONFIG.header_right
        # 默认具备合规兜底文案，保证系统文书始终带有页眉
        assert header_text == "田螺法律 · 智能法律研判"

    def test_footer_text_matches_config(self):
        doc = Document()
        DocxBuilder.setup_styles(doc)
        DocxBuilder.setup_footer(doc)
        footer_text = doc.sections[0].footer.paragraphs[0].text
        assert footer_text == DOCUMENT_TEMPLATE_CONFIG.footer_full

    def test_body_font_size_matches_config(self):
        doc = Document()
        DocxBuilder.setup_styles(doc)
        normal_style = doc.styles["Normal"]
        # python-docx 的 Pt 是 Length 类型，需要转换为数值比较
        assert normal_style.font.size is not None
        assert abs(float(normal_style.font.size.pt) - DOCUMENT_TEMPLATE_CONFIG.body_font_size_pt) < 0.01

    def test_heading_font_sizes_match_config(self):
        doc = Document()
        DocxBuilder.setup_styles(doc)
        for i, expected_pt in [
            (1, DOCUMENT_TEMPLATE_CONFIG.h1_font_size_pt),
            (2, DOCUMENT_TEMPLATE_CONFIG.h2_font_size_pt),
            (3, DOCUMENT_TEMPLATE_CONFIG.h3_font_size_pt),
        ]:
            h_style = doc.styles[f"Heading {i}"]
            assert h_style.font.size is not None
            assert abs(float(h_style.font.size.pt) - expected_pt) < 0.01

    def test_font_family_matches_config(self):
        doc = Document()
        DocxBuilder.setup_styles(doc)
        normal_style = doc.styles["Normal"]
        assert normal_style.font.name == DOCUMENT_TEMPLATE_CONFIG.font_family


class TestTableFontSize:
    """表格字号与 template_config 一致性"""

    def test_markdown_table_header_size(self):
        doc = Document()
        DocxBuilder.setup_styles(doc)
        table_lines = [
            "| 序号 | 名称 |",
            "| --- | --- |",
            "| 1 | 合同 |",
        ]
        DocxBuilder._add_table_to_doc(doc, table_lines)
        table = doc.tables[0]
        # cell.text = "" 会创建一个空 run，后续 add_run 追加文本 run
        header_cell_run = table.rows[0].cells[0].paragraphs[0].runs[-1]
        assert header_cell_run.font.size is not None
        assert abs(float(header_cell_run.font.size.pt) - DOCUMENT_TEMPLATE_CONFIG.table_header_font_size_pt) < 0.01

    def test_markdown_table_body_size(self):
        doc = Document()
        DocxBuilder.setup_styles(doc)
        table_lines = [
            "| 序号 | 名称 |",
            "| --- | --- |",
            "| 1 | 合同 |",
        ]
        DocxBuilder._add_table_to_doc(doc, table_lines)
        table = doc.tables[0]
        body_cell_run = table.rows[1].cells[1].paragraphs[0].runs[-1]
        assert body_cell_run.font.size is not None
        assert abs(float(body_cell_run.font.size.pt) - DOCUMENT_TEMPLATE_CONFIG.table_font_size_pt) < 0.01


class TestFullExportSync:
    """完整导出流程一致性"""

    def test_export_to_docx_header_footer_matches_config(self):
        """Draftsman.export_to_docx 的页眉/页脚应与配置一致"""
        content = "# 测试标题\n\n正文内容测试。\n\n| 序号 | 字段 |\n| --- | --- |\n| 1 | 值 |"
        path = Draftsman.export_to_docx(
            session_id="test-sync-001",
            content=content,
            title="测试文档",
        )

        doc = Document(path)
        # 页眉
        header_text = doc.sections[0].header.paragraphs[0].text
        assert header_text == DOCUMENT_TEMPLATE_CONFIG.header_right
        # 页脚
        footer_text = doc.sections[0].footer.paragraphs[0].text
        assert footer_text == DOCUMENT_TEMPLATE_CONFIG.footer_full
        # 正文字号
        normal_style = doc.styles["Normal"]
        assert abs(float(normal_style.font.size.pt) - DOCUMENT_TEMPLATE_CONFIG.body_font_size_pt) < 0.01

        import os
        os.remove(path)


class TestJudicialFooterPageNumberOnly:
    """司法诉讼文书页脚只允许出现页码，不得混入用户页脚文案"""

    def test_judicial_footer_ignores_custom_footer_text(self):
        from docx_kit.template_config import resolve_genre_template

        settings = {"footer_left": "页脚", "footer_full": "word页脚"}
        cfg = resolve_genre_template("complaint", settings)
        doc = Document()
        DocxBuilder.setup_judicial_footer(doc, tmpl=cfg)

        footer = doc.sections[0].footer
        assert len(footer.paragraphs) == 1
        assert "页脚" not in footer.paragraphs[0].text
        assert footer.paragraphs[0].text == "第 1 页 共 1 页"

    def test_judicial_footer_default_has_no_confidential_text(self):
        from docx_kit.template_config import resolve_genre_template

        cfg = resolve_genre_template("complaint", None)
        doc = Document()
        DocxBuilder.setup_judicial_footer(doc, tmpl=cfg)

        footer = doc.sections[0].footer
        assert len(footer.paragraphs) == 1
        assert footer.paragraphs[0].text == "第 1 页 共 1 页"


class TestUserDocTemplateOverrides:
    """用户自定义模板在导出流水线中的生效验证"""

    def test_setup_header_with_user_settings(self):
        """验证传入用户 settings 时，页眉文本与水印生效"""
        settings = {
            "header_right": "张律师 · 民商诉讼团队",
            "watermark_word_text": "机密评估材料",
        }
        doc = Document()
        DocxBuilder.setup_styles(doc, settings)
        DocxBuilder.setup_header(doc, settings)

        header_p = doc.sections[0].header.paragraphs[0]
        assert header_p.text == "张律师 · 民商诉讼团队"
        # 验证包含防伪水印 XML
        header_xml = header_p._p.xml
        assert "机密评估材料" in header_xml
        assert "PowerPlusWaterMarkObject" in header_xml

    def test_setup_footer_with_user_settings(self):
        """验证传入用户 settings 时，页脚完整文案生效"""
        settings = {
            "footer_full": "© 2026 张律师工作室 · 专属报告",
        }
        doc = Document()
        DocxBuilder.setup_styles(doc, settings)
        DocxBuilder.setup_footer(doc, settings)

        footer_text = doc.sections[0].footer.paragraphs[0].text
        assert footer_text == "© 2026 张律师工作室 · 专属报告"

    def test_setup_footer_with_watermark_prefix(self):
        """验证带报告类型的页脚使用用户的 footer_left 作为前缀"""
        settings = {
            "footer_left": "内部讨论稿",
        }
        doc = Document()
        DocxBuilder.setup_styles(doc, settings)
        DocxBuilder.setup_footer_with_watermark(doc, "初步案情纪要", settings)

        footer_text = doc.sections[0].footer.paragraphs[0].text
        assert footer_text == "内部讨论稿 · 初步案情纪要"

    def test_watermark_fallback_and_escaping(self):
        """验证只有 watermark_text 时自动回退至 Word 水印，且特殊字符被 XML 转义安全注入"""
        settings = {
            "watermark_text": "绝密 & <特殊> \"标识\"",
        }
        doc = Document()
        DocxBuilder.setup_styles(doc, settings)
        DocxBuilder.setup_header(doc, settings)

        header_xml = doc.sections[0].header.paragraphs[0]._p.xml
        # 验证安全转义与回退注入
        assert "绝密 &amp; &lt;特殊&gt; &quot;标识&quot;" in header_xml

    def test_footer_fallback_when_footer_full_empty(self):
        """验证未设置 footer_full 但设置了 footer_left 时，setup_footer 自动回退"""
        settings = {
            "footer_left": "© 2026 张律师工作室",
            "footer_full": "",
        }
        doc = Document()
        DocxBuilder.setup_styles(doc, settings)
        DocxBuilder.setup_footer(doc, settings)

        footer_text = doc.sections[0].footer.paragraphs[0].text
        assert footer_text == "© 2026 张律师工作室"

    def test_camelcase_alias_compatibility(self):
        """验证前端 camelCase 键格式传入时同样能被正确解析"""
        settings = {
            "headerRight": "前端驼峰页眉",
            "watermarkWordText": "前端驼峰水印",
            "footerFull": "前端驼峰页脚",
        }
        doc = Document()
        DocxBuilder.setup_styles(doc, settings)
        DocxBuilder.setup_header(doc, settings)
        DocxBuilder.setup_footer(doc, settings)

        assert doc.sections[0].header.paragraphs[0].text == "前端驼峰页眉"
        assert doc.sections[0].footer.paragraphs[0].text == "前端驼峰页脚"
        assert "前端驼峰水印" in doc.sections[0].header.paragraphs[0]._p.xml

    def test_draftsman_full_report_applies_user_template(self):
        """验证 Draftsman.export_full_report 导出全量报告时正确应用用户模板"""
        user_settings = {
            "header_right": "某某律师事务所",
            "footer_full": "某某律师事务所 · 版权所有",
            "watermark_word_text": "内部专用",
        }
        path = Draftsman.export_full_report(
            case_id="test-full-001",
            case_name="张三诉李四买卖合同纠纷",
            case_info={"案件名称": "张三诉李四买卖合同纠纷"},
            sorted_nodes_content=[("第一阶段", "已查明核心事实。")],
            user_settings=user_settings,
        )

        doc = Document(path)
        header_p = doc.sections[0].header.paragraphs[0]
        assert header_p.text == "某某律师事务所"
        assert "内部专用" in header_p._p.xml

        footer_text = doc.sections[0].footer.paragraphs[0].text
        assert footer_text == "某某律师事务所 · 版权所有"

        import os
        os.remove(path)

