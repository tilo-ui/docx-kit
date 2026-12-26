"""
docx_kit — 导入与模块化验证测试

验证：
1. 顶层 `docx_kit` 可正常导入 Draftsman 与 DocxBuilder
2. `docx_kit.docx_builder.DocxBuilder` 门面类完整暴露所有排版与 AST 解析方法
3. 4 个拆分子模块可独立导入并能正常调用
4. Draftsman 关键方法签名保持一致
"""

from docx import Document


class TestToolsExportImportPath:
    """验证 docx_kit 包的导入路径与门面完整性"""

    def test_import_top_level(self):
        """顶层 __init__ 暴露 Draftsman 与 DocxBuilder"""
        from docx_kit import DocxBuilder, Draftsman  # noqa: F401

        assert Draftsman is not None
        assert DocxBuilder is not None

    def test_import_submodule(self):
        """子模块 draftsman 与 docx_builder 可独立导入"""
        from docx_kit.docx_builder import DocxBuilder as B  # noqa: F401
        from docx_kit.draftsman import Draftsman as D  # noqa: F401

        assert D is not None
        assert B is not None

    def test_submodule_matches_top_level(self):
        """子模块导入的类与顶层 __init__ 暴露的是同一对象"""
        from docx_kit import DocxBuilder, Draftsman
        from docx_kit.docx_builder import DocxBuilder as B
        from docx_kit.draftsman import Draftsman as D

        assert D is Draftsman
        assert B is DocxBuilder

    def test_draftsman_has_expected_methods(self):
        """Draftsman 应暴露所有原方法"""
        from docx_kit import Draftsman

        expected_methods = [
            "export_to_docx",
            "export_tiptap_to_docx",
            "export_preliminary_report",
            "export_full_report",
        ]
        for method_name in expected_methods:
            assert hasattr(Draftsman, method_name), (
                f"Draftsman missing method: {method_name}"
            )

    def test_docx_builder_facade_methods(self):
        """DocxBuilder 门面应暴露所有样式、批注、Markdown、Tiptap 及业务数据转换方法"""
        from docx_kit.docx_builder import DocxBuilder

        expected_methods = [
            "setup_styles",
            "setup_header",
            "setup_footer",
            "setup_footer_with_watermark",
            "set_font",
            "set_font_run",
            "add_blockquote",
            "add_hr",
            "_get_document",
            "_flush_active_comment",
            "add_markdown_runs_to_paragraph",
            "parse_markdown_to_docx",
            "_add_table_to_doc",
            "parse_json_to_docx",
            "parse_collection_data_to_docx",
            "parse_diagnostic_data_to_docx",
        ]
        for method_name in expected_methods:
            assert hasattr(DocxBuilder, method_name), (
                f"DocxBuilder missing method: {method_name}"
            )

    def test_submodules_direct_import_and_execution(self):
        """4 个拆分子模块可独立导入并正常执行"""
        from docx_kit.docx_inline_parser import (
            add_markdown_runs_to_paragraph,
            get_document,
        )
        from docx_kit.docx_markdown_parser import (
            add_table_to_doc,
            parse_markdown_to_docx,
        )
        from docx_kit.docx_styles import (
            add_blockquote,
            add_hr,
            set_font,
            set_font_run,
            setup_footer,
            setup_header,
            setup_styles,
        )
        from docx_kit.docx_tiptap_parser import parse_json_to_docx

        doc = Document()
        setup_styles(doc)
        setup_header(doc)
        setup_footer(doc)

        p = doc.add_paragraph()
        run = p.add_run("测试文本")
        set_font_run(run)
        set_font(p)

        add_blockquote(doc, "引用内容")
        add_hr(doc)

        add_markdown_runs_to_paragraph(
            p, "带有 **加粗** 与 [[批注文本||comment:批注内容]]"
        )
        assert get_document(p) is not None

        parse_markdown_to_docx(doc, "# 标题一\n- 列表项\n正文段落")
        add_table_to_doc(doc, ["| A | B |", "|---|---|", "| 1 | 2 |"])

        parse_json_to_docx(
            doc,
            {
                "type": "doc",
                "content": [
                    {
                        "type": "paragraph",
                        "content": [{"type": "text", "text": "Tiptap段落"}],
                    }
                ],
            },
        )

        assert len(doc.paragraphs) > 0
        assert len(doc.tables) > 0
