"""
docx_kit.docx_builder — Word 文档底层排版与解析构建器（门面类）

职责：作为 Word 导出排版与解析的统一门面（Facade），汇聚样式管理、行内语法/批注解析、
Markdown 块级解析及 Tiptap JSON 转换子模块，保持外部接口与历史调用 100% 兼容。
"""
from datetime import datetime
from typing import Any

from .docx_inline_parser import (
    add_markdown_runs_to_paragraph as _add_markdown_runs_to_paragraph,
)
from .docx_inline_parser import (
    flush_active_comment as _flush_active_comment,
)
from .docx_inline_parser import (
    get_document as _get_document,
)
from .docx_markdown_parser import (
    add_table_to_doc as _add_table_to_doc,
)
from .docx_markdown_parser import (
    parse_judicial_markdown_to_docx as _parse_judicial_markdown_to_docx,
)
from .docx_markdown_parser import (
    parse_markdown_to_docx as _parse_markdown_to_docx,
)
from .docx_styles import (
    add_blockquote as _add_blockquote,
)
from .docx_styles import (
    add_hr as _add_hr,
)
from .docx_styles import (
    sanitize_docx_fonts as _sanitize_docx_fonts,
)
from .docx_styles import (
    set_font as _set_font,
)
from .docx_styles import (
    set_font_run as _set_font_run,
)
from .docx_styles import (
    setup_footer as _setup_footer,
)
from .docx_styles import (
    setup_footer_with_watermark as _setup_footer_with_watermark,
)
from .docx_styles import (
    setup_header as _setup_header,
)
from .docx_styles import (
    setup_judicial_footer as _setup_judicial_footer,
)
from .docx_styles import (
    setup_judicial_header as _setup_judicial_header,
)
from .docx_styles import (
    setup_judicial_styles as _setup_judicial_styles,
)
from .docx_styles import (
    setup_styles as _setup_styles,
)
from .docx_html_parser import (
    parse_html_to_docx as _parse_html_to_docx,
)
from .docx_tiptap_parser import (
    parse_json_to_docx as _parse_json_to_docx,
)


class DocxBuilder:
    """Word 文档排版样式与内容解析构建器门面类。"""

    # 1. 样式与页面布局委托
    setup_styles = staticmethod(_setup_styles)
    setup_judicial_styles = staticmethod(_setup_judicial_styles)
    setup_judicial_header = staticmethod(_setup_judicial_header)
    setup_judicial_footer = staticmethod(_setup_judicial_footer)
    sanitize_docx_fonts = staticmethod(_sanitize_docx_fonts)
    setup_header = staticmethod(_setup_header)
    setup_footer = staticmethod(_setup_footer)
    setup_footer_with_watermark = staticmethod(_setup_footer_with_watermark)
    set_font = staticmethod(_set_font)
    set_font_run = staticmethod(_set_font_run)
    add_blockquote = staticmethod(_add_blockquote)
    add_hr = staticmethod(_add_hr)

    # 2. 行内语法与原生批注委托
    _get_document = staticmethod(_get_document)
    _flush_active_comment = staticmethod(_flush_active_comment)
    add_markdown_runs_to_paragraph = staticmethod(_add_markdown_runs_to_paragraph)

    # 3. Markdown 块级与表格解析委托
    parse_markdown_to_docx = staticmethod(_parse_markdown_to_docx)
    parse_judicial_markdown_to_docx = staticmethod(_parse_judicial_markdown_to_docx)
    _add_table_to_doc = staticmethod(_add_table_to_doc)

    # 4. Tiptap JSON AST & 权威 HTML 递归解析委托
    parse_json_to_docx = staticmethod(_parse_json_to_docx)
    parse_html_to_docx = staticmethod(_parse_html_to_docx)

    # 5. 特定业务数据转换
    @staticmethod
    def parse_collection_data_to_docx(doc: Any, data: Any, tmpl: Any = None) -> None:
        """解析案件采集数据并渲染到 Word 文档中。"""
        p1 = doc.add_paragraph()
        r1 = p1.add_run("案件类型：")
        r1.bold = True
        p1.add_run(data.get("legal_category") or "通用案由")
        DocxBuilder.set_font(p1, tmpl)

        p2 = doc.add_paragraph()
        r2 = p2.add_run("采集日期：")
        r2.bold = True
        p2.add_run(data.get("generated_at") or datetime.now().strftime("%Y-%m-%d"))
        DocxBuilder.set_font(p2, tmpl)

        DocxBuilder.add_blockquote(
            doc,
            "提示：本文档仅用于案情事实提纯与证据梳理，不作为最终法律评估建议。",
            tmpl,
        )
        DocxBuilder.add_hr(doc, tmpl)

        h1 = doc.add_heading("第一部分：关键事实梳理", level=2)
        DocxBuilder.set_font(h1, tmpl)
        facts = data.get("facts_summary", [])
        if facts:
            for fact in facts:
                p = doc.add_paragraph(fact, style="List Number")
                DocxBuilder.set_font(p, tmpl)
        else:
            p = doc.add_paragraph("暂无关键事实记录。")
            p.italic = True
            DocxBuilder.set_font(p, tmpl)

        DocxBuilder.add_hr(doc, tmpl)

        h2 = doc.add_heading("第二部分：存量与建议证据清单", level=2)
        DocxBuilder.set_font(h2, tmpl)
        evidence = data.get("evidence", [])
        if evidence:
            for item in evidence:
                p = doc.add_paragraph(f"[ ] {item}", style="List Bullet")
                DocxBuilder.set_font(p, tmpl)
        else:
            p = doc.add_paragraph(
                "暂无明确证据建议，请在后续交互中由专家确认。"
            )
            p.italic = True
            DocxBuilder.set_font(p, tmpl)

        DocxBuilder.add_hr(doc, tmpl)

        h3 = doc.add_heading("第三部分：下一步待补材料记录", level=2)
        DocxBuilder.set_font(h3, tmpl)
        next_steps = [
            "补充当事人身份证明复印件/扫描件",
            "整理补充现有证据的原始载体/介质",
        ]
        for step in next_steps:
            p = doc.add_paragraph(f"[ ] {step}", style="List Bullet")
            DocxBuilder.set_font(p, tmpl)

    @staticmethod
    def parse_diagnostic_data_to_docx(doc: Any, data: Any, tmpl: Any = None) -> None:
        """解析诊断结论并渲染为 Word 格式。"""
        content = data.get("conclusion") or ""
        DocxBuilder.parse_markdown_to_docx(doc, content, tmpl=tmpl)
