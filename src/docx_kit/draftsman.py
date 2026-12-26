"""
docx_kit.draftsman — Word 法律文书导出工具

来源：自 `backend/agents/integrators/draftsman.py` 迁移
"""
import logging
import os
import re
from datetime import datetime
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor

from .docx_builder import DocxBuilder

_STRUCTURAL_HTML_TAG_RE = re.compile(
    r"<(?:html|body|h[1-6]|table|thead|tbody|tr|th|td|ul|ol|li|blockquote|pre|section|article)\b",
    re.IGNORECASE,
)
_BLOCK_HTML_ELEMENT_RE = re.compile(
    r"<(p|div|h[1-6]|table|ul|ol|blockquote|pre|section|article|script|style|header|footer|main|nav)\b[^>]*>[\s\S]*?</\1>",
    re.IGNORECASE,
)
_VOID_OR_INLINE_HTML_RE = re.compile(
    r"<(?:br|hr|img)\b[^>]*?/?>|<a\b[^>]*>[\s\S]*?</a>",
    re.IGNORECASE,
)
_MD_ATX_HEADING_RE = re.compile(r"^\s*#{1,6}\s+\S", re.MULTILINE)
_MD_PIPE_TABLE_RE = re.compile(r"^\s*\|[^\n]+\|\s*$", re.MULTILINE)
_MD_BOLD_RE = re.compile(r"\*\*[^*\n]+?\*\*")
_MD_LIST_LINE_RE = re.compile(r"^\s*(?:[-*+]|\d+\.)\s+\S", re.MULTILINE)
_STRONG_HTML_TAG_RE = re.compile(r"<(?:strong|b)\b", re.IGNORECASE)
_P_TAG_RE = re.compile(r"<p\b", re.IGNORECASE)
_HEADING_HTML_TAG_RE = re.compile(r"<h[1-6]\b", re.IGNORECASE)
_BLOCK_CLOSE_TAG_RE = re.compile(
    r"</(?:p|div|h[1-6]|table|ul|ol|blockquote|pre|section|article)>",
    re.IGNORECASE,
)


def _strip_block_html_elements(text: str) -> str:
    """从内到外剥离闭合块级 HTML 元素及独立内联/空标签，返回容器外剩余裸文本。"""
    remaining = text
    for _ in range(8):
        updated = _BLOCK_HTML_ELEMENT_RE.sub("", remaining)
        if updated == remaining:
            break
        remaining = updated
    remaining = _VOID_OR_INLINE_HTML_RE.sub("", remaining)
    return remaining.strip()


def _looks_like_html(text: str) -> bool:
    """判定字符串是否为带结构标签的 HTML 正文，避免 Markdown+div 混排误判为 HTML。"""
    stripped = (text or "").lstrip()
    if not stripped:
        return False
    lowered = stripped.lower()
    if lowered.startswith(("<!doctype", "<html")):
        return True
    if _MD_PIPE_TABLE_RE.search(stripped) and "<table" not in lowered:
        return False
    if not _BLOCK_CLOSE_TAG_RE.search(stripped):
        return False

    outside_text = _strip_block_html_elements(stripped)
    if outside_text:
        return "<table" in lowered

    div_stripped = re.sub(r"</?div\b[^>]*>", "", stripped, flags=re.IGNORECASE)
    if _MD_ATX_HEADING_RE.search(div_stripped) and not _HEADING_HTML_TAG_RE.search(stripped):
        return False

    if not _P_TAG_RE.search(stripped) and not _STRUCTURAL_HTML_TAG_RE.search(stripped):
        if not _STRONG_HTML_TAG_RE.search(div_stripped) and _MD_BOLD_RE.search(div_stripped):
            return False
        if _MD_LIST_LINE_RE.search(div_stripped) or "\n\n" in div_stripped:
            return False

    return True

try:
    from configs import logger, settings
except ImportError:
    logger = logging.getLogger("docx_kit.draftsman")
    settings = None

try:
    from utils import ensure_dir as _utils_ensure_dir
except ImportError:
    _utils_ensure_dir = None


def _ensure_output_dir() -> str:
    """解析并确保输出目录存在（支持从 settings、环境变量读取或默认 ./output）。"""
    if _utils_ensure_dir is not None and settings is not None and hasattr(settings, "OUTPUT_DIR"):
        return str(_utils_ensure_dir(settings.OUTPUT_DIR))
    target = getattr(settings, "OUTPUT_DIR", None) if settings is not None else None
    if not target:
        target = os.environ.get("OUTPUT_DIR", "./output")
    os.makedirs(target, exist_ok=True)
    return str(target)


class Draftsman:
    """
    角色：Draftsman - 导出专业级 Word 法律建议书 (Tool)
    职责：负责将 Markdown 或结构化诊断数据转换为符合法律行业标准的 Word 文档。
    """

    @classmethod
    def _add_styled_heading(
        cls,
        doc: Any,
        text: str,
        level: int,
        user_settings: dict | None = None,
    ) -> Any:
        """添加标题段落并统一绑定显式模板字体。"""
        heading = doc.add_heading(text, level=level)
        DocxBuilder.set_font(heading, user_settings)
        return heading

    @classmethod
    def export_to_docx(
        cls,
        session_id: str,
        content: Any,
        title: str | None = None,
        user_settings: dict | None = None,
    ) -> str:
        """
        导出 Word 法律文书。
        """
        doc = Document()

        # 1. 全局样式设置
        DocxBuilder.setup_styles(doc, user_settings)

        # 2. 页眉与水印设置
        DocxBuilder.setup_header(doc, user_settings)

        # 3. 确定标题与模板类型
        template_type = "diagnostic"
        if isinstance(content, dict):
            template_type = content.get("templateType", "diagnostic")
            if not title:
                title = content.get("case_name") or (
                    "案件材料采集信息单" if template_type == "collection" else "法律意见书"
                )

        # 4. 正文内容渲染（对齐 Web 页面所见即所得，不额外插入一级标题与元数据块）
        if isinstance(content, dict):
            if template_type == "collection":
                DocxBuilder.parse_collection_data_to_docx(doc, content, tmpl=user_settings)
            else:
                DocxBuilder.parse_diagnostic_data_to_docx(doc, content, tmpl=user_settings)
        elif isinstance(content, str) and _looks_like_html(content):
            DocxBuilder.parse_html_to_docx(doc, content, tmpl=user_settings)
        else:
            cls._parse_markdown_to_docx(doc, content, tmpl=user_settings)

        # 6. 页脚
        DocxBuilder.setup_footer(doc, user_settings)

        # 7. 存储
        out_dir = _ensure_output_dir()
        suffix = "collection" if template_type == "collection" else "advice"
        path = os.path.abspath(os.path.join(out_dir, f"{session_id}_{suffix}.docx"))

        doc.save(path)
        logger.info(f"成功导出文档: {path}")
        return path

    @classmethod
    def export_tiptap_to_docx(
        cls,
        record_id: str,
        tiptap_json: dict,
        title: str = "法律建议书",
        user_settings: dict | None = None,
    ) -> str:
        """从 Tiptap JSON 导出专业级 Word 法律建议书"""
        doc = Document()
        DocxBuilder.setup_styles(doc, user_settings)
        DocxBuilder.setup_header(doc, user_settings)

        main_title = cls._add_styled_heading(doc, title, 0, user_settings)
        main_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        meta_p = doc.add_paragraph()
        meta_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        meta_run = meta_p.add_run(f"文件编号：{record_id.upper()}\n出具日期：{datetime.now().strftime('%Y年%m月%d日')}")
        meta_run.font.size = Pt(10)
        meta_run.font.color.rgb = RGBColor(100, 100, 100)
        DocxBuilder.set_font_run(meta_run, user_settings)

        DocxBuilder.parse_json_to_docx(doc, tiptap_json, tmpl=user_settings)

        DocxBuilder.setup_footer(doc, user_settings)
        out_dir = _ensure_output_dir()
        path = os.path.abspath(os.path.join(out_dir, f"{record_id}_tiptap_advice.docx"))
        doc.save(path)
        logger.info(f"成功导出 Tiptap 文档: {path}")
        return path

    @classmethod
    def export_preliminary_report(
        cls,
        case_name: str,
        case_id: str,
        parties: list[str],
        timeline: list[dict],
        uncertain_points: str,
        questions_to_client: str,
        user_settings: dict | None = None,
    ) -> str:
        """生成《初步案情纪要》Word 文档（带水印）。"""
        doc = Document()
        DocxBuilder.setup_styles(doc, user_settings)
        DocxBuilder.setup_header(doc, user_settings)

        # 标题
        main_title = cls._add_styled_heading(doc, "初步案情纪要", 0, user_settings)
        main_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # 元数据
        meta_p = doc.add_paragraph()
        meta_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        meta_run = meta_p.add_run(
            f"案件名称：{case_name}\n文件编号：{case_id[:8].upper()}\n"
            f"出具日期：{datetime.now().strftime('%Y年%m月%d日')}"
        )
        meta_run.font.size = Pt(10)
        meta_run.font.color.rgb = RGBColor(100, 100, 100)
        DocxBuilder.set_font_run(meta_run, user_settings)

        doc.add_paragraph()  # 空行

        # 第一部分：当事人
        cls._add_styled_heading(doc, "一、当事人信息", 1, user_settings)
        if parties:
            for party in parties:
                p = doc.add_paragraph(party, style="List Bullet")
                DocxBuilder.set_font(p, user_settings)
        else:
            p = doc.add_paragraph("暂无当事人信息")
            if p.runs:
                p.runs[0].italic = True
            DocxBuilder.set_font(p, user_settings)

        # 第二部分：时间线
        cls._add_styled_heading(doc, "二、关键时间线", 1, user_settings)
        if timeline:
            for item in timeline:
                date_str = item.get("date") or item.get("time_point") or "时间不详"
                event_str = item.get("event", "")
                p = doc.add_paragraph()
                date_run = p.add_run(f"{date_str}：")
                date_run.bold = True
                p.add_run(event_str)
                DocxBuilder.set_font(p, user_settings)
        else:
            p = doc.add_paragraph("暂无时间线数据")
            if p.runs:
                p.runs[0].italic = True
            DocxBuilder.set_font(p, user_settings)

        # 第三部分：不确定点与疑点
        if uncertain_points:
            cls._add_styled_heading(doc, "三、不确定点与疑点", 1, user_settings)
            for line in uncertain_points.strip().split("\n"):
                line = line.strip()
                if not line:
                    continue
                line = line.lstrip("- ").strip()
                if line:
                    p = doc.add_paragraph(line, style="List Bullet")
                    DocxBuilder.set_font(p, user_settings)

        # 第四部分：需向当事人追问
        if questions_to_client:
            cls._add_styled_heading(doc, "四、需向当事人追问事项", 1, user_settings)
            for line in questions_to_client.strip().split("\n"):
                line = line.strip()
                if not line:
                    continue
                line = line.lstrip("- ").strip()
                if line:
                    p = doc.add_paragraph(line, style="List Bullet")
                    DocxBuilder.set_font(p, user_settings)

        # 页脚（含水印标识）
        DocxBuilder.setup_footer_with_watermark(doc, "初步案情纪要", user_settings)

        # 存储
        out_dir = _ensure_output_dir()
        path = os.path.abspath(os.path.join(out_dir, f"{case_id}_preliminary_report.docx"))
        doc.save(path)
        logger.info(f"成功导出初步案情纪要: {path}")
        return path

    @classmethod
    def export_full_report(
        cls,
        case_id: str,
        case_name: str,
        case_info: dict,
        sorted_nodes_content: list[tuple[str, str]],
        user_settings: dict | None = None,
    ) -> str:
        """导出完整办案报告为专业级 Word 文档"""
        doc = Document()
        DocxBuilder.setup_styles(doc, user_settings)
        DocxBuilder.setup_header(doc, user_settings)

        # 标题
        main_title = cls._add_styled_heading(doc, "办案评估报告", 0, user_settings)
        main_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # 元数据
        meta_p = doc.add_paragraph()
        meta_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        meta_run = meta_p.add_run(
            f"案件名称：{case_name}\n文件编号：{case_id[:8].upper()}\n"
            f"出具日期：{datetime.now().strftime('%Y年%m月%d日')}"
        )
        meta_run.font.size = Pt(10)
        meta_run.font.color.rgb = RGBColor(100, 100, 100)
        DocxBuilder.set_font_run(meta_run, user_settings)

        doc.add_paragraph()  # 空行

        # 第一部分：基本信息
        cls._add_styled_heading(doc, "一、案件基本信息", 1, user_settings)
        for k, v in case_info.items():
            p = doc.add_paragraph()
            r = p.add_run(f"{k}：")
            r.bold = True
            DocxBuilder.set_font_run(r, user_settings)
            p.add_run(str(v))
            DocxBuilder.set_font(p, user_settings)

        doc.add_paragraph()  # 空行

        # 第二部分：研判成果内容
        cls._add_styled_heading(doc, "二、研判成果内容", 1, user_settings)
        if not sorted_nodes_content:
            p = doc.add_paragraph()
            run = p.add_run("暂无已完成的节点成果数据")
            run.italic = True
            DocxBuilder.set_font_run(run, user_settings)
        else:
            for node_title, markdown_content in sorted_nodes_content:
                cls._add_styled_heading(doc, node_title, 2, user_settings)
                
                # 过滤节点 Markdown 开头的 `# ` 标题行，避免与 `node_title` 重复
                clean_md = markdown_content
                if isinstance(markdown_content, str):
                    lines = markdown_content.split("\n")
                    first_non_empty_idx = -1
                    for idx, line in enumerate(lines):
                        stripped = line.strip()
                        if not stripped or stripped.startswith("---") or stripped.startswith("***"):
                            continue
                        if stripped.startswith("# "):
                            first_non_empty_idx = idx
                        break
                    if first_non_empty_idx != -1:
                        clean_md = "\n".join(lines[first_non_empty_idx + 1:])
                
                if isinstance(markdown_content, str) and _looks_like_html(markdown_content):
                    DocxBuilder.parse_html_to_docx(doc, markdown_content, tmpl=user_settings)
                else:
                    DocxBuilder.parse_markdown_to_docx(doc, clean_md, tmpl=user_settings)

        DocxBuilder.setup_footer(doc, user_settings)

        out_dir = _ensure_output_dir()
        path = os.path.abspath(os.path.join(out_dir, f"{case_id}_full_report.docx"))
        doc.save(path)
        logger.info(f"成功导出完整办案报告: {path}")
        return path

    # === Backwards Compatibility Delegates to DocxBuilder ===
    @staticmethod
    def _setup_styles(doc: Any, tmpl: Any = None) -> None:
        DocxBuilder.setup_styles(doc, tmpl)

    @staticmethod
    def _setup_header(doc: Any, tmpl: Any = None) -> None:
        DocxBuilder.setup_header(doc, tmpl)

    @staticmethod
    def _setup_footer(doc: Any, tmpl: Any = None) -> None:
        DocxBuilder.setup_footer(doc, tmpl)

    @staticmethod
    def _setup_footer_with_watermark(doc: Any, report_type: str, tmpl: Any = None) -> None:
        DocxBuilder.setup_footer_with_watermark(doc, report_type, tmpl)

    @staticmethod
    def _sanitize_docx_fonts(doc: Any, primary_font: str = "宋体") -> None:
        DocxBuilder.sanitize_docx_fonts(doc, primary_font)

    @staticmethod
    def _set_font(paragraph: Any, tmpl: Any = None) -> None:
        DocxBuilder.set_font(paragraph, tmpl)

    @staticmethod
    def _set_font_run(run: Any, tmpl: Any = None) -> None:
        DocxBuilder.set_font_run(run, tmpl)

    @staticmethod
    def _parse_collection_data_to_docx(doc: Any, data: Any, tmpl: Any = None) -> None:
        DocxBuilder.parse_collection_data_to_docx(doc, data, tmpl)

    @staticmethod
    def _parse_diagnostic_data_to_docx(doc: Any, data: Any, tmpl: Any = None) -> None:
        DocxBuilder.parse_diagnostic_data_to_docx(doc, data, tmpl)

    @staticmethod
    def _parse_markdown_to_docx(doc: Any, content: str, tmpl: Any = None) -> None:
        DocxBuilder.parse_markdown_to_docx(doc, content, tmpl=tmpl)

    @staticmethod
    def _parse_json_to_docx(parent_doc: Any, node: Any, state: Any = None, tmpl: Any = None) -> None:
        DocxBuilder.parse_json_to_docx(parent_doc, node, state, tmpl=tmpl)

    @staticmethod
    def _add_markdown_runs_to_paragraph(paragraph: Any, text: str, tmpl: Any = None) -> None:
        DocxBuilder.add_markdown_runs_to_paragraph(paragraph, text, tmpl=tmpl)

    @staticmethod
    def _add_table_to_doc(doc: Any, table_lines: list[str], tmpl: Any = None) -> None:
        DocxBuilder._add_table_to_doc(doc, table_lines, tmpl=tmpl)
