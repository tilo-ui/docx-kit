"""
docx_kit.docx_script_kit — 沙箱 Python 脚本声明式 `.docx` 构建器

职责：面向 Agent 沙箱内的 Python 脚本，提供高层声明式构建 API（`LegalDocxBuilder`），
自动加载 `/home/user/work/.tilo/user_template_settings.json`、解析文种版式并复用既有
`DocxBuilder` / Markdown / HTML / 表格渲染内核，产出**唯一** `.docx` 成品（不双存 HTML 底座）。
"""
from __future__ import annotations

import json
import logging
import os
from io import BytesIO
from pathlib import Path
from typing import Any, Sequence, Union

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt

try:
    from configs import logger
except ImportError:
    logger = logging.getLogger("docx_kit.script_kit")

from .docx_pagination import (
    apply_attachment_page_breaks,
    apply_different_first_page,
    apply_signature_keep_with_next,
    inject_page_number_fields,
    insert_native_toc,
)
from .docx_styles import (
    set_font_run,
    setup_judicial_footer,
    setup_judicial_header,
    setup_judicial_styles,
    setup_styles,
)
from .docx_header_footer import setup_footer, setup_header
from .docx_table_renderer import render_table
from .genre_profiles import DocGenre, JUDICIAL_GENRES, coerce_doc_genre, genre_features
from .template_config import (
    KEY_ALIAS_MAP,
    USER_CONFIGURABLE_TEXT_FIELDS,
    DocumentTemplateConfig,
    resolve_genre_template,
)

DEFAULT_SETTINGS_PATH = Path(
    os.environ.get(
        "TILO_USER_SETTINGS_PATH",
        "/home/user/work/.tilo/user_template_settings.json",
    )
)

BaseDocxSource = Union[Path, str, bytes, bytearray]

_PAGE_FRAME_KEYS = frozenset(USER_CONFIGURABLE_TEXT_FIELDS) | {
    "page_number_format",
    "show_page_number_on_first_page",
}
_HEADER_FRAME_KEYS = frozenset(
    {"header_right", "logo_url", "watermark_text", "watermark_word_text"}
)
_FOOTER_FRAME_KEYS = frozenset(
    {"footer_left", "footer_full", "page_number_format", "show_page_number_on_first_page"}
)


def _explicit_page_frame_fields(settings: dict[str, Any] | None) -> set[str]:
    """识别用户显式配置的页眉/页脚/水印/页码字段（默认值不算显式配置）。"""
    if not isinstance(settings, dict):
        return set()
    flat: dict[str, Any] = dict(settings)
    for sub_key in ("page", "margins", "margin", "typography", "styles", "header", "footer", "watermark"):
        sub = settings.get(sub_key)
        if isinstance(sub, dict):
            flat.update(sub)
    canonical = {KEY_ALIAS_MAP.get(str(key), str(key)) for key in flat}
    return canonical & _PAGE_FRAME_KEYS


def _load_base_docx(source: BaseDocxSource) -> Any:
    """打开用户参考底稿（自动在内存副本规范化 `.dotx` 并拒绝含宏 `.dotm`），绝不写回原文件。"""
    from .docx_template_norm import normalize_template_bytes

    if isinstance(source, (bytes, bytearray)):
        payload = bytes(source)
        if not payload:
            raise ValueError("base_docx 不能为空字节")
        normalized, _ = normalize_template_bytes(payload)
        return Document(BytesIO(normalized))
    path = Path(source)
    if not path.is_file():
        raise FileNotFoundError(f"base_docx 不存在: {path}")
    normalized, _ = normalize_template_bytes(path.read_bytes(), filename=path.name)
    return Document(BytesIO(normalized))


def _clear_document_body(doc: Any) -> None:
    """清空正文内容但保留样式表、页眉页脚与最终节属性。"""
    body = doc.element.body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)


def _detect_body_style(doc: Any) -> str:
    """从底稿中识别正文样式；识别失败时回落 Normal。"""
    for paragraph in doc.paragraphs:
        if not (paragraph.text or "").strip():
            continue
        style_name = str(getattr(getattr(paragraph, "style", None), "name", "") or "")
        if style_name and not style_name.startswith(("Title", "Heading", "标题")):
            return style_name
    return "Normal"


def _add_styled_paragraph(doc: Any, text: str, style_name: str) -> Any:
    """按底稿样式新增段落；样式缺失时回落到默认正文样式。"""
    try:
        return doc.add_paragraph(text, style=style_name)
    except KeyError:
        return doc.add_paragraph(text)


def _load_settings(
    settings_path: Path | str | None,
    template_settings: dict[str, Any] | None,
) -> dict[str, Any]:
    """读取用户模板配置：显式字典优先，其次落盘 JSON，缺失时返回空字典。"""
    if isinstance(template_settings, dict):
        return dict(template_settings)
    if settings_path is None:
        settings_path = DEFAULT_SETTINGS_PATH
    path = Path(settings_path)
    try:
        if not path.is_file():
            return {}
        payload = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        logger.warning(f"[docx_kit] 读取用户模板配置失败，回落默认: {exc}")
        return {}
    return payload if isinstance(payload, dict) else {}


class LegalDocxBuilder:
    """法律文书 `.docx` 声明式构建器（沙箱脚本与业务导出共用）。"""

    def __init__(
        self,
        doc: Any,
        config: DocumentTemplateConfig,
        genre: DocGenre,
        *,
        preserve_base: bool = False,
    ) -> None:
        self.document = doc
        self.config = config
        self.genre = genre
        self._judicial = genre in JUDICIAL_GENRES
        self._features = genre_features(genre)
        self._preserve_base = preserve_base
        self._body_style = "Normal"

    # ─── 构造入口 ───────────────────────────────────────────────
    @classmethod
    def from_sandbox(
        cls,
        genre: object = None,
        *,
        settings_path: Path | str | None = None,
        template_settings: dict[str, Any] | None = None,
        base_docx: BaseDocxSource | None = None,
        clear_body: bool = True,
        with_header_footer: bool = True,
    ) -> "LegalDocxBuilder":
        """从沙箱环境构造构建器。

        传入 `base_docx` 时以用户 DOCX 为底稿：保留其样式表、页面设置、页眉页脚与
        最终节属性，默认清空旧正文（`clear_body=True`），再按底稿正文样式写入新内容；
        原文件只读，绝不覆盖。未传 `base_docx` 时沿用文种预设从空白文档构建。
        """
        settings = _load_settings(settings_path, template_settings)
        normalized = coerce_doc_genre(genre) or DocGenre.GENERAL
        cfg = resolve_genre_template(normalized, settings)

        preserve_base = base_docx is not None
        body_style = "Normal"
        if base_docx is not None:
            doc = _load_base_docx(base_docx)
            body_style = _detect_body_style(doc)
            if clear_body:
                _clear_document_body(doc)
            logger.info(
                "[docx_kit] 使用 base_docx 底稿构建，保留原样式/页眉页脚，正文样式=%s",
                body_style,
            )

            # 底稿模式默认保留原页眉页脚；仅当用户显式配置了页面框架字段时才装配，
            # 且不覆盖底稿页面设置（页边距由底稿决定）。
            explicit_page_fields = _explicit_page_frame_fields(settings)
            if with_header_footer and explicit_page_fields:
                if explicit_page_fields & _HEADER_FRAME_KEYS:
                    setup_header(doc, cfg, apply_page_layout=False)
                if explicit_page_fields & _FOOTER_FRAME_KEYS:
                    setup_footer(doc, cfg)
                apply_different_first_page(doc, cfg)
                logger.info(
                    "[docx_kit] 底稿模式检测到显式页面框架配置，已装配字段=%s",
                    sorted(explicit_page_fields),
                )
        else:
            doc = Document()
            if cls._judicial_genre(normalized):
                setup_judicial_styles(doc, cfg)
                if with_header_footer:
                    setup_judicial_header(doc, cfg)
                    setup_judicial_footer(doc, cfg, include_page_numbers=False)
            else:
                setup_styles(doc, cfg)

            if with_header_footer:
                footer = doc.sections[0].footer.paragraphs[0]
                inject_page_number_fields(footer, cfg)
                apply_different_first_page(doc, cfg)

        builder = cls(doc, cfg, normalized, preserve_base=preserve_base)
        builder._body_style = body_style
        return builder

    @staticmethod
    def _judicial_genre(genre: DocGenre) -> bool:
        return genre in JUDICIAL_GENRES

    def _add_styled_heading(self, text: str, level: int) -> Any:
        """按底稿既有标题样式写入；样式缺失时回落正文段落。"""
        style_name = "Title" if level == 0 else f"Heading {level}"
        try:
            return self.document.add_heading(text, level=level)
        except KeyError:
            paragraph = self.document.add_paragraph(text)
            try:
                paragraph.style = style_name
            except KeyError:
                pass
            return paragraph

    # ─── 内容 API ───────────────────────────────────────────────
    def add_title(self, text: str) -> Any:
        """写入文种主标题（`Title` 样式，司法文书居中）。"""
        if self._preserve_base:
            paragraph = self._add_styled_heading(text, 0)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.first_line_indent = Pt(0)
            paragraph.paragraph_format.keep_with_next = True
            return paragraph

        paragraph = self.document.add_heading("", level=0)
        run = paragraph.add_run(text)
        run.bold = True
        run.font.size = Pt(self.config.h1_font_size_pt)
        set_font_run(run, self.config)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.first_line_indent = Pt(0)
        paragraph.paragraph_format.keep_with_next = True
        return paragraph

    def add_heading(self, text: str, level: int = 1) -> Any:
        """写入层级标题（`Heading n` 真实样式）。"""
        heading_level = min(max(int(level), 1), 4)
        if self._preserve_base:
            paragraph = self._add_styled_heading(text, heading_level)
            paragraph.paragraph_format.keep_with_next = True
            return paragraph

        paragraph = self.document.add_heading("", level=heading_level)
        run = paragraph.add_run(text)
        run.bold = True
        size_map = {
            1: self.config.h2_font_size_pt,
            2: self.config.h3_font_size_pt,
            3: self.config.body_font_size_pt,
            4: self.config.body_font_size_pt,
        }
        run.font.size = Pt(size_map.get(heading_level, self.config.body_font_size_pt))
        set_font_run(run, self.config)
        paragraph.paragraph_format.first_line_indent = Pt(self.config.body_font_size_pt * 2)
        paragraph.paragraph_format.keep_with_next = True
        return paragraph

    def add_body(self, text: str, *, indent: bool | None = None) -> Any:
        """写入正文段落（司法文书默认首行缩进 2 字）。"""
        if self._preserve_base:
            return _add_styled_paragraph(self.document, text, self._body_style)

        paragraph = self.document.add_paragraph()
        paragraph.paragraph_format.line_spacing = self.config.line_spacing
        if indent is None:
            indent = self._judicial
        paragraph.paragraph_format.first_line_indent = (
            Pt(self.config.body_font_size_pt * 2) if indent else Pt(0)
        )
        run = paragraph.add_run(text)
        run.font.size = Pt(self.config.body_font_size_pt)
        set_font_run(run, self.config)
        paragraph.paragraph_format.space_after = Pt(3)
        return paragraph

    def add_party_block(self, lines: Sequence[str]) -> list[Any]:
        """写入当事人信息块（不缩进、不折行）。"""
        return [self.add_body(line, indent=False) for line in lines]

    def add_table(
        self,
        rows: Sequence[Sequence[Any]],
        *,
        header_row: bool = True,
        borderless: bool = False,
    ) -> Any:
        """写入专业表格（表头治理、跨页保护与列语义对齐统一由渲染层承载）。"""
        return render_table(
            self.document,
            rows,
            tmpl=None if self._preserve_base else self.config,
            source="prosemirror",
            header_row=header_row,
            borderless=borderless,
        )

    def add_signature_block(self, lines: Sequence[str]) -> list[Any]:
        """写入落款/签署区（右对齐，落款行 `keep_with_next` 防分页拆散）。"""
        paragraphs: list[Any] = []
        for line in lines:
            alignment = (
                WD_ALIGN_PARAGRAPH.CENTER
                if line.strip().startswith(("此致", "致"))
                else WD_ALIGN_PARAGRAPH.RIGHT
            )
            if self._preserve_base:
                paragraph = _add_styled_paragraph(self.document, line, self._body_style)
                paragraph.alignment = alignment
                paragraph.paragraph_format.first_line_indent = Pt(0)
                paragraph.paragraph_format.keep_with_next = True
                paragraphs.append(paragraph)
                continue

            paragraph = self.document.add_paragraph()
            paragraph.alignment = alignment
            paragraph.paragraph_format.first_line_indent = Pt(0)
            paragraph.paragraph_format.keep_with_next = True
            run = paragraph.add_run(line)
            run.font.size = Pt(self.config.body_font_size_pt)
            set_font_run(run, self.config)
            paragraphs.append(paragraph)
        return paragraphs

    def add_attachment_section(self, title: str, items: Sequence[str] | None = None) -> Any:
        """写入独立附件区（标题从新页开始）。"""
        paragraph = self.add_heading(title, level=1)
        paragraph.paragraph_format.page_break_before = True
        for item in items or []:
            self.add_body(item, indent=False)
        return paragraph

    def add_toc(self, *, levels: str = "1-2", title: str = "目录") -> None:
        """插入原生 `TOC` 域（显式调用，默认不生成）。"""
        insert_native_toc(self.document, levels=levels, title=title, cfg=self.config)

    def add_markdown(self, markdown: str) -> None:
        """渲染一段 Markdown 内容（复用既有 Markdown 内核）。"""
        from .docx_markdown_parser import parse_markdown_to_docx

        parse_markdown_to_docx(
            self.document,
            markdown,
            tmpl=None if self._preserve_base else self.config,
        )

    def add_html(self, html: str) -> None:
        """渲染一段权威 HTML（复用既有 Tiptap AST 内核）。"""
        from .docx_html_parser import parse_html_to_docx

        parse_html_to_docx(
            self.document,
            html,
            tmpl=None if self._preserve_base else self.config,
            doc_genre=None if self._preserve_base else self.genre.value,
            delivery_spec=None if self._preserve_base else {"doc_genre": self.genre.value},
        )

    def add_image(self, image_bytes: bytes, caption: str = "") -> bool:
        """插入自适应缩放图片与图注。"""
        from .docx_table_styler import insert_evidence_image_preview

        return insert_evidence_image_preview(
            self.document, image_bytes, caption=caption, user_settings=self.config.to_dict()
        )

    # ─── 保存 ───────────────────────────────────────────────────
    def save(self, output_path: Path | str, *, metadata: dict[str, Any] | None = None) -> Path:
        """落盘为唯一 `.docx` 成品（附件分页、落款保护与可选版式元数据一并写入）。"""
        path = Path(output_path)
        path.parent.mkdir(parents=True, exist_ok=True)

        apply_attachment_page_breaks(self.document)
        apply_signature_keep_with_next(self.document)
        self.document.save(path)

        if metadata:
            from .docx_metadata import write_docx_metadata

            write_docx_metadata(path, metadata, settings_snapshot=self.config.to_dict())
        return path


__all__ = ["DEFAULT_SETTINGS_PATH", "BaseDocxSource", "LegalDocxBuilder"]
