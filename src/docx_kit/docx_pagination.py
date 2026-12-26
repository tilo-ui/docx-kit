"""
docx_kit.docx_pagination — 分页连续性与原生页码/目录域

职责：注入原生 `PAGE`/`NUMPAGES` 域、落实首页不同与首页页眉页脚协同、
按需写入原生 `TOC` 域与 `updateFields` 标记。

当前阶段（Phase 2）仅提供独立能力，尚未接入任何既有渲染路径；
接入时由解析器/管线显式调用，不改变未调用时的导出结果。
"""
import copy
import re
from typing import Any

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from .docx_styles import set_font_run
from .template_config import (
    ALLOWED_PAGE_NUMBER_FORMATS,
    DEFAULT_HEADER_RIGHT,
    DEFAULT_WATERMARK_WORD_TEXT,
    DOCUMENT_TEMPLATE_CONFIG,
    DocumentTemplateConfig,
    get_document_template_instance,
)

_PAGE_NUMBER_FONT_SIZE_PT = 9.0
_DEFAULT_PAGE_NUMBER_FORMAT = "chinese_full"
_DEFAULT_TOC_LEVELS = "1-2"
_TOC_LEVELS_PATTERN = re.compile(r"^[1-9]-[1-9]$")


def _resolve_cfg(cfg: Any) -> DocumentTemplateConfig:
    """把配置入参归一为 `DocumentTemplateConfig`（None/dict/实例三态兼容）。"""
    if isinstance(cfg, DocumentTemplateConfig):
        return cfg
    if isinstance(cfg, dict):
        return get_document_template_instance(cfg)
    return DOCUMENT_TEMPLATE_CONFIG


def _normalize_page_number_format(fmt: str | None, cfg: DocumentTemplateConfig) -> str:
    """页码格式白名单校验，非法值平滑回退默认格式。"""
    candidate = (fmt or cfg.page_number_format or "").strip()
    if candidate in ALLOWED_PAGE_NUMBER_FORMATS:
        return candidate
    if _DEFAULT_PAGE_NUMBER_FORMAT in ALLOWED_PAGE_NUMBER_FORMATS:
        return _DEFAULT_PAGE_NUMBER_FORMAT
    return ALLOWED_PAGE_NUMBER_FORMATS[0]


def _apply_run_font(run: Any, cfg: DocumentTemplateConfig) -> None:
    run.font.size = Pt(_PAGE_NUMBER_FONT_SIZE_PT)
    set_font_run(run, cfg)


def _append_text(paragraph: Any, text: str, cfg: DocumentTemplateConfig) -> Any:
    run = paragraph.add_run(text)
    _apply_run_font(run, cfg)
    return run


def _append_field_char(paragraph: Any, field_type: str, cfg: DocumentTemplateConfig) -> Any:
    run = paragraph.add_run()
    _apply_run_font(run, cfg)
    fld_char = OxmlElement("w:fldChar")
    fld_char.set(qn("w:fldCharType"), field_type)
    run._r.append(fld_char)
    return run


def _append_field_instruction(paragraph: Any, instruction: str, cfg: DocumentTemplateConfig) -> Any:
    run = paragraph.add_run()
    _apply_run_font(run, cfg)
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = f" {instruction} "
    run._r.append(instr_text)
    return run


def _append_field(paragraph: Any, instruction: str, cfg: DocumentTemplateConfig, placeholder: str = "1") -> None:
    """写入一个完整 OOXML 域：begin + instrText + separate + 占位文本 + end。"""
    _append_field_char(paragraph, "begin", cfg)
    _append_field_instruction(paragraph, instruction, cfg)
    _append_field_char(paragraph, "separate", cfg)
    _append_text(paragraph, placeholder, cfg)
    _append_field_char(paragraph, "end", cfg)


def inject_page_number_fields(
    paragraph: Any,
    cfg: Any,
    *,
    page_number_format: str | None = None,
) -> None:
    """向目标段落注入原生 `PAGE`/`NUMPAGES` 页码域。

    Args:
        paragraph: 页脚（或页眉）中用于承载页码的段落，调用方负责提供独立段落。
        cfg: `DocumentTemplateConfig` / 用户配置字典 / None（回落默认配置）。
        page_number_format: 覆写页码格式，缺省取 `cfg.page_number_format`。

    支持格式：`chinese_full`（第 X 页 共 Y 页）、`simple_slash`（X / Y）、`number_only`（X）。
    域值由 Word/LibreOffice 打开或打印时刷新，无需导出阶段预计算。
    """
    resolved = _resolve_cfg(cfg)
    fmt = _normalize_page_number_format(page_number_format, resolved)

    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if fmt == "simple_slash":
        _append_field(paragraph, "PAGE", resolved)
        _append_text(paragraph, " / ", resolved)
        _append_field(paragraph, "NUMPAGES", resolved)
    elif fmt == "number_only":
        _append_field(paragraph, "PAGE", resolved)
    else:
        _append_text(paragraph, "第 ", resolved)
        _append_field(paragraph, "PAGE", resolved)
        _append_text(paragraph, " 页 共 ", resolved)
        _append_field(paragraph, "NUMPAGES", resolved)
        _append_text(paragraph, " 页", resolved)


def _clear_paragraphs(header_or_footer: Any) -> None:
    """移除页眉/页脚中的全部段落（保留表格等其他块级内容）。"""
    element = header_or_footer._element
    for child in list(element):
        if child.tag == qn("w:p"):
            element.remove(child)


def _ensure_paragraph(header_or_footer: Any) -> None:
    """保证部件至少含一个段落，避免生成空页眉/页脚部件。"""
    if not header_or_footer.paragraphs:
        header_or_footer.add_paragraph()


def _copy_paragraphs_into(src: Any, dst: Any) -> None:
    """把源页眉/页脚段落深拷贝到目标，用于首页页眉承接品牌内容。"""
    _clear_paragraphs(dst)
    for paragraph in src.paragraphs:
        dst._element.append(copy.deepcopy(paragraph._p))
    _ensure_paragraph(dst)


_BRAND_KEYS = (
    "header_right",
    "headerRight",
    "logo_url",
    "logoUrl",
    "watermark_word_text",
    "watermarkWordText",
    "watermark_text",
    "watermarkText",
)


def _has_brand_content(cfg: DocumentTemplateConfig, raw_cfg: Any) -> bool:
    """判断用户是否"显式"配置了需要保留到首页页眉的品牌内容（系统默认文案不算显式）。"""
    if isinstance(raw_cfg, dict):
        return any(bool(str(raw_cfg.get(key) or "").strip()) for key in _BRAND_KEYS)
    if isinstance(raw_cfg, DocumentTemplateConfig):
        return bool(
            raw_cfg.logo_url
            or raw_cfg.header_right.strip() != DEFAULT_HEADER_RIGHT
            or raw_cfg.watermark_word_text.strip() != DEFAULT_WATERMARK_WORD_TEXT
        )
    return bool(
        cfg.logo_url
        or cfg.header_right.strip() != DEFAULT_HEADER_RIGHT
        or cfg.watermark_word_text.strip() != DEFAULT_WATERMARK_WORD_TEXT
    )


def apply_different_first_page(doc: Any, cfg: Any) -> None:
    """按 `show_page_number_on_first_page` 落实首页不同与首页页眉页脚协同。

    仅作用于首节（封面/首屏）：
    - `show_page_number_on_first_page=False` 时开启 `different_first_page_header_footer`；
    - 首页页脚清空以隐藏首页页码；
    - 用户显式配置 Logo/水印/页眉文案时，将常规页眉内容同步至首页页眉，否则首页页眉留白。
    """
    resolved = _resolve_cfg(cfg)
    hide_on_first_page = not bool(resolved.show_page_number_on_first_page)
    section = doc.sections[0]
    section.different_first_page_header_footer = hide_on_first_page
    if not hide_on_first_page:
        return

    _clear_paragraphs(section.first_page_footer)
    _ensure_paragraph(section.first_page_footer)
    if _has_brand_content(resolved, cfg):
        _copy_paragraphs_into(section.header, section.first_page_header)
    else:
        _clear_paragraphs(section.first_page_header)
        _ensure_paragraph(section.first_page_header)


def insert_native_toc(
    doc: Any,
    *,
    levels: str = _DEFAULT_TOC_LEVELS,
    title: str = "目录",
    cfg: Any = None,
) -> None:
    """插入基于 Heading 的原生 Word `TOC` 域，并写入 `updateFields` 令打开时刷新。

    仅当调用方显式要求生成目录（如 `include_toc=True`）时使用，默认不生成。
    """
    resolved_cfg = _resolve_cfg(cfg)
    toc_levels = levels.strip() if isinstance(levels, str) else ""
    if not _TOC_LEVELS_PATTERN.match(toc_levels):
        toc_levels = _DEFAULT_TOC_LEVELS

    title_paragraph = doc.add_paragraph()
    title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_paragraph.paragraph_format.keep_with_next = True
    title_run = title_paragraph.add_run((title or "目录").strip() or "目录")
    title_run.bold = True
    title_run.font.size = Pt(12)
    set_font_run(title_run, resolved_cfg)

    placeholder = doc.add_paragraph()
    placeholder.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _append_field_char(placeholder, "begin", resolved_cfg)
    _append_field_instruction(placeholder, f'TOC \\o "{toc_levels}" \\h \\z \\u', resolved_cfg)
    _append_field_char(placeholder, "separate", resolved_cfg)
    _append_text(placeholder, "右键更新域以生成目录", resolved_cfg)
    _append_field_char(placeholder, "end", resolved_cfg)

    enable_update_fields(doc)


def enable_update_fields(doc: Any) -> None:
    """写入 `settings.xml` 的 `<w:updateFields w:val="true"/>`，令 Word 打开时刷新域缓存。"""
    settings_element = doc.settings.element
    existing = settings_element.find(qn("w:updateFields"))
    if existing is None:
        update_fields = OxmlElement("w:updateFields")
        update_fields.set(qn("w:val"), "true")
        settings_element.append(update_fields)
    else:
        existing.set(qn("w:val"), "true")


_ATTACHMENT_TITLE_PATTERN = re.compile(
    r"^附件\s*[一二三四五六七八九十0-9]+(?:\s*[：:、.．]|\s|$)"
)
_SIGNATURE_LINE_PATTERN = re.compile(
    r"^(?:具状人|起诉人|申请人|被申请人|上诉人|被上诉人|原告|被告|第三人|"
    r"委托代理人|代理人|法定代表人|负责人|签字|盖章|"
    r"二[〇零一二三四五六七八九]{3}年|[〇零一二三四五六七八九]{4}年)\s*[：:]?"
)


def apply_attachment_page_breaks(doc: Any) -> int:
    """让每个独立附件标题从新页开始（幂等，可重复调用）。

    Returns:
        命中的附件标题段落数量。
    """
    count = 0
    for paragraph in doc.paragraphs:
        text = (paragraph.text or "").strip()
        if not text or not _ATTACHMENT_TITLE_PATTERN.match(text):
            continue
        paragraph.paragraph_format.page_break_before = True
        count += 1
    return count


def apply_signature_keep_with_next(doc: Any) -> int:
    """为落款/签署区段落启用 `keep_with_next`，避免签署行与日期被分页拆开。

    Returns:
        被标记的段落数量。
    """
    count = 0
    for paragraph in doc.paragraphs:
        text = (paragraph.text or "").strip()
        if not text or not _SIGNATURE_LINE_PATTERN.match(text):
            continue
        paragraph.paragraph_format.keep_with_next = True
        count += 1
    return count


__all__ = [
    "apply_attachment_page_breaks",
    "apply_different_first_page",
    "apply_signature_keep_with_next",
    "enable_update_fields",
    "inject_page_number_fields",
    "insert_native_toc",
]
