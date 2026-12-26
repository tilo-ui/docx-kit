"""
docx_kit.docx_styles — Word 文档全局样式、页面设置与字体排版构建器

职责：封装 Word 全局字体与标题样式、页边距及基础排版元素；
页眉/页脚/水印装配已拆至 `docx_header_footer`，底层字体净化已拆至 `docx_font_sanitizer`，
本模块继续重导出同名符号，历史导入路径保持兼容。
"""
import logging
from dataclasses import replace
from typing import Any

from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

try:
    from configs import logger
except ImportError:
    logger = logging.getLogger("docx_kit.styles")
from .template_config import (
    ALLOWED_FONTS,
    DOCUMENT_TEMPLATE_CONFIG,
    DocumentTemplateConfig,
    get_document_template_instance,
    get_judicial_document_template,
)
from .docx_font_sanitizer import (  # 重导出，保持历史导入路径兼容
    apply_rfonts_element as apply_rfonts_element,
    sanitize_docx_fonts as sanitize_docx_fonts,
)
from .docx_header_footer import (  # 重导出，保持历史导入路径兼容
    setup_footer as setup_footer,
    setup_footer_with_watermark as setup_footer_with_watermark,
    setup_header as setup_header,
    setup_judicial_footer as setup_judicial_footer,
    setup_judicial_header as setup_judicial_header,
)


def _extract_document(owner: Any) -> Any | None:
    """从 Document / Paragraph / Run / Cell 中安全提取顶层 Document 对象。"""
    if owner is None:
        return None
    if hasattr(owner, "styles") and hasattr(owner, "sections"):
        return owner
    part = getattr(owner, "part", None)
    if part is not None:
        doc = getattr(part, "document", None)
        if doc is not None and hasattr(doc, "styles"):
            return doc
        pkg_part = getattr(part, "package", None)
        main_part = getattr(pkg_part, "main_document_part", None) if pkg_part is not None else None
        doc = getattr(main_part, "document", None) if main_part is not None else None
        if doc is not None and hasattr(doc, "styles"):
            return doc
    parent = getattr(owner, "_parent", None)
    seen: set[int] = set()
    while parent is not None and id(parent) not in seen:
        seen.add(id(parent))
        if hasattr(parent, "styles") and hasattr(parent, "sections"):
            return parent
        parent_part = getattr(parent, "part", None)
        if parent_part is not None and hasattr(parent_part, "document"):
            doc = getattr(parent_part, "document", None)
            if doc is not None and hasattr(doc, "styles"):
                return doc
        parent = getattr(parent, "_parent", None)
    return None


def resolve_effective_template(
    owner: Any = None,
    tmpl: DocumentTemplateConfig | dict[str, Any] | None = None,
    *,
    judicial: bool = False,
) -> DocumentTemplateConfig:
    """解析有效模板配置；当调用方未传 tmpl 时，自动继承 doc Normal 样式已配置字体/字号/行距。"""
    if tmpl is not None:
        return (
            get_judicial_document_template(tmpl)
            if judicial
            else get_document_template_instance(tmpl)
        )

    base = (
        get_judicial_document_template(None)
        if judicial
        else DOCUMENT_TEMPLATE_CONFIG
    )
    doc = _extract_document(owner)
    if doc is None:
        return base

    updates: dict[str, Any] = {}
    try:
        normal_style = doc.styles["Normal"]
        font_name = getattr(getattr(normal_style, "font", None), "name", None)
        if isinstance(font_name, str) and font_name.strip() in ALLOWED_FONTS:
            updates["font_family"] = font_name.strip()
        font_size = getattr(getattr(normal_style, "font", None), "size", None)
        if font_size is not None and hasattr(font_size, "pt"):
            pt_val = round(float(font_size.pt), 1)
            if 9.0 <= pt_val <= 22.0:
                updates["body_font_size_pt"] = pt_val
                updates["body_font_size_px"] = round(pt_val * 4 / 3, 2)
        line_sp = getattr(getattr(normal_style, "paragraph_format", None), "line_spacing", None)
        if isinstance(line_sp, (int, float)) and 1.0 <= float(line_sp) <= 2.5:
            updates["line_spacing"] = round(float(line_sp), 2)
    except Exception as e:
        logger.debug(f"[docx_kit] 探测文档模板 Normal 样式属性失败，回退默认配置: {e}")

    return replace(base, **updates) if updates else base


def _apply_style_font(
    doc: Any,
    style_name: str,
    font_name: str,
    *,
    size_pt: float | None = None,
    bold: bool | None = None,
    color_rgb: RGBColor | None = None,
    line_spacing: float | None = None,
    latin_font: str = "",
    widow_control: bool | None = None,
    keep_with_next: bool | None = None,
) -> None:
    """为指定内置/派生样式统一写入字体、rFonts 与分页保护属性（忽略不存在的样式名）。"""
    try:
        st = doc.styles[style_name]
    except Exception:
        return
    try:
        st.font.name = font_name
        if size_pt is not None:
            st.font.size = Pt(size_pt)
        if bold is not None:
            st.font.bold = bold
        if color_rgb is not None:
            st.font.color.rgb = color_rgb
        if line_spacing is not None:
            st.paragraph_format.line_spacing = line_spacing
        if widow_control is not None:
            st.paragraph_format.widow_control = widow_control
        if keep_with_next is not None:
            st.paragraph_format.keep_with_next = keep_with_next
        r_pr = st.element.get_or_add_rPr()
        r_fonts = r_pr.get_or_add_rFonts()
        apply_rfonts_element(r_fonts, font_name, latin_font=latin_font)
    except Exception as e:
        logger.debug(f"[DocxStyles] 设置样式 {style_name} 字体跳过: {e}")


def _strip_style_bottom_border(doc: Any, style_name: str) -> None:
    """移除样式段落底边框（Word 内置 `Title` 默认带下边框线，需显式清除）。"""
    try:
        style = doc.styles[style_name]
    except Exception:
        return
    try:
        p_pr = style.element.get_or_add_pPr()
        p_bdr = p_pr.find(qn("w:pBdr"))
        if p_bdr is not None:
            p_pr.remove(p_bdr)
    except Exception as e:
        logger.debug(f"[DocxStyles] 清理样式 {style_name} 底边框跳过: {e}")


def _apply_common_derived_styles(
    doc: Any, font_name: str, body_size_pt: float, latin_font: str = ""
) -> None:
    """统一同步列表、表格网格、页眉页脚等衍生内建样式字体，消除样式继承回退。"""
    for style_name in (
        "List Bullet",
        "List Number",
        "List Paragraph",
        "Table Grid",
        "Body Text",
        "Quote",
    ):
        _apply_style_font(doc, style_name, font_name, size_pt=body_size_pt, latin_font=latin_font)
    for hf_style in ("Header", "Footer"):
        _apply_style_font(doc, hf_style, font_name, size_pt=9.0, latin_font=latin_font)


def setup_styles(doc: Any, tmpl: DocumentTemplateConfig | dict | None = None) -> None:
    """配置 Word 文档的全局字体样式与标题样式。

    标题样式统一为纯黑、无底边框，并启用 `widow_control` / `keep_with_next` 防止孤行与标题落页尾。

    Args:
        doc (Document): python-docx 的 Document 对象实例。
        tmpl: 文档模板配置对象或用户偏好字典。
    """
    cfg = get_document_template_instance(tmpl)
    title_font = cfg.heading_font_family or cfg.font_family
    latin = cfg.latin_font_family
    professional = bool(cfg.genre_preset)
    heading_color = RGBColor(0, 0, 0) if professional else RGBColor(44, 62, 80)

    _apply_style_font(
        doc,
        "Normal",
        cfg.font_family,
        size_pt=cfg.body_font_size_pt,
        line_spacing=cfg.line_spacing,
        latin_font=latin,
        widow_control=True if professional else None,
    )

    _h_sizes = {
        1: cfg.h1_font_size_pt,
        2: cfg.h2_font_size_pt,
        3: cfg.h3_font_size_pt,
        4: cfg.body_font_size_pt,
    }
    for i in range(1, 5):
        h_font = title_font if i == 1 else cfg.font_family
        _apply_style_font(
            doc,
            f"Heading {i}",
            h_font,
            size_pt=_h_sizes.get(i, cfg.body_font_size_pt),
            color_rgb=heading_color,
            latin_font=latin,
            keep_with_next=True if professional else None,
        )

    _apply_style_font(
        doc,
        "Title",
        title_font,
        size_pt=cfg.h1_font_size_pt,
        color_rgb=heading_color,
        latin_font=latin,
        keep_with_next=True if professional else None,
    )
    if professional:
        _strip_style_bottom_border(doc, "Title")
    _apply_common_derived_styles(doc, cfg.font_family, cfg.body_font_size_pt, latin)

    # 净化文档字体定义，消除主题回退、日文与过时字体
    sanitize_docx_fonts(doc, primary_font=cfg.font_family, latin_font=latin)


def setup_judicial_styles(doc: Any, tmpl: DocumentTemplateConfig | dict | None = None) -> None:
    """配置统一排版标准的诉讼文书全局样式（#545：全篇统一字体，默认宋体二号标题/四号正文 1.5 倍行距）。"""
    cfg = get_judicial_document_template(tmpl)

    # 1. 页面版心与边距设置 (默认上下 2.54cm，左右 3.18cm，用户自定义优先)
    section = doc.sections[0]
    try:
        section.top_margin = Mm(cfg.margin_top_mm)
        section.bottom_margin = Mm(cfg.margin_bottom_mm)
        section.left_margin = Mm(cfg.margin_left_mm)
        section.right_margin = Mm(cfg.margin_right_mm)
    except Exception as e:
        logger.debug(f"[DocxStyles] 设置司法公文版心边距失败: {e}")

    # 2. Normal 样式 (统一正文字体、字号与行距，纯黑，禁孤行)
    professional = bool(cfg.genre_preset)
    _apply_style_font(
        doc,
        "Normal",
        cfg.font_family,
        size_pt=cfg.body_font_size_pt,
        color_rgb=RGBColor(0, 0, 0),
        line_spacing=cfg.line_spacing,
        latin_font=cfg.latin_font_family,
        widow_control=True if professional else None,
    )

    # 3. 主标题与层级标题样式（全篇统一跟随主字体或用户显式 heading_font_family，通过字号与加粗区分层级）
    title_font = cfg.heading_font_family or cfg.font_family
    _apply_style_font(
        doc,
        "Title",
        title_font,
        size_pt=cfg.h1_font_size_pt,
        bold=True,
        color_rgb=RGBColor(0, 0, 0),
        latin_font=cfg.latin_font_family,
        keep_with_next=True if professional else None,
    )
    if professional:
        _strip_style_bottom_border(doc, "Title")
    for level, size_pt in (
        (1, cfg.h1_font_size_pt),
        (2, cfg.h2_font_size_pt),
        (3, cfg.h3_font_size_pt),
        (4, cfg.body_font_size_pt),
    ):
        h_font = title_font if level == 1 else cfg.font_family
        _apply_style_font(
            doc,
            f"Heading {level}",
            h_font,
            size_pt=size_pt,
            bold=True,
            color_rgb=RGBColor(0, 0, 0),
            latin_font=cfg.latin_font_family,
            keep_with_next=True if professional else None,
        )

    _apply_common_derived_styles(doc, cfg.font_family, cfg.body_font_size_pt, cfg.latin_font_family)

    # 净化文档底层字体定义
    sanitize_docx_fonts(doc, primary_font=cfg.font_family, latin_font=cfg.latin_font_family)


def add_blockquote(
    doc: Any,
    text: Any,
    tmpl: DocumentTemplateConfig | dict | None = None,
) -> None:
    """向 Word 文档中添加引用块样式段落。"""
    cfg = resolve_effective_template(doc, tmpl)
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Pt(18)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(12)
    p.paragraph_format.line_spacing = cfg.line_spacing
    run = p.add_run(text)
    run.font.size = Pt(cfg.body_font_size_pt)
    run.font.color.rgb = RGBColor(100, 100, 100)
    run.italic = True
    set_font_run(run, cfg)


def add_hr(doc: Any, tmpl: DocumentTemplateConfig | dict | None = None) -> None:
    """向 Word 文档中添加分割线。"""
    cfg = resolve_effective_template(doc, tmpl)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run("______________________________________________________________________")
    run.font.size = Pt(cfg.body_font_size_pt)
    run.font.color.rgb = RGBColor(220, 220, 220)
    set_font_run(run, cfg)


def set_font(paragraph: Any, tmpl: DocumentTemplateConfig | dict | None = None) -> None:
    """将段落内所有 Run 的字体统一设置为指定字体。"""
    cfg = resolve_effective_template(paragraph, tmpl)
    for run in paragraph.runs:
        set_font_run(run, cfg)


def set_font_run(run: Any, tmpl: DocumentTemplateConfig | dict | None = None) -> None:
    """设置单个 Run 的字体为指定字体，并写入脚本 oxml 属性（清除主题字体回退）。

    `cfg.latin_font_family` 非空时启用双字体（eastAsia 中文 + ascii/hAnsi 西文）。
    """
    cfg = resolve_effective_template(run, tmpl)
    run.font.name = cfg.latin_font_family or cfg.font_family
    r_pr = run.element.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    apply_rfonts_element(r_fonts, cfg.font_family, latin_font=cfg.latin_font_family)
