"""
docx_kit.docx_header_footer — Word 页眉、页脚与防伪水印装配

职责：从 `docx_styles` 拆离的页眉/页脚/Logo/水印 XML 装配逻辑，保持原函数签名与行为不变；
`docx_styles` 继续重导出同名符号，历史调用方无需改动。
"""
import html
import logging
import os
from dataclasses import asdict, replace
from typing import Any

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt

try:
    from configs import logger, settings
except ImportError:
    logger = logging.getLogger("docx_kit.header_footer")
    settings = None

from .template_config import (
    DocumentTemplateConfig,
    get_document_template_instance,
    get_judicial_document_template,
)


def _set_header_footer_text(
    paragraph: Any,
    text: str,
    cfg: DocumentTemplateConfig,
    alignment: WD_ALIGN_PARAGRAPH,
) -> None:
    """统一写入页眉/页脚文本并绑定显式 <w:rFonts>，防止继承空白主题字体。"""
    from .docx_styles import set_font_run

    paragraph.alignment = alignment
    paragraph.clear()
    if text:
        run = paragraph.add_run(text)
        run.font.size = Pt(9)
        set_font_run(run, cfg)


def setup_judicial_header(doc: Any, tmpl: DocumentTemplateConfig | dict | None = None) -> None:
    """配置司法公文页眉与红头/Logo。

    若用户配置了自定义红头/Logo，优先在页眉渲染；
    若用户未配置商业页眉/水印，则保持司法公文干净整洁（不插入系统默认商业水印与标题）。
    """
    cfg = get_judicial_document_template(tmpl)
    section = doc.sections[0]

    # 用户显式自定义了页眉或 Logo 时优先执行装配
    raw_user_dict = tmpl if isinstance(tmpl, dict) else (asdict(tmpl) if isinstance(tmpl, DocumentTemplateConfig) else {})
    has_custom_header = bool(raw_user_dict.get("header_right") or raw_user_dict.get("headerRight"))
    has_custom_logo = bool(cfg.logo_url)
    custom_watermark = (
        raw_user_dict.get("watermark_word_text")
        or raw_user_dict.get("watermarkWordText")
        or raw_user_dict.get("watermark_text")
        or raw_user_dict.get("watermarkText")
    )
    has_custom_watermark = bool(custom_watermark and str(custom_watermark).strip())
    if has_custom_watermark:
        cfg = replace(cfg, watermark_word_text=str(custom_watermark).strip())
    else:
        cfg = replace(cfg, watermark_word_text="")

    if has_custom_header or has_custom_logo or has_custom_watermark:
        setup_header(doc, cfg)
    else:
        # 默认司法公文：不带商业水印与页眉，保持公文整洁
        header = section.header
        p = header.paragraphs[0]
        try:
            p.style = doc.styles["Header"]
        except Exception as e:
            logger.debug(f"[docx_kit] 应用 Header 样式失败，降级使用默认样式: {e}")
        _set_header_footer_text(p, "", cfg, WD_ALIGN_PARAGRAPH.RIGHT)


_PAGINATION_TRIGGER_KEYS: tuple[str, ...] = (
    "page_number_format",
    "pageNumberFormat",
    "show_page_number_on_first_page",
    "showPageNumberOnFirstPage",
    "genre_preset",
    "genrePreset",
)


def _footer_has_page_field(footer: Any) -> bool:
    for node in footer._element.iter(qn("w:instrText")):
        text = node.text or ""
        if "PAGE" in text and "NUMPAGES" not in text:
            return True
    return False


def _should_apply_pagination(
    cfg: DocumentTemplateConfig,
    raw_tmpl: Any,
    *,
    include_page_numbers: bool | None = None,
) -> bool:
    if include_page_numbers is not None:
        return bool(include_page_numbers)
    if cfg.genre_preset:
        return True
    if not bool(cfg.show_page_number_on_first_page):
        return True
    if cfg.page_number_format != "chinese_full":
        return True
    if isinstance(raw_tmpl, dict) and any(k in raw_tmpl for k in _PAGINATION_TRIGGER_KEYS):
        return True
    return False


def _apply_footer_pagination(
    doc: Any,
    cfg: DocumentTemplateConfig,
    raw_tmpl: Any,
    *,
    include_page_numbers: bool | None = None,
) -> None:
    if not _should_apply_pagination(cfg, raw_tmpl, include_page_numbers=include_page_numbers):
        return

    from .docx_pagination import apply_different_first_page, inject_page_number_fields

    section = doc.sections[0]
    footer = section.footer
    if not _footer_has_page_field(footer):
        if footer.paragraphs and (footer.paragraphs[0].text or "").strip():
            page_p = footer.add_paragraph()
            try:
                page_p.style = doc.styles["Footer"]
            except Exception as e:
                logger.debug(f"[docx_kit] 应用页码 Footer 样式失败，降级使用默认样式: {e}")
        else:
            page_p = footer.paragraphs[0]
        inject_page_number_fields(page_p, cfg)

    apply_different_first_page(doc, raw_tmpl if raw_tmpl is not None else cfg)


def setup_judicial_footer(
    doc: Any,
    tmpl: DocumentTemplateConfig | dict | None = None,
    *,
    include_page_numbers: bool | None = None,
) -> None:
    """配置司法公文页脚：仅保留原生页码，不渲染任何自定义页脚文案。

    起诉状、答辩状、上诉状等诉讼文书提交法院时，页脚只允许出现页码；
    用户配置的页脚文案属于内部报告场景，不得进入司法文书。
    当显式启用文种预设或页码选项时自动注入原生页码域与首页不同设置。
    """
    cfg = get_judicial_document_template(tmpl)

    section = doc.sections[0]
    footer = section.footer
    p = footer.paragraphs[0]
    try:
        p.style = doc.styles["Footer"]
    except Exception as e:
        logger.debug(f"[docx_kit] 应用 Footer 样式失败，降级使用默认样式: {e}")
    _set_header_footer_text(p, "", cfg, WD_ALIGN_PARAGRAPH.CENTER)
    _apply_footer_pagination(doc, cfg, tmpl, include_page_numbers=include_page_numbers)


def setup_header(
    doc: Any,
    tmpl: DocumentTemplateConfig | dict | None = None,
    *,
    apply_page_layout: bool = True,
) -> None:
    """配置 Word 文档的页眉与防伪水印。

    Args:
        doc (Document): python-docx 的 Document 对象实例。
        tmpl: 文档模板配置对象或用户偏好字典。
        apply_page_layout: 是否同时覆盖页面边距。底稿模式应传 False，保留底稿页面设置。
    """
    cfg = get_document_template_instance(tmpl)

    section = doc.sections[0]
    if apply_page_layout:
        # 与前端 A4Page 页边距保持一致（mm）
        try:
            section.top_margin = Mm(cfg.margin_top_mm)
            section.bottom_margin = Mm(cfg.margin_bottom_mm)
            section.left_margin = Mm(cfg.margin_left_mm)
            section.right_margin = Mm(cfg.margin_right_mm)
        except Exception as e:
            logger.debug(f"[docx_kit] 探测文档模板 Normal 样式属性失败，回退默认配置: {e}")

    header = section.header
    p = header.paragraphs[0]
    try:
        p.style = doc.styles["Header"]
    except KeyError:
        logger.debug("[docx_kit] 底稿缺少 Header 样式，页眉沿用默认段落样式")

    # 律所 Logo 与页眉文字排版
    local_logo_path = None
    if cfg.logo_url:
        try:
            if cfg.logo_url.startswith("/data/uploads/"):
                sub_path = cfg.logo_url[len("/data/uploads/"):]
                uploads_dir = getattr(settings, "UPLOADS_DIR", os.environ.get("UPLOADS_DIR", "/data/uploads")) if settings else os.environ.get("UPLOADS_DIR", "/data/uploads")
                cand = os.path.join(uploads_dir, sub_path)
                if os.path.isfile(cand):
                    local_logo_path = cand
            elif os.path.isfile(cfg.logo_url):
                local_logo_path = cfg.logo_url
        except Exception:
            pass

    if local_logo_path:
        try:
            p.text = ""
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            run_logo = p.add_run()
            run_logo.add_picture(local_logo_path, height=Pt(18))
            if cfg.header_right:
                # 利用制表符将右侧页眉文字推到右侧制表位
                from .docx_styles import set_font_run

                run_text = p.add_run(f"\t\t{cfg.header_right}")
                run_text.font.size = Pt(9)
                set_font_run(run_text, cfg)
        except Exception as e:
            logger.debug(f"[DocxStyles] 注入页眉 Logo 失败，降级纯文字: {e}")
            _set_header_footer_text(p, cfg.header_right or "", cfg, WD_ALIGN_PARAGRAPH.RIGHT)
    else:
        _set_header_footer_text(p, cfg.header_right or "", cfg, WD_ALIGN_PARAGRAPH.RIGHT)

    # 仅当 watermark_word_text 非空时，才注入防伪水印 XML 结构 (PowerPlusWaterMarkObject)
    if cfg.watermark_word_text:
        try:
            safe_watermark_text = html.escape(cfg.watermark_word_text, quote=True)
            _vml_ns = "urn:schemas-microsoft-com:vml"
            _office_ns = "urn:schemas-microsoft-com:office:office"
            _xmlns_attrs = (
                f'{nsdecls("w")} xmlns:v="{_vml_ns}" xmlns:o="{_office_ns}"'
            )
            watermark_xml = parse_xml(f"""
                <w:r {_xmlns_attrs}>
                    <w:rPr>
                        <w:noProof/>
                    </w:rPr>
                    <w:pict>
                        <v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e">
                            <v:formulas>
                                <v:f eqn="sum #0 0 10800"/>
                                <v:f eqn="prod #0 2 1"/>
                                <v:f eqn="sum 21600 0 @1"/>
                                <v:f eqn="sum 0 0 @2"/>
                                <v:f eqn="sum 21600 0 @3"/>
                                <v:f eqn="if @0 @3 0"/>
                                <v:f eqn="if @0 21600 @1"/>
                                <v:f eqn="if @0 0 @2"/>
                                <v:f eqn="if @0 @4 21600"/>
                                <v:f eqn="mid @5 @6"/>
                                <v:f eqn="mid @8 @5"/>
                                <v:f eqn="mid @7 @8"/>
                                <v:f eqn="mid @6 @7"/>
                                <v:f eqn="sum @6 0 @5"/>
                            </v:formulas>
                            <v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/>
                            <v:textpath on="t" fitshape="t"/>
                            <v:handles>
                                <v:h position="#0,bottomRight" xrange="6629,14971"/>
                            </v:handles>
                            <o:lock v:ext="edit" text="t" shapetype="t"/>
                        </v:shapetype>
                        <v:shape id="PowerPlusWaterMarkObject" o:spid="_x0000_s1025" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;left:-20pt;top:180pt;width:520pt;height:110pt;rotation:315;z-index:-25000;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin;" fillcolor="#999999" stroked="f">
                            <v:fill opacity="{cfg.watermark_word_opacity}"/>
                            <v:textpath style="font-family:&quot;{cfg.font_family}&quot;;font-size:36pt;font-weight:bold;font-style:italic;" string="{safe_watermark_text}"/>
                        </v:shape>
                    </w:pict>
                </w:r>
            """)
            p._p.append(watermark_xml)
        except Exception as e:
            logger.error(f"[DocxStyles] 注入 Word 水印失败: {e}")


def setup_footer(doc: Any, tmpl: DocumentTemplateConfig | dict | None = None) -> None:
    """配置 Word 文档的默认页脚。

    Args:
        doc (Document): python-docx 的 Document 对象实例。
        tmpl: 文档模板配置对象或用户偏好字典。
    """
    cfg = get_document_template_instance(tmpl)
    section = doc.sections[0]
    footer = section.footer
    p = footer.paragraphs[0]
    try:
        p.style = doc.styles["Footer"]
    except KeyError:
        logger.debug("[docx_kit] 底稿缺少 Footer 样式，页脚沿用默认段落样式")
    _set_header_footer_text(p, cfg.footer_full or cfg.footer_left or "", cfg, WD_ALIGN_PARAGRAPH.CENTER)
    _apply_footer_pagination(doc, cfg, tmpl)


def setup_footer_with_watermark(
    doc: Any,
    report_type: str,
    tmpl: DocumentTemplateConfig | dict | None = None,
) -> None:
    """配置带报告类型与页脚标识的页脚。

    Args:
        doc (Document): python-docx 的 Document 对象实例。
        report_type (str): 报告类型名称（如 "初步案情纪要"）。
        tmpl: 文档模板配置对象或用户偏好字典。
    """
    cfg = get_document_template_instance(tmpl)
    section = doc.sections[0]
    footer = section.footer
    p = footer.paragraphs[0]
    prefix = cfg.footer_left or cfg.footer_full
    footer_text = f"{prefix} · {report_type}" if prefix else report_type
    p.style = doc.styles["Footer"]
    _set_header_footer_text(p, footer_text, cfg, WD_ALIGN_PARAGRAPH.CENTER)
    _apply_footer_pagination(doc, cfg, tmpl)


__all__ = [
    "setup_footer",
    "setup_footer_with_watermark",
    "setup_header",
    "setup_judicial_footer",
    "setup_judicial_header",
]
