"""
docx_kit.docx_font_sanitizer — Word 底层字体净化（主题字体/遗留字体收口）

职责：从 `docx_styles` 拆离的 `apply_rfonts_element` 与 `sanitize_docx_fonts`，
清除主题字体回退、日文与过时字体，统一为单一主字体；`docx_styles` 继续重导出同名符号。
"""
import logging
import re
from typing import Any

from docx.oxml import parse_xml
from docx.oxml.ns import qn, nsdecls

try:
    from configs import logger
except ImportError:
    logger = logging.getLogger("docx_kit.font_sanitizer")

from .template_config import ALLOWED_FONTS, DOCUMENT_TEMPLATE_CONFIG


_THEME_RFONT_ATTRS = ("w:asciiTheme", "w:eastAsiaTheme", "w:hAnsiTheme", "w:cstheme")
_LEGACY_BAD_FONTS = (
    "ゴシック",
    "明朝",
    "Gothic",
    "Mincho",
    "Calibri",
    "Cambria",
    "Courier",
    "Courier New",
    "Symbol",
    "Wingdings",
    "Times New Roman",
    "Arial",
)


def apply_rfonts_element(
    r_fonts: Any,
    font_name: str,
    *,
    set_hint: bool = True,
    latin_font: str = "",
) -> None:
    """将 <w:rFonts> 字体属性写入目标字体，并清除主题回退属性。

    `latin_font` 非空时启用双字体：东亚文字用 `font_name`，西文字符用 `latin_font`
    （未显式启用时四类脚本统一为 `font_name`，保持 #545 单字体基线）。
    """
    for attr in _THEME_RFONT_ATTRS:
        r_fonts.attrib.pop(qn(attr), None)
    latin = (latin_font or "").strip()
    r_fonts.set(qn("w:eastAsia"), font_name)
    r_fonts.set(qn("w:ascii"), latin or font_name)
    r_fonts.set(qn("w:hAnsi"), latin or font_name)
    r_fonts.set(qn("w:cs"), latin or font_name)
    if set_hint:
        r_fonts.set(qn("w:hint"), "eastAsia")


def sanitize_docx_fonts(
    doc: Any,
    primary_font: str = DOCUMENT_TEMPLATE_CONFIG.font_family,
    latin_font: str = "",
) -> None:
    """净化 Word 文档底层字体定义，清除主题字体回退与日文/过时字体，统一为单一主字体。

    `latin_font` 非空时，该西文字体获得白名单豁免（不参与收口），用于「中文主字体 +
    西文字体」双字体场景；为空时行为与历史版本完全一致。
    """
    if not hasattr(doc, "part"):
        return

    resolved_primary = (primary_font or DOCUMENT_TEMPLATE_CONFIG.font_family).strip() or DOCUMENT_TEMPLATE_CONFIG.font_family
    resolved_latin = (latin_font or "").strip()
    if resolved_latin and resolved_latin not in ALLOWED_FONTS:
        resolved_latin = ""

    # 1. 修复 styles.xml 的 docDefaults 与所有样式 <w:rFonts>
    try:
        styles_el = getattr(doc.styles, "element", None)
        if styles_el is not None:
            # 1.1 docDefaults/rPrDefault/rPr -> 写入统一默认字体与 zh-CN 东亚语言标识
            doc_defaults = styles_el.find(qn("w:docDefaults"))
            if doc_defaults is not None:
                rpr_default = doc_defaults.find(qn("w:rPrDefault"))
                if rpr_default is None:
                    rpr_default = parse_xml(f'<w:rPrDefault {nsdecls("w")}><w:rPr/></w:rPrDefault>')
                    doc_defaults.insert(0, rpr_default)
                rpr = rpr_default.find(qn("w:rPr"))
                if rpr is None:
                    rpr = parse_xml(f'<w:rPr {nsdecls("w")}/>')
                    rpr_default.append(rpr)
                r_fonts = rpr.find(qn("w:rFonts"))
                if r_fonts is None:
                    r_fonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
                    rpr.insert(0, r_fonts)
                apply_rfonts_element(r_fonts, resolved_primary, latin_font=resolved_latin)
                lang = rpr.find(qn("w:lang"))
                if lang is not None:
                    lang.set(qn("w:eastAsia"), "zh-CN")

            # 1.2 全量扫描 styles.xml 中的 <w:rFonts>：
            #     若样式已显式声明合法自定义字体（如用户单独设置的 heading_font_family）则保留并同步四脚本；
            #     其余含主题属性、日文、Calibri/Cambria/Courier/Times/Arial 等一律收口到 resolved_primary
            for r_fonts in styles_el.iter(qn("w:rFonts")):
                ea_val = (r_fonts.get(qn("w:eastAsia")) or "").strip()
                ascii_val = (r_fonts.get(qn("w:ascii")) or "").strip()
                explicit_font = ea_val or ascii_val
                is_bad = any(
                    bad in val
                    for val in r_fonts.attrib.values()
                    if isinstance(val, str)
                    for bad in _LEGACY_BAD_FONTS
                    if not (resolved_latin and bad == resolved_latin)
                )
                if explicit_font and explicit_font in ALLOWED_FONTS and not is_bad:
                    if resolved_latin:
                        east_asian = ea_val if ea_val in ALLOWED_FONTS else resolved_primary
                        apply_rfonts_element(r_fonts, east_asian, latin_font=resolved_latin)
                    else:
                        apply_rfonts_element(r_fonts, explicit_font)
                else:
                    apply_rfonts_element(r_fonts, resolved_primary, latin_font=resolved_latin)
    except Exception as e:
        logger.debug(f"[DocxStyles] 清理 styles 字体引用跳过: {e}")

    # 2. 修复底层 OPC Parts
    try:
        for _, part in doc.part.related_parts.items():
            partname = getattr(part, "partname", "")

            # 2.1 清理 fontTable.xml (保留原始 OpenXML 命名空间体系，严禁使用 ElementTree 破坏命名空间声明与根节点)
            if "fontTable" in partname and hasattr(part, "_blob"):
                try:
                    content = part._blob.decode("utf-8")
                    # 移除日文字体、古旧 Courier 以及默认 Office 主题残留字体，防止导出后产生多字体混杂
                    pattern = (
                        r'<w:font\s+[^>]*w:name="([^"]*(?:ゴシック|明朝|Gothic|Mincho|Courier|Calibri|Cambria|Symbol)[^"]*)"[^>]*>'
                        r'.*?</w:font>\s*'
                    )
                    cleaned = re.sub(pattern, "", content, flags=re.DOTALL)
                    # 确保 resolved_primary 在 fontTable 中
                    if resolved_primary and f'w:name="{resolved_primary}"' not in cleaned:
                        new_font_xml = (
                            f'  <w:font w:name="{resolved_primary}">\n'
                            f'    <w:charset w:val="86"/>\n'
                            f'    <w:pitch w:val="variable"/>\n'
                            f'  </w:font>\n</w:fonts>'
                        )
                        cleaned = re.sub(r"</w:fonts>", new_font_xml, cleaned)
                    if cleaned != content:
                        part._blob = cleaned.encode("utf-8")
                except Exception as e:
                    logger.debug(f"[DocxStyles] 清理 fontTable 异常: {e}")

            # 2.2 清理 theme1.xml (将 majorFont / minorFont 的 latin/ea/Hans 统一指向 resolved_primary)
            elif "theme" in partname and hasattr(part, "_blob"):
                try:
                    content = part._blob.decode("utf-8")
                    updated = content
                    for bad in ("ＭＳ ゴシック", "ＭＳ 明朝", "Calibri", "Cambria"):
                        updated = updated.replace(bad, resolved_primary)
                    updated = re.sub(
                        r'(<a:font\s+script="Hans"\s+typeface=")[^"]*(")',
                        rf'\g<1>{resolved_primary}\g<2>',
                        updated,
                    )
                    updated = re.sub(
                        r'(<a:(?:ea|cs)\s+typeface=")[^"]*(")',
                        rf'\g<1>{resolved_primary}\g<2>',
                        updated,
                    )
                    if updated != content:
                        part._blob = updated.encode("utf-8")
                except Exception as e:
                    logger.debug(f"[DocxStyles] 清理 theme 字体异常: {e}")

            # 2.3 清理 stylesWithEffects.xml
            elif "stylesWithEffects" in partname and hasattr(part, "_blob"):
                try:
                    content = part._blob.decode("utf-8")
                    updated = content
                    for bad in ("Courier", "Calibri", "Cambria"):
                        updated = re.sub(
                            rf'(w:(?:ascii|hAnsi|eastAsia|cs)=)"{re.escape(bad)}"',
                            rf'\g<1>"{resolved_primary}"',
                            updated,
                        )
                    updated = re.sub(r'\s+w:(?:asciiTheme|eastAsiaTheme|hAnsiTheme|cstheme)="[^"]*"', "", updated)
                    if updated != content:
                        part._blob = updated.encode("utf-8")
                except Exception as e:
                    logger.debug(f"[DocxStyles] 清理 stylesWithEffects 异常: {e}")

            # 2.4 清理 numbering.xml（将 Symbol 项目符号字体及 rFonts 统一为 resolved_primary）
            elif "numbering" in partname and hasattr(part, "element"):
                try:
                    num_el = part.element
                    for lvl in num_el.iter(qn("w:lvl")):
                        num_fmt = lvl.find(qn("w:numFmt"))
                        lvl_text = lvl.find(qn("w:lvlText"))
                        if (
                            num_fmt is not None
                            and num_fmt.get(qn("w:val")) == "bullet"
                            and lvl_text is not None
                        ):
                            val = lvl_text.get(qn("w:val")) or ""
                            if any(0xF000 <= ord(ch) <= 0xF8FF for ch in val):
                                lvl_text.set(qn("w:val"), "•")
                    for r_fonts in num_el.iter(qn("w:rFonts")):
                        apply_rfonts_element(r_fonts, resolved_primary, latin_font=resolved_latin)
                except Exception as e:
                    logger.debug(f"[DocxStyles] 清理 numbering 字体异常: {e}")
    except Exception as e:
        logger.debug(f"[DocxStyles] 净化 Word 字体底层 OPC Parts 异常: {e}")
