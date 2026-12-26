"""docx_kit.docx_parse_helpers — Word Markdown 解析辅助函数、对齐标记与表格渲染器

职责：
  - 定义公文小标题、落款、时间及 HTML 对齐标签识别正则
  - 解析行级与块级 HTML 对齐（center/right/left/justify）
  - 应用段落对齐、首行缩进与公文特定字体注入
  - 渲染 Markdown 表格到 python-docx 表格，并集成智能列宽算法
"""

from __future__ import annotations

import logging
import re
from typing import Any

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt

from .docx_inline_parser import add_markdown_runs_to_paragraph
from .docx_styles import apply_rfonts_element, resolve_effective_template, set_font_run
from .template_config import DocumentTemplateConfig

logger = logging.getLogger(__name__)

# 法定文书段落大标题（诉讼请求/事实与理由等）：独立成行时统一加粗居中（与 @tilo-ui/content-kit/legal 保持同源）
LEGAL_SECTION_SUBHEADING_LABELS: tuple[str, ...] = (
    "诉讼请求",
    "答辩请求",
    "反诉请求",
    "仲裁请求",
    "上诉请求",
    "再审请求",
    "执行请求",
    "保全请求",
    "申请请求",
    "复议请求",
    "异议请求",
    "请求事项",
    "申请事项",
    "异议事项",
    "事实与理由",
    "事实和理由",
    "事实及理由",
    "事实与经过",
    "抗辩理由",
    "上诉理由",
    "再审理由",
    "异议理由",
    "申请理由",
    "复议理由",
    "执行依据与理由",
    "查明事实",
    "经审理查明",
    "本院认为",
    "仲裁庭意见",
)
_LEGAL_SECTION_LABELS_PATTERN = (
    "(?:" + "|".join(re.escape(label) for label in LEGAL_SECTION_SUBHEADING_LABELS) + r"|理(?:\s|\u3000)*由)"
)
LEGAL_SECTION_SUBHEADING_PATTERN = re.compile(
    rf"^(?:\*\*)?{_LEGAL_SECTION_LABELS_PATTERN}(?:\*\*)?\s*[：:]?\s*$"
)
_LEGAL_SECTION_CLEAN_RE = re.compile(rf"^{_LEGAL_SECTION_LABELS_PATTERN}\s*[：:]?$")
_LEGAL_SECTION_INLINE_TAG_RE = re.compile(r"</?(?:strong|b|em|i|u|span|p|div)\b[^>]*>", re.IGNORECASE)

# 行内文字颜色标注（配对的带 color 样式 span）：供段落清洗时保护、行内解析时上色
COLOR_SPAN_PATTERN = re.compile(
    r'<span\b[^>]*\bstyle\s*=\s*(["\'])[^"\']*\bcolor\s*:[^"\']*\1[^>]*>([\s\S]*?)</span>',
    re.IGNORECASE,
)

# 常用 CSS 命名色 → RGB 十六进制映射
_NAMED_COLOR_HEX = {
    "red": "FF0000",
    "crimson": "DC143C",
    "darkred": "8B0000",
    "orange": "FFA500",
    "orangered": "FF4500",
    "blue": "0000FF",
    "green": "008000",
    "purple": "800080",
    "gray": "808080",
    "grey": "808080",
    "black": "000000",
    "white": "FFFFFF",
    "yellow": "FFFF00",
    "brown": "A52A2A",
}

# CSS color 值声明（用于从 style 串提取颜色值）
_STYLE_COLOR_VALUE_PATTERN = re.compile(r"(?:^|[;\s])color\s*:\s*([^;\"']+)", re.IGNORECASE)


def parse_color_to_hex(color_value: str) -> str | None:
    """将 CSS 颜色值解析为 6 位大写 RGB 十六进制（供 Word Run 上色）。

    Args:
        color_value: CSS color 原始值（如 "red"、"#ff0000"、"rgb(255,0,0)"）。

    Returns:
        大写 6 位十六进制字符串（如 "FF0000"），无法识别时返回 None。
    """
    if not color_value:
        return None
    value = color_value.strip().strip("\"'").lower()
    if not value:
        return None

    if value.startswith("#"):
        hex_body = value[1:]
        if re.fullmatch(r"[0-9a-f]{3}", hex_body):
            return "".join(ch * 2 for ch in hex_body).upper()
        if re.fullmatch(r"[0-9a-f]{6}", hex_body):
            return hex_body.upper()
        return None

    m_rgb = re.fullmatch(
        r"rgba?\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})\s*(?:,\s*[\d.]+\s*)?\)", value
    )
    if m_rgb:
        r, g, b = (int(part) for part in m_rgb.groups())
        if max(r, g, b) <= 255:
            return f"{r:02X}{g:02X}{b:02X}"
        return None

    return _NAMED_COLOR_HEX.get(value)

# 司法文书文末送达/提请法院标志提示词（“此致”等）：作为进入文末具状人落款区的分界线
CLOSING_CUE_PATTERN = re.compile(
    r"^(?:此致|呈\s*[：:]|送\s*[：:]|(?:此致\s*)?(?:.*?(?:人民法院|仲裁委员会|人民检察院|法庭)))$"
)

# 司法公文落款专用特征（具状人/具状单位/起诉单位/申请单位等专用词，或带签署提示/下划线）
SIGNATURE_LINE_PATTERN = re.compile(
    r"^(?:具状人|具状单位|起诉单位|申请单位)\s*(?:[（(][^）)]*[）)])?\s*[：:]?"
    r"|^(?:原告|起诉人|反诉人|被反诉人|上诉人|被上诉人|申请人|被申请人|再审申请人|答辩人|代理人|诉讼代理人|委托代理人|法定代理人|指定代理人|申诉人|原告人|被告人|声明人|承诺人|陈述人|当事人|质证人|见证人|法定代表人|负责人)\s*[（(](?:签名|盖章|签名或盖章|签章|捺印|签字|公章)[）)]\s*[：:]?"
    r"|^(?:原告|起诉人|反诉人|被反诉人|上诉人|被上诉人|申请人|被申请人|再审申请人|答辩人|代理人|诉讼代理人|委托代理人|法定代理人|指定代理人|申诉人)\s*[：:]\s*_{2,}"
)

# 处于“此致”之后的通用主体与代表人落款行
POST_CUE_SIGNATURE_PATTERN = re.compile(
    r"^(?:原告|起诉人|反诉人|被反诉人|上诉人|被上诉人|申请人|被申请人|再审申请人|答辩人|代理人|诉讼代理人|委托代理人|法定代理人|指定代理人|申诉人|原告人|被告人|声明人|承诺人|陈述人|当事人|质证人|见证人|法定代表人|负责人)\s*[：:]"
)

# 司法文书成文日期行：2025年10月 / 2025年10月1日 / 二〇二五年十月 / 年    月    日 / ______年__月__日
DATE_LINE_PATTERN = re.compile(
    r"^(?:[0-9]{4}|[〇一二三四五六七八九零]{4}|_{2,})?\s*年\s*(?:[0-9]{1,2}|[一二三四五六七八九十]{1,2}|_{2,})?\s*月(?:\s*(?:[0-9]{1,2}|[一二三四五六七八九十]{1,3}|_{2,})?\s*日)?$"
)

# HTML 块级与行级对齐标记正则（支持 div/p/h1~h6/center，align 与 style="text-align: ..."）
_HTML_ALIGN_TAG_PATTERN = re.compile(
    r"""<(?:div|p|h[1-6])\b[^>]*(?:align\s*=\s*['"]?(center|right|left|justify)['"]?|style\s*=\s*['"][^'"]*text-align\s*:\s*(center|right|left|justify)[^'"]*['"])[^>]*>|<center\b[^>]*>""",
    re.IGNORECASE,
)
_HTML_CLOSING_TAG_PATTERN = re.compile(r"</(?:div|p|h[1-6]|center)>", re.IGNORECASE)


def _extract_alignment_from_line(
    raw_stripped_line: str,
    active_block_align: str | None,
) -> tuple[str | None, str, str | None]:
    """从 Markdown 单行文本中解析 HTML 对齐标记与对齐状态。

    Args:
        raw_stripped_line: 原始去除首尾空白的行。
        active_block_align: 当前活跃的跨行容器对齐方式（'center', 'right', 'left', 'justify' 或 None）。

    Returns:
        tuple[line_align, cleaned_line, new_block_align]:
            - line_align: 当前行应当采用的对齐方式（'center', 'right', 'left', 'justify' 或 None）。
            - cleaned_line: 清除 HTML 容器标签后的有效文本行。
            - new_block_align: 更新后的跨行容器对齐状态。
    """
    line = raw_stripped_line
    m_open = _HTML_ALIGN_TAG_PATTERN.search(line)
    has_close = bool(_HTML_CLOSING_TAG_PATTERN.search(line))

    if m_open:
        tag_match_str = m_open.group(0).lower()
        if tag_match_str.startswith("<center"):
            tag_align = "center"
        else:
            tag_align = (m_open.group(1) or m_open.group(2) or "center").lower()
        if has_close:
            cleaned = _HTML_ALIGN_TAG_PATTERN.sub("", line)
            cleaned = _HTML_CLOSING_TAG_PATTERN.sub("", cleaned).strip()
            return tag_align, cleaned, active_block_align
        else:
            cleaned = _HTML_ALIGN_TAG_PATTERN.sub("", line).strip()
            return tag_align, cleaned, tag_align

    if has_close:
        cleaned = _HTML_CLOSING_TAG_PATTERN.sub("", line).strip()
        line_align = active_block_align
        return line_align, cleaned, None

    cleaned = line
    if cleaned.lower().startswith("<div") or cleaned.lower().startswith("<p") or cleaned.lower().startswith("<center"):
        cleaned = re.sub(r"^<(?:div|p|center)\b[^>]*>", "", cleaned, flags=re.IGNORECASE).strip()
    return active_block_align, cleaned, active_block_align


def _apply_paragraph_alignment_and_indent(
    p: Any,
    line_align: str | None,
    is_closing: bool,
    body_font_size_pt: float,
    default_indent: bool = True,
) -> None:
    """为段落设置正确的对齐方式与首行缩进。

    规约：
    1. 右对齐（落款或显式 right）：p.alignment = RIGHT，首行缩进清零；
    2. 居中对齐（显式 center）：p.alignment = CENTER，首行缩进清零；
    3. 两端对齐（显式 justify）：p.alignment = JUSTIFY，首行缩进 2 字符；
    4. 显式左对齐（显式 left）：p.alignment = LEFT，首行缩进清零；
    5. 默认正文段落：
       - 若 default_indent=True：首行缩进 2 字符 (body_font_size_pt * 2)；
       - 若 default_indent=False：首行缩进清零。
    """
    if line_align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Pt(0)
    elif line_align == "right" or is_closing:
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.first_line_indent = Pt(0)
    elif line_align == "justify":
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if default_indent:
            p.paragraph_format.first_line_indent = Pt(body_font_size_pt * 2)
        else:
            p.paragraph_format.first_line_indent = Pt(0)
    elif line_align == "left":
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.first_line_indent = Pt(0)
    else:
        if default_indent:
            p.paragraph_format.first_line_indent = Pt(body_font_size_pt * 2)
        else:
            p.paragraph_format.first_line_indent = Pt(0)


def _clean_paragraph_text(text: str, has_first_line_indent: bool) -> str:
    """清理段落文本中的 HTML 残留与行首全角空格，杜绝与首行缩进叠加产生 4 字符缩进。

    带 color 样式的配对 <span> 属于文字颜色标注资产（核对提醒红色高亮），
    先以占位符保护，剥除其余标签后原样恢复，交由行内解析器转为红色字体 Run。
    """
    protected_spans: list[str] = []

    def _protect(match: re.Match[str]) -> str:
        protected_spans.append(match.group(0))
        return f"\x00CSPAN{len(protected_spans) - 1}\x00"

    protected = COLOR_SPAN_PATTERN.sub(_protect, text)
    clean = re.sub(r"</?(?:div|p|span)[^>]*>", "", protected, flags=re.IGNORECASE)
    clean = re.sub(
        r"\x00CSPAN(\d+)\x00",
        lambda m: protected_spans[int(m.group(1))],
        clean,
    )
    if has_first_line_indent:
        clean = re.sub(r"^[\u3000\s]{1,4}", "", clean)
    return clean


def _strip_legal_subheading_wrappers(line: str) -> str:
    """剥离行首尾 Markdown 标记与常见行内 HTML 标签，返回可用于大标题匹配的纯文本。"""
    without_tags = _LEGAL_SECTION_INLINE_TAG_RE.sub("", line or "")
    return re.sub(r"^[#>*\-\s]+|[#>*\-\s]+$", "", without_tags).strip()


def is_legal_section_subheading(line: str) -> bool:
    """判断是否为法定段落大标题（诉讼请求/事实与理由等），支持加粗/无加粗、有无冒号。

    Args:
        line (str): 已去除首尾空白的单行 Markdown/HTML 文本。

    Returns:
        bool: 独立成行的法定段落大标题返回 True。
    """
    clean = _strip_legal_subheading_wrappers(line)
    return bool(_LEGAL_SECTION_CLEAN_RE.match(clean))


def normalize_legal_subheading_text(line: str) -> str:
    """将法定段落大标题规范化为加粗且无冒号的标准格式（用于 Word 居中加粗段落）。

    示例：
        "诉讼请求：" -> "**诉讼请求**"
        "**事实与理由：**" -> "**事实与理由**"
        "事实与理由" -> "**事实与理由**"
    """
    clean = _strip_legal_subheading_wrappers(line)
    clean = re.sub(r"[：:]\s*$", "", clean).strip()
    return f"**{clean}**"


def is_legal_closing_line(line: str, after_closing_cue: bool = False) -> bool:
    """判断是否为文书末尾的具状人或成文时间落款行。

    Args:
        line (str): 已去除首尾空白的单行 Markdown 文本。
        after_closing_cue (bool): 是否已处于“此致/送达法院”之后的文末落款区域。

    Returns:
        bool: 匹配具状人或落款日期时返回 True。
    """
    clean = re.sub(r"^[#>*\-\s]+", "", line).strip()
    if not clean:
        return False
    if DATE_LINE_PATTERN.match(clean) or SIGNATURE_LINE_PATTERN.match(clean):
        return True
    if after_closing_cue and POST_CUE_SIGNATURE_PATTERN.match(clean):
        return True
    return False


def _apply_run_font(run: Any, font_name: str) -> None:
    """为 run 注入四类脚本字体属性并清除主题回退。"""
    run.font.name = font_name
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    apply_rfonts_element(r_fonts, font_name)


def _parse_markdown_table_rows(table_lines: list[str]) -> list[list[str]]:
    """把 Markdown 表格行（含分隔行）解析为纯文本矩阵。"""
    rows_data: list[list[str]] = []
    for line in table_lines:
        if re.match(r"^[|\s\-:]+$", line) and ("-" in line or ":" in line):
            continue
        cells = [c.strip() for c in line.split("|")]
        if cells and cells[0] == "":
            cells = cells[1:]
        if cells and cells[-1] == "":
            cells = cells[:-1]
        rows_data.append(cells)
    return rows_data


def add_table_to_doc(
    doc: Any,
    table_lines: list[str],
    tmpl: DocumentTemplateConfig | dict[str, Any] | None = None,
) -> None:
    """将 Markdown 表格行解析并渲染为 Word 表格（字体与模板保持完全一致）。

    未显式启用文种预设时走历史渲染路径（存量导出逐字节不变）；
    显式启用文种预设时交由 `docx_table_renderer` 统一专业表格治理。

    Args:
        doc (Document): python-docx 的 Document 对象实例。
        table_lines (list[str]): 包含 Markdown 表格语法的行列表。
        tmpl: 可选文档模板配置，缺省时继承 doc 当前样式配置。
    """
    cfg = resolve_effective_template(doc, tmpl)
    rows_data = _parse_markdown_table_rows(table_lines)
    if not rows_data:
        return

    if getattr(cfg, "genre_preset", ""):
        from .docx_table_renderer import render_table

        render_table(doc, rows_data, tmpl=cfg, source="markdown")
        return

    num_cols = max(len(row) for row in rows_data)
    if num_cols == 0:
        return
    table = doc.add_table(rows=len(rows_data), cols=num_cols)
    table.style = "Table Grid"
    for r_idx, row_cells in enumerate(rows_data):
        row = table.rows[r_idx]
        for c_idx, cell_text in enumerate(row_cells):
            if c_idx < num_cols:
                cell = row.cells[c_idx]
                p = cell.paragraphs[0]
                p.clear()
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(2)
                if r_idx == 0:
                    add_markdown_runs_to_paragraph(p, cell_text, tmpl=cfg)
                    if not p.runs:
                        p.add_run("")
                    for run in p.runs:
                        run.bold = True
                        run.font.size = Pt(cfg.table_header_font_size_pt)
                        set_font_run(run, cfg)
                else:
                    # 表格内容统一使用表格字号与模板字体
                    add_markdown_runs_to_paragraph(p, cell_text, tmpl=cfg)
                    for run in p.runs:
                        run.font.size = Pt(cfg.table_font_size_pt)
                        set_font_run(run, cfg)
        if r_idx == 0:
            for c_idx in range(num_cols):
                if c_idx < len(row.cells):
                    shading = parse_xml(
                        f'<w:shd {nsdecls("w")} w:fill="E6F0FA" w:val="clear"/>'
                    )
                    row.cells[c_idx]._tc.get_or_add_tcPr().append(shading)
    if rows_data and len(rows_data[0]) < num_cols:
        for c_idx in range(len(rows_data[0]), num_cols):
            cell = table.rows[0].cells[c_idx]
            p = cell.paragraphs[0]
            p.clear()
            run = p.add_run("")
            run.bold = True
            run.font.size = Pt(cfg.table_header_font_size_pt)
            set_font_run(run, cfg)

    # 应用表格列宽智能控制算法（表头识别、第一行加权、序号列紧凑化）
    try:
        from .docx_table_layout import layout_table_widths

        layout_table_widths(rows_data, table)
    except Exception as layout_err:
        logger.warning(f"[DocxMarkdownParser] 表格布局算法执行失败，执行内置列宽降级: {layout_err}")
        try:
            col_weights = []
            for c_idx in range(num_cols):
                max_len = 1
                for row in rows_data:
                    if c_idx < len(row):
                        text = row[c_idx]
                        length = sum(2 if ord(ch) > 127 else 1 for ch in text)
                        max_len = max(max_len, length)
                col_weights.append(max_len)

            first_header = rows_data[0][0].strip() if rows_data and rows_data[0] else ""
            max_w = 6.0
            if "序号" in first_header or first_header.lower() in ("no", "#"):
                index_w = 0.6
                remaining_w = max(1.0, max_w - index_w)
                other_weights = col_weights[1:] or [1]
                total_other = sum(other_weights)
                col_widths = [index_w] + [(w / total_other) * remaining_w for w in other_weights]
            else:
                total_w = sum(col_weights) or 1
                col_widths = [(w / total_w) * max_w for w in col_weights]

            for c_idx, w in enumerate(col_widths):
                if c_idx < len(table.columns):
                    table.columns[c_idx].width = Inches(w)
            for row in table.rows:
                for c_idx, w in enumerate(col_widths):
                    if c_idx < len(row.cells):
                        row.cells[c_idx].width = Inches(w)

            tbl_pr = table._tbl.tblPr
            tbl_layout = tbl_pr.find(qn("w:tblLayout"))
            if tbl_layout is None:
                tbl_layout = parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>')
                tbl_pr.append(tbl_layout)
            else:
                tbl_layout.set(qn("w:type"), "fixed")
        except Exception as fallback_err:
            logger.debug(f"[DocxMarkdownParser] 内置表格列宽计算跳过: {fallback_err}")


__all__ = [
    "CLOSING_CUE_PATTERN",
    "COLOR_SPAN_PATTERN",
    "DATE_LINE_PATTERN",
    "LEGAL_SECTION_SUBHEADING_LABELS",
    "LEGAL_SECTION_SUBHEADING_PATTERN",
    "POST_CUE_SIGNATURE_PATTERN",
    "SIGNATURE_LINE_PATTERN",
    "_HTML_ALIGN_TAG_PATTERN",
    "_HTML_CLOSING_TAG_PATTERN",
    "_apply_paragraph_alignment_and_indent",
    "_apply_run_font",
    "_clean_paragraph_text",
    "_extract_alignment_from_line",
    "add_table_to_doc",
    "is_legal_closing_line",
    "is_legal_section_subheading",
    "normalize_legal_subheading_text",
    "parse_color_to_hex",
]
