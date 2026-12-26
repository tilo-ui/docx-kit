"""
docx_kit.docx_inline_parser — Word 段落行内 Markdown 与原生批注解析器

职责：负责段落内行内文本样式（粗体 `**`、批注 `[[text||comment:desc]]`、
行内文字颜色标注 `<span style="color:...">…</span>`、`<br>` 换行）的高容错
逐字符解析与原生 Word 批注绑定；颜色标注映射为彩色字体 Run（如红色核对提醒）。
"""
import logging
import re
from dataclasses import dataclass
from typing import Any

from docx.enum.text import WD_COLOR_INDEX
from docx.shared import RGBColor

try:
    from configs import logger
except ImportError:
    logger = logging.getLogger("docx_kit.inline_parser")

try:
    from tools.doc_ir.html_pipeline import COMMENT_MARKDOWN_PATTERN
except ImportError:
    COMMENT_MARKDOWN_PATTERN = re.compile(
        r"\[\[\s*([\s\S]*?)\s*\|\|comment:\s*([\s\S]*?)\s*\]\]"
    )
from .docx_styles import resolve_effective_template, set_font_run
from .template_config import DocumentTemplateConfig

# 行内文字颜色标注扫描正则：带 color 样式的 span 开标签与 span 闭标签
_COLOR_SPAN_OPEN_RE = re.compile(
    r'<span\b[^>]*\bstyle\s*=\s*(["\'])[^"\']*\bcolor\s*:[^"\']*\1[^>]*>', re.IGNORECASE
)
_COLOR_SPAN_STYLE_VALUE_RE = re.compile(
    r"(?:^|[;\"'\s])color\s*:\s*([^;\"']+)", re.IGNORECASE
)
_SPAN_CLOSE_RE = re.compile(r"</span\s*>", re.IGNORECASE)


@dataclass
class CommentRegion:
    """Markdown 批注区域元数据。"""
    index: int
    match_start: int
    match_end: int
    inner_start: int
    inner_end: int
    comment: str


@dataclass
class ColorRegion:
    """行内文字颜色标注区域元数据（<span style="color:...">…</span>）。

    用于将前端红色高亮核对提醒映射为 Word 红色字体 Run，保证打印与本地编辑不丢效果。
    """
    start: int
    end: int
    color_hex: str


def _find_color_regions(
    text: str,
) -> tuple[list[ColorRegion], list[tuple[int, int]]]:
    """扫描文本中配对的带颜色 span 标签，解析颜色区域与孤立标签区间。

    Args:
        text: 含 HTML span 标签的行内文本。

    Returns:
        tuple(color_regions, tag_ranges_to_skip):
            - color_regions: 配对成功的颜色区域列表（start=开标签结束、end=闭标签开始）；
            - tag_ranges_to_skip: 所有已识别 span 标签的字符区间（含配对与孤立），
              逐字符渲染时应跳过以防标签字面残留。
    """
    events: list[tuple[int, int, str, str | None]] = []
    for m in _COLOR_SPAN_OPEN_RE.finditer(text):
        m_value = _COLOR_SPAN_STYLE_VALUE_RE.search(m.group(0))
        if m_value:
            # 延迟导入规避 docx_parse_helpers ↔ docx_inline_parser 顶部循环依赖
            from .docx_parse_helpers import parse_color_to_hex

            color_hex = parse_color_to_hex(m_value.group(1))
            if color_hex:
                events.append((m.start(), m.end(), "open", color_hex))
    for m in _SPAN_CLOSE_RE.finditer(text):
        events.append((m.start(), m.end(), "close", None))

    events.sort(key=lambda e: e[0])
    color_regions: list[ColorRegion] = []
    tag_ranges_to_skip: list[tuple[int, int]] = []
    open_stack: list[tuple[int, int, str]] = []

    for pos, end, kind, color_hex in events:
        if kind == "open":
            open_stack.append((pos, end, color_hex or ""))
            continue
        if open_stack:
            o_start, o_end, o_hex = open_stack.pop()
            if o_hex:
                color_regions.append(ColorRegion(start=o_end, end=pos, color_hex=o_hex))
            tag_ranges_to_skip.append((o_start, o_end))
        tag_ranges_to_skip.append((pos, end))

    while open_stack:
        o_start, o_end, _o_hex = open_stack.pop()
        tag_ranges_to_skip.append((o_start, o_end))

    return color_regions, tag_ranges_to_skip


def get_document(obj: Any) -> Any:
    """从段落或表格子节点沿着父关系链向上安全溯源 Document 实例。

    Args:
        obj (Any): 任意 python-docx 元素节点。

    Returns:
        Document: 溯源到的 Document 实例，未找到时返回 None。
    """
    current = obj
    while current is not None:
        if current.__class__.__name__ == "Document":
            return current
        current = getattr(current, "_parent", None)
    return None


def flush_active_comment(state: dict[str, Any], doc: Any) -> None:
    """将当前累积的同一批注下的所有 Runs 一次性提交结算并绑定为原生 Word 批注。

    Args:
        state (dict): 当前解析容器级状态。
        doc (Document): 最顶层的 Document 对象。
    """
    active_text = state.get("active_comment_text")
    active_runs = state.get("active_comment_runs", [])
    if active_text and active_runs:
        if doc and hasattr(doc, "add_comment"):
            author = "Tilo 田螺"
            try:
                from utils.session.context import get_current_user_nickname
                nick = get_current_user_nickname()
                if nick:
                    author = nick
            except Exception:
                pass

            try:
                doc.add_comment(
                    runs=active_runs,
                    text=active_text.strip(),
                    author=author,
                    initials="TL",
                )
            except Exception as e:
                logger.error(f"[DocxInlineParser] 添加原生 JSON 批注失败: {e}")
                state["comments"].append(active_text)
        else:
            state["comments"].append(active_text)

    # 状态复位
    state["active_comment_text"] = None
    state["active_comment_runs"] = []


def _find_paired_italic_positions(
    text: str,
    comment_regions: list[CommentRegion],
) -> set[int]:
    """扫描配对的单 `*` 斜体控制符下标（忽略 `**` 加粗与批注控制符区间，不匹配孤立或空白分隔的 `*`）。"""
    n = len(text)
    tokens: list[int] = []
    i = 0
    while i < n:
        in_ctrl = False
        for r in comment_regions:
            if r.match_start <= i < r.match_end and not (r.inner_start <= i < r.inner_end):
                in_ctrl = True
                break
        if in_ctrl:
            i += 1
            continue
        if i + 1 < n and text[i : i + 2] == "**":
            i += 2
            continue
        if text[i] == "*":
            tokens.append(i)
        i += 1

    paired: set[int] = set()
    open_pos: int | None = None
    for pos in tokens:
        if open_pos is None:
            if pos + 1 < n and not text[pos + 1].isspace():
                open_pos = pos
        else:
            if pos - 1 >= 0 and not text[pos - 1].isspace() and pos > open_pos + 1:
                paired.add(open_pos)
                paired.add(pos)
                open_pos = None
    return paired


def add_markdown_runs_to_paragraph(
    paragraph: Any,
    text: str,
    tmpl: DocumentTemplateConfig | dict[str, Any] | None = None,
) -> None:
    """解析 Markdown 行内粗体/斜体与批注并添加到段落中。

    非良构输入的降级策略：
      1. 优先保证不崩溃、不丢文本：对畸形/未闭合标签或交叉嵌套（如 **a[[b**||comment:x]]c），
         解析为包含控制字符的纯文本或尽可能匹配其成对区域，保证原文的文字内容 100% 留存。
      2. 对未闭合的 ** 控制符：会一直生效至当前段落文本的结尾，不向外层或下个段落延伸。
      3. 对成对的单 *...* 控制符：解析为斜体；孤立或带空格分隔的 * 保留为原文字符。
      4. 对未闭合的批注 [[ 语法：自动降级为普通文本，不会引发解析异常。
      5. 对未配对的孤立 color span 标签：剥离标签本身保留文本，不上色。

    Args:
        paragraph (Paragraph): python-docx 的 Paragraph 对象实例。
        text (str): 带有粗体、斜体、批注 Markdown、行内颜色标注语法的文本。
        tmpl: 可选文档模板配置，缺省时自动继承段落所属文档的字体设置。
    """
    cfg = resolve_effective_template(paragraph, tmpl)

    # 将 HTML 的换行标签转换为标准的换行符
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.IGNORECASE)

    matches = list(COMMENT_MARKDOWN_PATTERN.finditer(text))

    comment_regions: list[CommentRegion] = []
    for idx, m in enumerate(matches):
        inner_text = m.group(1)
        comment_text = m.group(2)

        # 计算精确的内容区偏移（跳过首部 [[ 和空格）
        prefix_match = re.match(r"^\[\[\s*", m.group(0))
        prefix_len = len(prefix_match.group(0)) if prefix_match else 2
        inner_start_rel = prefix_len
        inner_end_rel = inner_start_rel + len(inner_text)

        comment_regions.append(
            CommentRegion(
                index=idx,
                match_start=m.start(),
                match_end=m.end(),
                inner_start=m.start() + inner_start_rel,
                inner_end=m.start() + inner_end_rel,
                comment=comment_text,
            )
        )

    italic_positions = _find_paired_italic_positions(text, comment_regions)

    # 2. 解析行内文字颜色标注区域（红色核对提醒 → Word 红色字体 Run）
    color_regions, tag_ranges_to_skip = _find_color_regions(text)
    pos_color: dict[int, str] = {}
    for region in sorted(color_regions, key=lambda r: r.start):
        for idx in range(region.start, region.end):
            pos_color[idx] = region.color_hex
    tag_skip_mask = bytearray(len(text))
    for t_start, t_end in tag_ranges_to_skip:
        tag_skip_mask[t_start:t_end] = b"\x01" * (t_end - t_start)

    # 3. 逐字符扫描，解析状态并收集字符
    final_chars: list[tuple[str, bool, bool, CommentRegion | None, str | None]] = []
    is_bold = False
    is_italic = False
    i = 0
    n = len(text)

    while i < n:
        # span 标签控制字符（配对与孤立统一剥离）：只保留文本与颜色语义
        if tag_skip_mask[i]:
            i += 1
            continue

        # 检查是否在任何批注区间中
        in_region: CommentRegion | None = None
        for r in comment_regions:
            if r.match_start <= i < r.match_end:
                in_region = r
                break

        active_comment_region: CommentRegion | None
        if in_region:
            # 在批注的非内容区（控制字符），跳过不加入最终文本
            if not (in_region.inner_start <= i < in_region.inner_end):
                i += 1
                continue
            active_comment_region = in_region
        else:
            active_comment_region = None

        # 检查是否是加粗控制符 **
        if i + 1 < n and text[i : i + 2] == "**":
            is_bold = not is_bold
            i += 2
            continue

        # 检查是否是已配对的斜体控制符 *
        if i in italic_positions:
            is_italic = not is_italic
            i += 1
            continue

        final_chars.append(
            (text[i], is_bold, is_italic, active_comment_region, pos_color.get(i))
        )
        i += 1

    if not final_chars:
        return

    # 4. 将字符流合并为具有相同样式的连续 Runs
    runs_to_add: list[dict[str, Any]] = []
    current_run_text: str = final_chars[0][0]
    current_bold: bool = final_chars[0][1]
    current_italic: bool = final_chars[0][2]
    current_comment_region: CommentRegion | None = final_chars[0][3]
    current_color: str | None = final_chars[0][4]

    for char, bold, italic, comment_region, color in final_chars[1:]:
        if (
            bold == current_bold
            and italic == current_italic
            and comment_region == current_comment_region
            and color == current_color
        ):
            current_run_text += char
        else:
            runs_to_add.append({
                "text": current_run_text,
                "bold": current_bold,
                "italic": current_italic,
                "comment_region": current_comment_region,
                "color": current_color,
            })
            current_run_text = char
            current_bold = bold
            current_italic = italic
            current_comment_region = comment_region
            current_color = color

    runs_to_add.append({
        "text": current_run_text,
        "bold": current_bold,
        "italic": current_italic,
        "comment_region": current_comment_region,
        "color": current_color,
    })

    # 5. 渲染到 Word 段落中
    current_comment_runs = []
    doc = get_document(paragraph)

    for k, run_data in enumerate(runs_to_add):
        run_text: str = run_data["text"]
        run_bold: bool = run_data["bold"]
        run_italic: bool = run_data["italic"]
        comment_region = run_data["comment_region"]
        run_color: str | None = run_data.get("color")

        # 渲染当前文本 run
        run = paragraph.add_run(run_text)
        if run_bold:
            run.bold = True
        if run_italic:
            run.italic = True
        if run_color:
            run.font.color.rgb = RGBColor(
                int(run_color[0:2], 16), int(run_color[2:4], 16), int(run_color[4:6], 16)
            )
        if comment_region:
            run.font.highlight_color = WD_COLOR_INDEX.YELLOW
            current_comment_runs.append(run)
        set_font_run(run, cfg)

        # 如果这是当前批注区间的最后一个 run，触发原生 Word 批注绑定
        if comment_region:
            next_run: dict[str, Any] | None = (
                runs_to_add[k + 1] if k + 1 < len(runs_to_add) else None
            )
            if not next_run or next_run["comment_region"] != comment_region:
                desc_comment_text = comment_region.comment
                if desc_comment_text and desc_comment_text.strip():
                    if doc and hasattr(doc, "add_comment") and current_comment_runs:
                        author = "Tilo 田螺"
                        try:
                            from utils.session.context import (
                                get_current_user_nickname,
                            )
                            nick = get_current_user_nickname()
                            if nick:
                                author = nick
                        except Exception:
                            pass

                        try:
                            doc.add_comment(
                                runs=current_comment_runs,
                                text=desc_comment_text.strip(),
                                author=author,
                                initials="TL",
                            )
                        except Exception as e:
                            logger.error(f"[DocxInlineParser] 添加原生 Markdown 批注失败: {e}")
                            # 降级方案：绑定失败时追加红字说明
                            run_comment = paragraph.add_run(
                                f" 【批注：{desc_comment_text.strip()}】"
                            )
                            run_comment.font.color.rgb = RGBColor(255, 0, 0)
                            set_font_run(run_comment, cfg)
                    else:
                        # 降级方案：无原生 API 时追加红字说明
                        run_comment = paragraph.add_run(
                            f" 【批注：{desc_comment_text.strip()}】"
                        )
                        run_comment.font.color.rgb = RGBColor(255, 0, 0)
                        set_font_run(run_comment, cfg)

                # 状态重置
                current_comment_runs = []
