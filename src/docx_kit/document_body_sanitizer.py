"""document_body_sanitizer.py — 文书正文净化器（内部思考链与约束清单防泄漏 SSOT）

职责（防止起诉状落稿与导出正文混入 <thinking> 与内部约束清单）：
1. sanitize_document_body: 剥离成稿中的 <thinking>/<think> 思考块（成对/未闭合/游离闭合符），
   并移除首个文书标题行之前混入的内部推理前言（阶段标题 + 诉请白名单核对表等约束清单）；
2. StreamingThinkStripper: 流式增量剥除思考块（跨 chunk 安全），供起草 on_delta 管道实时过滤；
3. INTERNAL_REASONING_MARKERS: 内部约束词汇表，供质检器泄漏阻断检查复用。

剥离内容仅记录调试日志（剥离字符数与摘要），不进入渲染层与导出层。
"""

from __future__ import annotations

import logging
import re
from typing import Any, Callable, Optional

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# 思考链标签正则（支持 <thinking>/<think>，含带属性形态 <thinking mode="x">）
# ---------------------------------------------------------------------------
_RE_THINKING_PAIR = re.compile(
    r"<(thinking|think)(?:\s[^>]*)?>.*?</\1\s*>",
    re.IGNORECASE | re.DOTALL,
)
_RE_THINKING_OPEN = re.compile(r"<(?:thinking|think)(?:\s[^>]*)?>", re.IGNORECASE)
_RE_THINKING_STRAY_CLOSE = re.compile(r"</(?:thinking|think)\s*>", re.IGNORECASE)

# 文书标题行：行首（可带 Markdown 标记）后紧跟法定文种关键词并收束于行尾，
# 排除「起诉状拟定」这类以文种开头但继续书写其他文字的阶段标题。
_DOC_TITLE_LINE = re.compile(
    r"^[ \t>]{0,6}#{0,4}[ \t]*\*{0,2}\s*"
    r"(?:民事|行政|刑事|劳动)?"
    r"(?:起诉状|上诉状|答辩状|反诉状|申诉状|申请书|代理词|法律意见书|异议书"
    r"|质证意见|律师函|催告函|支付令申请|证据目录|证据清单|备忘录|意见书|报告|纪要|函)"
    r"\s*(?:草案|初稿|修订稿|定稿)?\s*\*{0,2}\s*(?:[（(][^）)]{0,12}[）)])?\s*$",
    re.MULTILINE,
)

# 内部约束词汇表：出现在首个文书标题行之前的区域即判定为内部推理前言。
# 仅保留高特异性内部标记短语：
# 泛化词（约束一~六 / 内部约束 / 核对清单 / 核对表 / 审校清单 / 审校核对 / 逐项核对 /
# 最高优先级 / 门禁）一律不得入表——has_internal_reasoning_leakage 做全文子串扫描，
# 泛化词会误伤合法法律正文（如「约束一方当事人」「小区门禁」「证据核对清单」）。
INTERNAL_REASONING_MARKERS: tuple[str, ...] = (
    "<thinking",
    "</thinking",
    "<think",
    "文书事实待核实与补强清单",
    "事实门禁拦截提示",
    "要素待核实与补强清单",
    "起诉状拟定",
    "诉请白名单",
    "白名单逐项核对",
    "律师指示是否明确提出",
    "是否凭卷内材料可查证",
)

# 前言区域长度保险丝：标题前的前言超过该长度时不再整段剥离（防止标题识别失误吞正文）
_MAX_PREAMBLE_DROP_CHARS = 4000


def _log_stripped(label: str, removed: str, reason: str) -> None:
    """剥离内容仅落调试日志，不进入渲染层与导出层。"""
    if not removed:
        return
    excerpt = re.sub(r"\s+", " ", removed[:120]).strip()
    logger.warning(
        "[doc_body_sanitizer] %s 剥离%s %d 字符（摘要: %s…）",
        label or "anonymous",
        reason,
        len(removed),
        excerpt,
    )


def _strip_unclosed_thinking(text: str, label: str) -> str:
    """剥离未闭合思考块：自 opener 起，至下一个文书标题行之前（无标题则至文末）。"""
    spans_to_drop: list[tuple[int, int]] = []
    for m in _RE_THINKING_OPEN.finditer(text):
        title_after = _DOC_TITLE_LINE.search(text, m.end())
        end = title_after.start() if title_after else len(text)
        if end > m.start():
            spans_to_drop.append((m.start(), end))
    if not spans_to_drop:
        return text
    out: list[str] = []
    cursor = 0
    for start, end in spans_to_drop:
        out.append(text[cursor:start])
        _log_stripped(label, text[start:end], "未闭合思考块")
        cursor = end
    out.append(text[cursor:])
    return "".join(out)


def _strip_polluted_preamble(text: str, label: str) -> str:
    """剥离首个文书标题行之前、命中内部约束词汇的前言区域。"""
    title_match = _DOC_TITLE_LINE.search(text)
    if not title_match or title_match.start() == 0:
        return text
    preamble = text[: title_match.start()]
    if len(preamble) > _MAX_PREAMBLE_DROP_CHARS:
        logger.warning(
            "[doc_body_sanitizer] %s 标题前前言 %d 字符超保险丝阈值，保留不剥离",
            label or "anonymous",
            len(preamble),
        )
        return text
    lowered = preamble.lower()
    hit = next((marker for marker in INTERNAL_REASONING_MARKERS if marker in lowered), None)
    if hit is None:
        return text
    _log_stripped(label, preamble, f"内部推理前言（命中: {hit}）")
    return text[title_match.start() :]


def sanitize_document_body(text: str, *, log_label: str = "") -> str:
    """净化文书正文：剥离思考链标签与内部约束前言，返回可直接渲染/导出的正文。

    处理顺序：
    1. 整段剥离首个文书标题前、命中内部约束词汇的前言（含阶段标题与核对表）；
    2. 剥离成对 <thinking>…</thinking> 思考块；
    3. 剥离未闭合思考块（至下一标题行或文末）与游离闭合符；
    4. 收束首尾空白。
    """
    if not text:
        return text
    cleaned = _strip_polluted_preamble(text, log_label)
    cleaned = _RE_THINKING_PAIR.sub(
        lambda m: (_log_stripped(log_label, m.group(0), "成对思考块") or ""), cleaned
    )
    cleaned = _strip_unclosed_thinking(cleaned, log_label)
    cleaned = _RE_THINKING_STRAY_CLOSE.sub("", cleaned)
    return cleaned.strip()


def has_internal_reasoning_leakage(text: str) -> tuple[bool, list[str]]:
    """检测正文是否泄漏内部思考链标签或约束清单词汇，返回 (是否泄漏, 命中词汇)。"""
    if not text:
        return False, []
    lowered = text.lower()
    hits: list[str] = []
    if _RE_THINKING_PAIR.search(text) or _RE_THINKING_OPEN.search(text) or _RE_THINKING_STRAY_CLOSE.search(text):
        hits.append("<thinking>")
    for marker in INTERNAL_REASONING_MARKERS:
        if marker.startswith("<") or marker in hits:
            continue
        if marker in text or marker in lowered:
            hits.append(marker)
    return bool(hits), hits


class StreamingThinkStripper:
    """流式增量剥除 <thinking>/<think> 思考块（跨 chunk 安全）。

    feed() 返回本增量可安全外发的正文片段；flush() 在流结束时吐出残余安全文本，
    未闭合思考块的残余整体丢弃。游离闭合符同样在流内静默剥离。
    """

    _OPEN_TAGS = ("<thinking", "<think")
    _CLOSE_PREFIX = "</think"

    def __init__(self) -> None:
        self._buf: str = ""
        self._in_think: bool = False

    def feed(self, delta: str) -> str:
        if not delta:
            return ""
        self._buf += delta
        out: list[str] = []
        while True:
            if self._in_think:
                idx = self._buf.lower().find(self._CLOSE_PREFIX)
                if idx < 0:
                    # 思考块内容一律丢弃，仅保留可能是闭合符前缀的尾部继续观察
                    keep = min(len(self._buf), len(self._CLOSE_PREFIX) - 1)
                    self._buf = self._buf[len(self._buf) - keep :]
                    return "".join(out)
                gt = self._buf.find(">", idx)
                if gt < 0:
                    self._buf = self._buf[idx:]
                    return "".join(out)
                self._in_think = False
                self._buf = self._buf[gt + 1 :]
                continue
            lt = self._buf.find("<")
            if lt < 0:
                out.append(self._buf)
                self._buf = ""
                return "".join(out)
            out.append(self._buf[:lt])
            self._buf = self._buf[lt:]
            low = self._buf.lower()
            if low.startswith(self._CLOSE_PREFIX):
                gt = self._buf.find(">", 1)
                if gt < 0:
                    return "".join(out)
                self._buf = self._buf[gt + 1 :]
                continue
            if low.startswith(self._OPEN_TAGS):
                gt = self._buf.find(">")
                if gt < 0:
                    return "".join(out)
                self._in_think = True
                self._buf = self._buf[gt + 1 :]
                continue
            if any(tag.startswith(low) for tag in self._OPEN_TAGS):
                return "".join(out)
            out.append("<")
            self._buf = self._buf[1:]

    def flush(self) -> str:
        rest = "" if self._in_think else self._buf
        self._buf = ""
        return rest


def make_clean_delta_callback(
    on_delta: Optional[Callable[[str], Any]],
) -> tuple[Optional[Callable[[str], Any]], Callable[[], Any]]:
    """为流式回调包装思考块剥离过滤器，返回 (clean_delta, flush_remaining)。

    on_delta 为空时返回 (None, no-op)，调用方按原语义降级为非流式调用；
    若传入异步回调，原样透传返回的 awaitable 供调用方 await。
    """
    if on_delta is None:
        return None, lambda: None

    stripper = StreamingThinkStripper()

    def clean_delta(delta: str) -> Any:
        cleaned = stripper.feed(delta)
        if cleaned:
            return on_delta(cleaned)
        return None

    def flush_remaining() -> Any:
        tail = stripper.flush()
        if tail:
            return on_delta(tail)
        return None

    return clean_delta, flush_remaining


__all__ = [
    "INTERNAL_REASONING_MARKERS",
    "StreamingThinkStripper",
    "has_internal_reasoning_leakage",
    "make_clean_delta_callback",
    "sanitize_document_body",
]
