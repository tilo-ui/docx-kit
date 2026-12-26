"""test_document_body_sanitizer.py — 文书正文净化器单测

覆盖：
1. sanitize_document_body：成对/未闭合/游离思考块剥离；
2. 阶段标题 + 诉请白名单内部约束表前言整段剥离，真实文书正文保留；
3. 干净正文零损伤（含 Markdown 标题、表格、< 与数字比较等普通文本）；
4. has_internal_reasoning_leakage 泄漏检测；
5. StreamingThinkStripper 跨 chunk 思考块剥离与 flush 行为。
"""

from __future__ import annotations

import logging

import pytest

from docx_kit.document_body_sanitizer import (
    INTERNAL_REASONING_MARKERS,
    StreamingThinkStripper,
    has_internal_reasoning_leakage,
    make_clean_delta_callback,
    sanitize_document_body,
)

# 典型异常形态：阶段标题 + <thinking> + 内部约束核对表 + 真实起诉状正文
POLLUTED_DRAFT = """起诉状拟定

<thinking>
一、诉请白名单逐项核对（最高优先级）

| 核对项 | 依约束二第2条 | 律师指示是否明确提出 | 是否凭卷内材料可查证 |
| --- | --- | --- | --- |
| 逾期利息 | 未经指示不得写入 | 否 | 否 |
</thinking>

民事起诉状

原告：李四，男，1990年1月1日出生。

诉讼请求：
1. 判令被告偿还借款本金6000元；
2. 判令被告承担本案全部诉讼费用。

事实与理由：……

此致
某某人民法院

具状人：李四
2026年12月6日
"""

CLEAN_BODY_TAIL = POLLUTED_DRAFT[POLLUTED_DRAFT.index("民事起诉状") :].strip()


def test_sanitize_strips_thinking_and_constraint_preamble():
    cleaned = sanitize_document_body(POLLUTED_DRAFT, log_label="test")
    assert "<thinking>" not in cleaned
    assert "诉请白名单" not in cleaned
    assert "约束二" not in cleaned
    assert "起诉状拟定" not in cleaned
    assert cleaned.strip() == CLEAN_BODY_TAIL


def test_sanitize_keeps_clean_document_intact():
    clean_doc = """民事起诉状

原告：张三。

事实与理由：标的额不超过 1000 元的纠纷适用小额诉讼程序。

此致
人民法院
"""
    assert sanitize_document_body(clean_doc, log_label="test") == clean_doc.strip()


def test_sanitize_strips_paired_thinking_block_mid_document():
    text = "民事起诉状\n\n<thinking>\n内部推演过程\n</thinking>\n\n正文第一段。"
    cleaned = sanitize_document_body(text, log_label="test")
    assert "<thinking>" not in cleaned and "内部推演过程" not in cleaned
    assert cleaned.startswith("民事起诉状")
    assert "正文第一段。" in cleaned


def test_sanitize_strips_unclosed_thinking_to_document_title():
    text = "起诉状拟定\n<thinking>\n一、约束核对…\n民事起诉状\n\n正文内容。"
    cleaned = sanitize_document_body(text, log_label="test")
    assert "<thinking>" not in cleaned
    assert "约束核对" not in cleaned
    assert cleaned.startswith("民事起诉状")
    assert "正文内容。" in cleaned


def test_sanitize_strips_think_alias_and_attributes():
    text = "<think mode=\"deep\">推演</think>\n# 民事起诉状\n\n正文。"
    cleaned = sanitize_document_body(text, log_label="test")
    assert "推演" not in cleaned
    assert cleaned.startswith("# 民事起诉状")


def test_sanitize_keeps_plain_document_without_markers():
    text = "法律分析与办案备忘录\n\n本案争议焦点为合同效力。"
    assert sanitize_document_body(text, log_label="test") == text


def test_sanitize_empty_and_none_safe():
    assert sanitize_document_body("") == ""
    assert sanitize_document_body("   \n  ") == ""


def test_has_internal_reasoning_leakage_detection():
    leaked, hits = has_internal_reasoning_leakage(POLLUTED_DRAFT)
    assert leaked and hits
    clean, hits_clean = has_internal_reasoning_leakage("民事起诉状\n\n正文。")
    assert not clean and hits_clean == []


def test_streaming_stripper_across_chunks():
    stripper = StreamingThinkStripper()
    chunks = ["起诉状拟定\n", "<thi", "nking>\n核对表内容", "（约束二）</thi", "nking>\n民事起诉", "状\n\n正文。"]
    emitted = "".join(stripper.feed(c) for c in chunks)
    emitted += stripper.flush()
    assert "<thinking>" not in emitted
    assert "核对表内容" not in emitted and "约束二" not in emitted
    assert "民事起诉状\n\n正文。" in emitted


def test_streaming_stripper_plain_text_passthrough():
    stripper = StreamingThinkStripper()
    text = "正文包含 a < b 与普通<段落>标记。"
    emitted = "".join(stripper.feed(c) for c in [text[:5], text[5:12], text[12:]])
    emitted += stripper.flush()
    assert emitted == text


def test_streaming_stripper_unclosed_thinking_dropped():
    stripper = StreamingThinkStripper()
    emitted = stripper.feed("开头<thinking>未闭合推演直到结尾")
    emitted += stripper.flush()
    assert "未闭合推演" not in emitted
    assert "开头" in emitted


def test_make_clean_delta_callback_filters_and_flushes(caplog):
    received: list[str] = []
    clean_delta, flush_remaining = make_clean_delta_callback(received.append)
    assert callable(clean_delta)
    clean_delta("起诉状拟定<thinking>白名单核对表")
    clean_delta("</thinking>\n民事起诉状正文…")
    flush_remaining()
    joined = "".join(received)
    assert "<thinking>" not in joined and "白名单" not in joined
    assert "民事起诉状正文…" in joined

    none_delta, none_flush = make_clean_delta_callback(None)
    assert none_delta is None and callable(none_flush)


def test_internal_markers_contains_issue_acceptance_keywords():
    for kw in ("诉请白名单", "律师指示是否明确提出", "是否凭卷内材料可查证", "<thinking"):
        assert kw in INTERNAL_REASONING_MARKERS


def test_generic_words_never_enter_vocabulary():
    """泛化词不得入表：全文子串扫描会误伤合法法律正文。"""
    for kw in (
        "约束一", "约束二", "约束三", "约束四", "约束五", "约束六",
        "内部约束", "核对清单", "核对表", "审校清单", "审校核对",
        "逐项核对", "最高优先级", "门禁", "待补强",
    ):
        assert kw not in INTERNAL_REASONING_MARKERS


@pytest.mark.parametrize(
    "legal_body",
    [
        "民事起诉状\n\n事实与理由：涉案条款仅约束一方当事人，不影响合同整体效力。",
        "民事起诉状\n\n事实与理由：被告擅自拆除小区门禁系统，导致原告无法正常出入。",
        "民事起诉状\n\n附：证据核对清单一份（共 5 项）。",
        "民事起诉状\n\n事实与理由：上述材料经审校清单复核无误。",
    ],
)
def test_leakage_detection_not_triggered_by_generic_legal_phrases(legal_body):
    """合法正文中的泛化措辞不得被全文扫描误报为内部泄漏。"""
    leaked, hits = has_internal_reasoning_leakage(legal_body)
    assert not leaked, f"合法正文被误报泄漏: {hits}"


@pytest.mark.parametrize("log_label", ["", "drafter", "sandbox_act"])
def test_sanitize_logs_removed_content(log_label, caplog):
    with caplog.at_level(logging.WARNING, logger="docx_kit.document_body_sanitizer"):
        cleaned = sanitize_document_body(POLLUTED_DRAFT, log_label=log_label)
    assert cleaned.strip() == CLEAN_BODY_TAIL
    assert any("剥离" in r.message for r in caplog.records)


# ===== 净化器词表收敛 =====


GATE_PREAMBLE_DRAFT = """文书事实待核实与补强清单

事实门禁拦截提示：要素待核实与补强清单如下，本提示不得进入文书正文。

民事起诉状

原告：李四，男，1990年1月1日出生。

诉讼请求：
1. 判令被告偿还借款本金6000元；

此致
某某人民法院
"""


def test_sanitize_strips_high_specificity_gate_preamble():
    """高特异性门禁补强清单前言须被整段剥离，真实起诉状正文保留。"""
    cleaned = sanitize_document_body(GATE_PREAMBLE_DRAFT, log_label="test")
    assert "文书事实待核实与补强清单" not in cleaned
    assert "事实门禁拦截提示" not in cleaned
    assert "要素待核实与补强清单" not in cleaned
    assert cleaned.strip().startswith("民事起诉状")
    assert "判令被告偿还借款本金6000元" in cleaned


def test_leakage_detection_does_not_false_positive_on_common_legal_phrase():
    """合法办案措辞「待补强」不得被 has_internal_reasoning_leakage 全文扫描误报。"""
    legal_body = "民事起诉状\n\n事实与理由：现有证据对待证事实尚有缺口，相关证据链待补强，依法应予支持。"
    leaked, hits = has_internal_reasoning_leakage(legal_body)
    assert not leaked, f"合法正文被误报泄漏: {hits}"


def test_high_specificity_markers_in_vocabulary():
    """高特异性内部标记须进入词表，泛化词不得进入。"""
    for kw in ("文书事实待核实与补强清单", "事实门禁拦截提示", "要素待核实与补强清单", "起诉状拟定"):
        assert kw in INTERNAL_REASONING_MARKERS
    assert "待补强" not in INTERNAL_REASONING_MARKERS


def test_make_clean_delta_callback_forwards_async_awaitable():
    """异步 on_delta 经包装后应透传 awaitable，不丢弃协程也不触发 RuntimeWarning。"""
    import asyncio
    import inspect
    import warnings

    received: list[str] = []

    async def _async_delta(chunk: str) -> None:
        received.append(chunk)

    clean_delta, flush_remaining = make_clean_delta_callback(_async_delta)
    assert callable(clean_delta)

    async def _run() -> None:
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always", RuntimeWarning)
            for piece in ("<thinking>内部推演</thinking>", "民事起诉状", "正文尾部"):
                res = clean_delta(piece)
                if inspect.isawaitable(res):
                    await res
            tail_res = flush_remaining()
            if inspect.isawaitable(tail_res):
                await tail_res
        assert not [w for w in caught if issubclass(w.category, RuntimeWarning)]

    asyncio.run(_run())
    assert "".join(received) == "民事起诉状正文尾部"
