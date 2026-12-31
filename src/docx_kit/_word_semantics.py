"""_word_semantics.py — 邻接修订语义归并与确定性法律风险分级纯函数模块（Zero-DB）。"""

from __future__ import annotations

import re
from typing import Any

from ._word_ops_common import parse_xml_safe

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W = f"{{{_W_NS}}}"
_TRANSPARENT_TAGS = frozenset({
    "pPr",
    "bookmarkStart",
    "bookmarkEnd",
    "commentRangeStart",
    "commentRangeEnd",
    "proofErr",
})
_HIGH_RISK_RE = re.compile(
    r"(\d+(?:\.\d+)?%|\d{1,3}(?:,\d{3})+|\d+\s*(?:元|万元|工作日|自然日|日|月|年|天)|违约金|赔偿|解除|上限|定金)"
)
_NUMERIC_ONLY_RE = re.compile(r"\d+(?:\.\d+)?")
_UNIT_CONTEXT_RE = re.compile(r"(工作日|自然日|天|日|月|年|元|万元|%)")
_MEDIUM_RISK_KEYWORDS = (
    "保密",
    "数据安全",
    "争议",
    "管辖",
    "催告",
    "验收",
    "担保",
    "知识产权",
    "稳定运行",
    "顺延",
    "书面",
)


def _local_name(tag: Any) -> str:
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


_INLINE_CONTAINER_TAGS = frozenset({
    "hyperlink",
    "sdt",
    "sdtContent",
    "smartTag",
    "fldSimple",
    "customXml",
    "dir",
    "bdo",
})
_NESTED_BLOCK_SKIP_TAGS = frozenset({"txbxContent", "p"})


def _collect_text_preserve_space(elem: Any) -> str:
    parts: list[str] = []
    for node in elem.iter():
        if not isinstance(node.tag, str):
            continue
        lname = _local_name(node.tag)
        if lname in ("t", "delText") and node.text:
            parts.append(node.text)
        elif lname == "tab":
            parts.append("\t")
        elif lname in ("br", "cr"):
            parts.append("\n")
    return "".join(parts)


def _iter_paragraph_semantic_tokens(
    container: Any,
    raw_tokens: list[dict[str, Any]],
    full_parts: list[str],
) -> None:
    """递归收集段落内有序修订与文本 token，覆盖 hyperlink/sdt/smartTag 等行内容器。"""
    for ch in container:
        if not isinstance(ch.tag, str):
            continue
        tag = _local_name(ch.tag)
        if tag in _TRANSPARENT_TAGS or tag in _NESTED_BLOCK_SKIP_TAGS:
            continue
        if tag in ("ins", "moveTo", "del", "moveFrom"):
            raw_txt = _collect_text_preserve_space(ch)
            kind_group = "ins" if tag in ("ins", "moveTo") else "del"
            rid = ch.get(f"{_W}id") or ""
            author = ch.get(f"{_W}author") or ""
            date = ch.get(f"{_W}date") or ""
            if raw_txt:
                full_parts.append(raw_txt)
            raw_tokens.append({
                "type": kind_group,
                "text": raw_txt,
                "ids": [rid] if rid else [],
                "author": author,
                "date": date,
            })
            continue
        if tag in _INLINE_CONTAINER_TAGS:
            _iter_paragraph_semantic_tokens(ch, raw_tokens, full_parts)
            continue
        if tag == "r" and any(
            isinstance(sub.tag, str) and _local_name(sub.tag) in _NESTED_BLOCK_SKIP_TAGS
            for sub in ch.iter()
        ):
            continue
        raw_txt = _collect_text_preserve_space(ch)
        if raw_txt:
            full_parts.append(raw_txt)
        if raw_txt.strip():
            raw_tokens.append({"type": "text", "text": raw_txt})


def classify_semantic_change_risk(
    before_text: str,
    after_text: str,
    change_type: str = "replace",
    context: str = "",
) -> tuple[str, str]:
    """按确定性法律风险规则为单条修订或差异分级（high / medium / low）。"""
    _ = change_type
    b = (before_text or "").strip()
    a = (after_text or "").strip()
    combined = f"{b} {a}".strip()
    if _HIGH_RISK_RE.search(combined):
        return "high", "关键数值/期限/违约责任变动"
    if (
        (_NUMERIC_ONLY_RE.fullmatch(b) or _NUMERIC_ONLY_RE.fullmatch(a))
        and _UNIT_CONTEXT_RE.search(context or "")
    ):
        return "high", "关键数值/期限变动"
    if len(b) + len(a) >= 12 or any(k in combined for k in _MEDIUM_RISK_KEYWORDS):
        return "medium", "实质性条款或履约条件变动"
    return "low", "标题/编号/措辞调整"


def count_risk_levels(items: list[dict[str, Any]]) -> dict[str, int]:
    """统计语义变更或差异条目的高/中/低风险分布。"""
    counts = {"high": 0, "medium": 0, "low": 0}
    for item in items:
        lvl = str(item.get("risk_level") or "low")
        if lvl in counts:
            counts[lvl] += 1
        else:
            counts["low"] += 1
    return counts


def extract_semantic_changes(
    xml_cache: dict[str, bytes],
    *,
    require_same_author: bool = True,
) -> list[dict[str, Any]]:
    """按 XML 物理顺序归并同段相邻同类修订 run，并配对相邻 `del+ins`/`ins+del` 为单条 `replace`。"""
    changes: list[dict[str, Any]] = []
    change_seq = 0
    for part in sorted(xml_cache.keys()):
        if not (
            part == "word/document.xml"
            or part in ("word/footnotes.xml", "word/endnotes.xml")
            or re.match(r"^word/(?:header|footer)\d*\.xml$", part)
        ):
            continue
        try:
            root = parse_xml_safe(xml_cache[part])
        except ValueError:
            continue
        for p_idx, p in enumerate(root.findall(f".//{_W}p")):
            raw_tokens: list[dict[str, Any]] = []
            full_parts: list[str] = []
            _iter_paragraph_semantic_tokens(p, raw_tokens, full_parts)

            if not any(t["type"] in ("ins", "del") for t in raw_tokens):
                continue

            context = re.sub(r"\s+", " ", "".join(full_parts)).strip()[:140]
            merged_runs: list[dict[str, Any]] = []
            for tok in raw_tokens:
                if (
                    tok["type"] in ("ins", "del")
                    and merged_runs
                    and merged_runs[-1]["type"] == tok["type"]
                    and (
                        not require_same_author
                        or merged_runs[-1]["author"] == tok["author"]
                    )
                ):
                    merged_runs[-1]["text"] += tok["text"]
                    merged_runs[-1]["ids"].extend(tok["ids"])
                    if not merged_runs[-1]["date"] and tok["date"]:
                        merged_runs[-1]["date"] = tok["date"]
                else:
                    merged_runs.append(
                        dict(tok, ids=list(tok["ids"])) if "ids" in tok else dict(tok)
                    )

            i = 0
            while i < len(merged_runs):
                cur = merged_runs[i]
                if cur["type"] not in ("ins", "del"):
                    i += 1
                    continue
                nxt = merged_runs[i + 1] if i + 1 < len(merged_runs) else None
                if (
                    nxt is not None
                    and nxt["type"] in ("ins", "del")
                    and nxt["type"] != cur["type"]
                    and (not require_same_author or nxt["author"] == cur["author"])
                ):
                    del_tok = cur if cur["type"] == "del" else nxt
                    ins_tok = cur if cur["type"] == "ins" else nxt
                    before_text = del_tok["text"].strip()
                    after_text = ins_tok["text"].strip()
                    if before_text or after_text:
                        change_seq += 1
                        if before_text and after_text:
                            ctype = "replace"
                        elif after_text:
                            ctype = "insert"
                        else:
                            ctype = "delete"
                        lvl, reason = classify_semantic_change_risk(
                            before_text, after_text, ctype, context
                        )
                        changes.append({
                            "change_id": f"chg_{change_seq}",
                            "change_type": ctype,
                            "before_text": before_text,
                            "after_text": after_text,
                            "revision_ids": [
                                r for r in (*del_tok["ids"], *ins_tok["ids"]) if r
                            ],
                            "author": del_tok["author"] or ins_tok["author"],
                            "date": del_tok["date"] or ins_tok["date"],
                            "location": f"{part}#p[{p_idx + 1}]",
                            "context": context,
                            "risk_level": lvl,
                            "risk_reason": reason,
                        })
                    i += 2
                    continue

                txt = cur["text"].strip()
                if txt:
                    change_seq += 1
                    is_ins = cur["type"] == "ins"
                    before_text = "" if is_ins else txt
                    after_text = txt if is_ins else ""
                    ctype = "insert" if is_ins else "delete"
                    lvl, reason = classify_semantic_change_risk(
                        before_text, after_text, ctype, context
                    )
                    changes.append({
                        "change_id": f"chg_{change_seq}",
                        "change_type": ctype,
                        "before_text": before_text,
                        "after_text": after_text,
                        "revision_ids": [r for r in cur["ids"] if r],
                        "author": cur["author"],
                        "date": cur["date"],
                        "location": f"{part}#p[{p_idx + 1}]",
                        "context": context,
                        "risk_level": lvl,
                        "risk_reason": reason,
                    })
                i += 1
    return changes


__all__ = [
    "classify_semantic_change_risk",
    "count_risk_levels",
    "extract_semantic_changes",
]
