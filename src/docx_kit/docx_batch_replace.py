"""docx_kit.docx_batch_replace — Word 文书单/多文件批量查找替换（两阶段 + Fail-Closed）。

特性：
  1. 跨 `w:r`（Run）文本匹配替换，写回首个涉及 Run 并保留其 `w:rPr` 格式；
  2. 前置探测 8 类高风险 OOXML 对象：
     revisions / comments / fields / sdt / headers_footers / footnotes_endnotes / hyperlinks / textboxes_math
     默认命中任一即 `status="blocked"`（不产出副本）；仅当 `skip_object_kinds` 显式列出时跳过并标记 `completeness="partial_applied"`；
  3. 两阶段 `plan_token = sha256(规范化 rules + 有序 source sha256 + skip_object_kinds + tool_version)`；
  4. 资源上限：单文件 ≤ 50 MiB、规则数 ≤ 200、单文件命中数 ≤ 10,000；原件只读不变。
"""

from __future__ import annotations

import hashlib
import json
import re
import shutil
import tempfile
import unicodedata
import zipfile
from pathlib import Path
from typing import Any, Sequence

from docx import Document
from lxml import etree

from .word_ops_types import (
    ReplaceRule,
    WordArtifactMeta,
    WordFinding,
    WordJobResult,
)

from . import __version__
from ._word_ops_common import (
    build_source_digests,
    make_blocked_result,
    validate_input_file,
    validate_zip_safety,
)
from .docx_template_norm import compute_file_sha256

MAX_REPLACE_RULES = 200
MAX_HITS_PER_FILE = 10000

ALL_RISK_OBJECT_KINDS: tuple[str, ...] = (
    "revisions",
    "comments",
    "fields",
    "sdt",
    "headers_footers",
    "footnotes_endnotes",
    "hyperlinks",
    "textboxes_math",
)

_RISK_TAG_CHECKS: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("revisions", ("w:ins", "w:del", "w:moveFrom", "w:moveTo")),
    ("comments", ("w:commentRangeStart", "w:commentRangeEnd")),
    ("fields", ("w:fldChar", "w:instrText", "w:fldSimple")),
    ("sdt", ("w:sdt",)),
    ("hyperlinks", ("w:hyperlink",)),
    ("textboxes_math", ("w:txbxContent", "m:oMath", "m:oMathPara")),
)


def _canonical_plan_token(
    rules: Sequence[ReplaceRule],
    source_sha256s: Sequence[str],
    skip_object_kinds: Sequence[str],
    *,
    case_id: str | None = None,
    operator_user_id: str | None = None,
) -> str:
    payload: dict[str, Any] = {
        "rules": [r.model_dump() for r in rules],
        "sources": [s.lower() for s in source_sha256s],
        "skip_object_kinds": sorted({
            str(k).strip().lower() for k in skip_object_kinds if str(k).strip()
        }),
        "tool_version": __version__,
    }
    if case_id:
        payload["case_id"] = str(case_id).strip()
    if operator_user_id:
        payload["operator_user_id"] = str(operator_user_id).strip()
    raw = json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def _to_halfwidth(text: str) -> str:
    return unicodedata.normalize("NFKC", text)


def _normalize_for_match(
    text: str, *, case_sensitive: bool, full_width_sensitive: bool
) -> str:
    out = text if full_width_sensitive else _to_halfwidth(text)
    if not case_sensitive:
        out = out.lower()
    return out


def _detect_risk_objects(docx_path: Path) -> dict[str, list[str]]:
    """探测文档内存在的 8 类高风险 OOXML 对象，返回 `kind -> 位置列表`。"""
    hits: dict[str, list[str]] = {}
    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        if any(re.match(r"^word/(?:header|footer)\d*\.xml$", n) for n in names):
            for n in sorted(names):
                if re.match(r"^word/(?:header|footer)\d*\.xml$", n):
                    body = zf.read(n).decode("utf-8", errors="ignore")
                    if "<w:t" in body and re.search(r"<w:t[^>]*>[^<]+</w:t>", body):
                        hits.setdefault("headers_footers", []).append(n)
        if any(re.match(r"^word/(?:footnotes|endnotes)\.xml$", n) for n in names):
            for n in sorted(names):
                if re.match(r"^word/(?:footnotes|endnotes)\.xml$", n):
                    body = zf.read(n).decode("utf-8", errors="ignore")
                    if re.search(
                        r'<w:(?:footnote|endnote)\b[^>]*w:id="(?!0|-1)\d+"', body
                    ):
                        hits.setdefault("footnotes_endnotes", []).append(n)
        if "word/comments.xml" in names:
            hits.setdefault("comments", []).append("word/comments.xml")

        xml_targets = [
            n
            for n in sorted(names)
            if n.startswith("word/")
            and n.endswith(".xml")
            and n
            not in ("word/styles.xml", "word/fontTable.xml", "word/theme/theme1.xml")
        ]
        for n in xml_targets:
            text = zf.read(n).decode("utf-8", errors="ignore")
            is_header_footer = bool(re.match(r"^word/(?:header|footer)\d*\.xml$", n))
            for kind, tags in _RISK_TAG_CHECKS:
                # 页眉/页脚内的 PAGE/NUMPAGES 原生页码域是正式文书强制门禁，已由 headers_footers 单独保护，
                # 避免仅因存在页码域就额外触发 fields Fail-Closed 阻断正文替换（#6）。
                if kind == "fields" and is_header_footer:
                    continue
                for tag in tags:
                    if re.search(rf"<{re.escape(tag)}(?:[\s>/])", text):
                        locs = hits.setdefault(kind, [])
                        loc = f"{n}:{tag}"
                        if loc not in locs:
                            locs.append(loc)
    return hits


def _iter_all_paragraphs(doc: Any) -> list[tuple[str, Any]]:
    items: list[tuple[str, Any]] = []
    for idx, p in enumerate(doc.paragraphs):
        items.append((f"p[{idx}]", p))
    for t_idx, table in enumerate(doc.tables):
        for r_idx, row in enumerate(table.rows):
            for c_idx, cell in enumerate(row.cells):
                for p_idx, p in enumerate(cell.paragraphs):
                    items.append((
                        f"table[{t_idx}].r[{r_idx}].c[{c_idx}].p[{p_idx}]",
                        p,
                    ))
    return items


def _normalize_with_char_map(
    text: str,
    *,
    case_sensitive: bool,
    full_width_sensitive: bool,
) -> tuple[str, list[tuple[int, int]]]:
    """逐字符规范化并维护 `norm_idx -> (orig_start, orig_end)` 映射，避免等长假设。"""
    norm_chars: list[str] = []
    char_map: list[tuple[int, int]] = []
    for orig_idx, ch in enumerate(text):
        piece = ch if full_width_sensitive else unicodedata.normalize("NFKC", ch)
        if not case_sensitive:
            piece = piece.lower()
        for nc in piece:
            norm_chars.append(nc)
            char_map.append((orig_idx, orig_idx + 1))
    return "".join(norm_chars), char_map


def _find_match_spans(text: str, rule: ReplaceRule) -> list[tuple[int, int]]:
    if not rule.find:
        return []
    haystack, char_map = _normalize_with_char_map(
        text,
        case_sensitive=rule.case_sensitive,
        full_width_sensitive=rule.full_width_sensitive,
    )
    needle = _normalize_for_match(
        rule.find,
        case_sensitive=rule.case_sensitive,
        full_width_sensitive=rule.full_width_sensitive,
    )
    if not needle:
        return []
    spans: list[tuple[int, int]] = []
    start = 0
    step = len(needle)
    while True:
        pos = haystack.find(needle, start)
        if pos == -1:
            break
        orig_s = char_map[pos][0]
        orig_e = char_map[pos + step - 1][1]
        if not spans or orig_s >= spans[-1][1]:
            spans.append((orig_s, orig_e))
        start = pos + step
    return spans


_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W = f"{{{_W_NS}}}"
_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
_NON_TEXT_TAGS = frozenset({
    "drawing",
    "pict",
    "object",
    "br",
    "tab",
    "cr",
    "sym",
    "footnoteReference",
    "endnoteReference",
})
_REVISION_ANCESTOR_TAGS = frozenset({"ins", "del", "moveFrom", "moveTo"})
_TEXTBOX_MATH_TAGS = frozenset({"txbxContent", "oMath", "oMathPara"})


def _local_tag(tag: Any) -> str:
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _get_run_text(run_elem: Any) -> str:
    """只提取 Run 直接子 `w:t` 的文本，避免误触其他结构。"""
    return "".join(
        node.text or ""
        for node in run_elem
        if isinstance(node.tag, str) and node.tag == f"{_W}t"
    )


def _run_has_non_text_object(run_elem: Any) -> bool:
    return any(
        isinstance(node.tag, str) and _local_tag(node.tag) in _NON_TEXT_TAGS
        for node in run_elem.iter()
    )


def _set_run_text_preserving_children(run_elem: Any, new_text: str) -> None:
    """原地更新 Run 下 `w:t` 节点文本，保留 `w:drawing`/`w:pict`/`w:rPr` 等非文本子节点。"""
    t_nodes = [
        node for node in run_elem if isinstance(node.tag, str) and node.tag == f"{_W}t"
    ]
    if not t_nodes:
        if not new_text:
            return
        t_node = etree.SubElement(run_elem, f"{_W}t")
        t_node.text = new_text
        if new_text[:1].isspace() or new_text[-1:].isspace():
            t_node.set(_XML_SPACE, "preserve")
        return
    first = t_nodes[0]
    first.text = new_text
    if new_text[:1].isspace() or new_text[-1:].isspace():
        first.set(_XML_SPACE, "preserve")
    elif _XML_SPACE in first.attrib:
        del first.attrib[_XML_SPACE]
    for extra in t_nodes[1:]:
        run_elem.remove(extra)


def _iter_run_segments(paragraph: Any, skip_kinds: set[str]) -> list[list[Any]]:
    """按非跳过对象切分 `w:p` 内连续 `w:r` XML 元素片段，防止匹配跨越被跳过对象。

    直接持有 lxml 元素引用并按文档顺序遍历，避免 `p_elem.iter()` 与 `paragraph.runs`
    两次生成代理导致 `id()` 不一致，dry-run 与 apply 共用同一份分段结果。
    """
    segments: list[list[Any]] = []
    cur: list[Any] = []
    p_elem = paragraph._element
    active_field_depth = 0
    active_comment_depth = 0

    def _flush() -> None:
        nonlocal cur
        if cur:
            segments.append(cur)
            cur = []

    for node in p_elem.iter():
        if not isinstance(node.tag, str):
            continue
        lname = _local_tag(node.tag)
        if lname == "fldChar":
            fld_type = (
                node.attrib.get(f"{_W}fldCharType")
                or node.attrib.get("fldCharType")
                or ""
            )
            if fld_type == "begin":
                active_field_depth += 1
            elif fld_type == "end" and active_field_depth > 0:
                active_field_depth -= 1
            continue
        if lname == "commentRangeStart":
            active_comment_depth += 1
            continue
        if lname == "commentRangeEnd" and active_comment_depth > 0:
            active_comment_depth -= 1
            continue
        if lname != "r":
            continue

        child_tags = {_local_tag(c.tag) for c in node if isinstance(c.tag, str)}
        skip = False
        if "fields" in skip_kinds and (
            active_field_depth > 0 or child_tags & {"fldChar", "instrText"}
        ):
            skip = True
        elif "comments" in skip_kinds and active_comment_depth > 0:
            skip = True
        else:
            anc = node.getparent()
            while anc is not None and anc is not p_elem:
                anc_name = _local_tag(anc.tag)
                if (
                    ("fields" in skip_kinds and anc_name == "fldSimple")
                    or ("hyperlinks" in skip_kinds and anc_name == "hyperlink")
                    or ("sdt" in skip_kinds and anc_name == "sdt")
                    or (
                        "revisions" in skip_kinds
                        and anc_name in _REVISION_ANCESTOR_TAGS
                    )
                    or (
                        "textboxes_math" in skip_kinds
                        and anc_name in _TEXTBOX_MATH_TAGS
                    )
                ):
                    skip = True
                    break
                anc = anc.getparent()

        if skip:
            _flush()
            continue
        cur.append(node)

    _flush()
    return segments


def _process_segment_rules(
    runs: list[Any],
    rules: Sequence[ReplaceRule],
    *,
    apply: bool,
) -> tuple[list[dict[str, Any]], bool]:
    """在非跳过连续 `w:r` XML 元素片段上按规则顺序模拟或执行替换。

    dry-run 与 apply 共用同一套跨 Run 坐标换算与跨非文本对象预检；返回 (命中明细列表, 是否跨越非文本对象阻断)。
    """
    if not runs or not rules:
        return [], False
    texts = [_get_run_text(r) for r in runs]
    all_records: list[dict[str, Any]] = []

    for rule in rules:
        full_text = "".join(texts)
        spans = _find_match_spans(full_text, rule)
        if not spans:
            continue

        boundaries: list[tuple[int, int]] = []
        cursor = 0
        for t in texts:
            boundaries.append((cursor, cursor + len(t)))
            cursor += len(t)

        for s, e in spans:
            touched = [
                idx
                for idx, (rs, re_end) in enumerate(boundaries)
                if not (re_end <= s or rs >= e)
            ]
            if len(touched) > 1 and (
                any(_run_has_non_text_object(runs[i]) for i in touched[1:-1])
                or (
                    _run_has_non_text_object(runs[touched[0]]) and not texts[touched[0]]
                )
                or (
                    _run_has_non_text_object(runs[touched[-1]])
                    and not texts[touched[-1]]
                )
            ):
                return [], True

        all_records.extend(
            {
                "rule_id": rule.rule_id,
                "matched": full_text[s:e],
                "context": full_text[max(0, s - 12) : min(len(full_text), e + 12)],
            }
            for s, e in spans
        )

        # 按 Run 聚合逆序编辑操作，严格基于原始 boundaries 计算局部切片偏移
        edits_by_run: dict[int, list[tuple[int, int, str]]] = {}
        for s, e in reversed(spans):
            first_written = False
            for idx, (rs, re_end) in enumerate(boundaries):
                if re_end <= s or rs >= e:
                    continue
                local_s = max(0, s - rs)
                local_e = min(len(texts[idx]), e - rs)
                replacement = rule.replace if not first_written else ""
                if not first_written:
                    first_written = True
                edits_by_run.setdefault(idx, []).append((local_s, local_e, replacement))

        next_texts = list(texts)
        for idx, ops in edits_by_run.items():
            cur_text = next_texts[idx]
            for ls, le, rep in sorted(
                ops, key=lambda item: (item[0], item[1]), reverse=True
            ):
                cur_text = cur_text[:ls] + rep + cur_text[le:]
            next_texts[idx] = cur_text
            if apply and not (not texts[idx] and all(rep == "" for _, _, rep in ops)):
                # 零文本 Run（如内含图片 w:drawing 的 Run）不触碰 XML，避免误清子节点
                _set_run_text_preserving_children(runs[idx], cur_text)
        texts = next_texts

    return all_records, False


def _validate_rules_and_sources(
    docx_paths: Sequence[Path],
    rules: Sequence[ReplaceRule],
    job_id: str,
    op: str,
    executor: str = "cloud_sandbox",
) -> tuple[list[str], WordJobResult | None]:
    if not docx_paths:
        return [], make_blocked_result(
            job_id=job_id,
            op=op,
            executor=executor,
            error_code="EMPTY_INPUTS",
            error_message="未提供待替换的 Word 文档",
        )
    if not rules or len(rules) > MAX_REPLACE_RULES:
        return [], make_blocked_result(
            job_id=job_id,
            op=op,
            executor=executor,
            error_code="RULE_COUNT_INVALID",
            error_message=f"替换规则数量须在 1–{MAX_REPLACE_RULES} 条之间",
        )
    shas: list[str] = []
    for p in docx_paths:
        sha, err = validate_input_file(p, job_id=job_id, op=op, executor=executor)
        if err is not None:
            return [], err
        zip_err = validate_zip_safety(
            p, job_id=job_id, op=op, executor=executor, source_hashes={"input_0": sha}
        )
        if zip_err is not None:
            return [], zip_err
        shas.append(sha)
    return shas, None


def run_batch_replace(
    docx_paths: Sequence[Path | str],
    rules: Sequence[ReplaceRule | dict[str, Any]],
    *,
    apply: bool = False,
    plan_token: str | None = None,
    skip_object_kinds: Sequence[str] = (),
    out_dir: Path | str | None = None,
    job_id: str = "replace-cli",
    executor: str = "cloud_sandbox",
    case_id: str | None = None,
    operator_user_id: str | None = None,
) -> WordJobResult:
    """执行单/多文件批量查找替换（两阶段 Dry-Run / Apply + Fail-Closed）。"""
    op = "replace_apply" if apply else "replace_dry_run"
    paths = [Path(p) for p in docx_paths]
    rule_objs = [
        r
        if isinstance(r, ReplaceRule)
        else ReplaceRule.model_validate(
            r.model_dump() if hasattr(r, "model_dump") else r
        )
        for r in rules
    ]
    skip_set = {str(k).strip().lower() for k in skip_object_kinds if str(k).strip()}

    source_shas, err_result = _validate_rules_and_sources(
        paths, rule_objs, job_id, op, executor=executor
    )
    if err_result is not None:
        return err_result

    expected_token = _canonical_plan_token(
        rule_objs,
        source_shas,
        sorted(skip_set),
        case_id=case_id,
        operator_user_id=operator_user_id,
    )
    source_hashes, source_digests = build_source_digests(source_shas)

    if apply and (not plan_token or plan_token.strip().lower() != expected_token):
        return WordJobResult(
            job_id=job_id,
            op=op,
            status="blocked",
            executor=executor,  # type: ignore[arg-type]
            source_hashes=source_hashes,
            source_digests=source_digests,
            error_code="PLAN_TOKEN_MISMATCH",
            error_message="替换确认令牌与当前规则、源文档指纹或跳过配置不一致，请重新预演盘点。",
            tool_version=__version__,
        )

    findings: list[WordFinding] = []
    skipped_kinds_hit: set[str] = set()
    blocked_risk = False
    file_reports: list[dict[str, Any]] = []
    total_hits = 0
    artifacts: list[WordArtifactMeta] = []

    staged_outputs: list[tuple[Path, str]] = []
    stage_dir: Path | None = None
    if apply:
        if out_dir is None:
            return WordJobResult(
                job_id=job_id,
                op=op,
                status="blocked",
                error_code="OUT_DIR_REQUIRED",
                error_message="确认替换必须指定隔离输出目录 out_dir，禁止覆写原件",
                tool_version=__version__,
            )
        target_dir = Path(out_dir)
        target_dir.mkdir(parents=True, exist_ok=True)
        stage_dir = Path(tempfile.mkdtemp(prefix="tilo-replace-stage-"))
    else:
        target_dir = None

    try:
        for path in paths:
            risks = _detect_risk_objects(path)
            for kind, locs in sorted(risks.items()):
                if kind in skip_set:
                    skipped_kinds_hit.add(kind)
                    findings.append(
                        WordFinding(
                            severity="warning",
                            code=f"REPLACE_SKIPPED_{kind.upper()}",
                            layer="structure",
                            location=path.name,
                            target=",".join(locs[:5]),
                            message=f"已按配置跳过高风险对象「{kind}」（{len(locs)} 处），结果标记为部分替换",
                        )
                    )
                else:
                    blocked_risk = True
                    findings.append(
                        WordFinding(
                            severity="blocking",
                            code=f"REPLACE_RISK_{kind.upper()}",
                            layer="structure",
                            location=path.name,
                            target=",".join(locs[:5]),
                            hint=f"如需跳过该类对象继续替换，请在 skip_object_kinds 中显式勾选 {kind}",
                            message=f"检测到受保护高风险对象「{kind}」（{len(locs)} 处），已阻断替换",
                        )
                    )

        if blocked_risk:
            return WordJobResult(
                job_id=job_id,
                op=op,
                status="blocked",
                completeness="complete",
                executor=executor,  # type: ignore[arg-type]
                executed_layers=["structure"],
                source_hashes=source_hashes,
                source_digests=source_digests,
                findings=findings,
                summary={"total_hits": 0, "files": [], "blocked_by_risk_object": True},
                plan_token=expected_token if not apply else None,
                error_code="HIGH_RISK_OBJECT_DETECTED",
                error_message="文档包含受保护的高风险元素，已按 Fail-Closed 策略停止替换且未生成副本。",
                tool_version=__version__,
            )

        for idx, path in enumerate(paths):
            doc = Document(str(path))
            paras = _iter_all_paragraphs(doc)
            file_hits = 0
            sample_matches: list[dict[str, Any]] = []

            for loc, para in paras:
                for seg in _iter_run_segments(para, skip_set):
                    recs, hit_non_text = _process_segment_rules(
                        seg, rule_objs, apply=apply
                    )
                    if hit_non_text:
                        return make_blocked_result(
                            job_id=job_id,
                            op=op,
                            executor=executor,
                            source_hashes=source_hashes,
                            source_digests=source_digests,
                            findings=findings
                            + [
                                WordFinding(
                                    severity="blocking",
                                    code="REPLACE_CROSSES_NON_TEXT_OBJECT",
                                    layer="structure",
                                    location=f"{path.name}:{loc}",
                                    message="匹配跨度包含图片或非文本对象，已停止替换避免损坏文档结构",
                                )
                            ],
                            error_code="REPLACE_CROSSES_NON_TEXT_OBJECT",
                            error_message="匹配跨度跨越嵌入图片或非文本对象，已阻断替换且未生成副本。",
                        )
                    if not recs:
                        continue
                    file_hits += len(recs)
                    if file_hits > MAX_HITS_PER_FILE:
                        return WordJobResult(
                            job_id=job_id,
                            op=op,
                            status="blocked",
                            executor=executor,  # type: ignore[arg-type]
                            source_hashes=source_hashes,
                            source_digests=source_digests,
                            findings=findings,
                            error_code="REPLACE_HIT_LIMIT",
                            error_message=f"单文件命中数超过 {MAX_HITS_PER_FILE} 上限: {path.name}",
                            tool_version=__version__,
                        )
                    for rec in recs:
                        if len(sample_matches) < 100:
                            sample_matches.append({"location": loc, **rec})
            if apply:
                assert stage_dir is not None
                out_name = f"{path.stem}_已替换副本{path.suffix}"
                if len(paths) > 1:
                    out_name = f"{idx + 1}_{out_name}"
                stage_path = stage_dir / out_name
                doc.save(str(stage_path))
                staged_outputs.append((stage_path, out_name))

            total_hits += file_hits
            file_reports.append({
                "filename": path.name,
                "sha256": source_shas[idx],
                "hit_count": file_hits,
                "matches": sample_matches,
            })

        if apply and staged_outputs:
            assert target_dir is not None
            for stage_path, out_name in staged_outputs:
                final_path = target_dir / out_name
                shutil.move(str(stage_path), str(final_path))
                artifacts.append(
                    WordArtifactMeta(
                        role="replaced_copy",
                        filename=out_name,
                        sha256=compute_file_sha256(final_path),
                        byte_size=final_path.stat().st_size,
                    )
                )
    finally:
        if stage_dir is not None:
            shutil.rmtree(stage_dir, ignore_errors=True)

    completeness = "partial_applied" if skipped_kinds_hit else "complete"
    return WordJobResult(
        job_id=job_id,
        op=op,
        status="ok",
        completeness=completeness,  # type: ignore[arg-type]
        executor=executor,  # type: ignore[arg-type]
        executed_layers=["structure"],
        source_hashes=source_hashes,
        source_digests=source_digests,
        findings=findings,
        artifacts=artifacts,
        summary={
            "total_hits": total_hits,
            "file_count": len(paths),
            "files": file_reports,
            "skipped_object_kinds": sorted(skipped_kinds_hit),
            "partial_applied": bool(skipped_kinds_hit),
        },
        plan_token=expected_token if not apply else None,
        tool_version=__version__,
    )


__all__ = [
    "ALL_RISK_OBJECT_KINDS",
    "MAX_HITS_PER_FILE",
    "MAX_REPLACE_RULES",
    "run_batch_replace",
]
