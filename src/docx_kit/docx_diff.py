"""docx_kit.docx_diff — 双 Word 文档结构与文本差异对比内核。

约束：
  - 单文件 ≤ 50 MiB，单侧段落 ≤ 20,000（超出 `blocked/DIFF_PARAGRAPH_LIMIT`）；
  - 直接解析 OOXML 部件（`word/document.xml` 与 `word/_rels/document.xml.rels`），显式感知
    `w:ins`/`w:moveTo` 插入与 `w:del`/`w:moveFrom`/`w:delText` 删除修订，提取嵌套表格与行列级单元格差异、
    默认/首页/偶数页页眉页脚及节属性；
  - 公共前后缀剥离 + 唯一行锚点分块 Diff，避免 20,000 段 `SequenceMatcher(autojunk=False)` 退化为 O(n²)；
  - 无 LibreOffice 或 `render_pdf=False` 时 `degraded=True`，明确区分文本结构差异与页面视觉对比。
"""

from __future__ import annotations

import difflib
import json
import posixpath
import re
import zipfile
from bisect import bisect_left
from collections import Counter
from pathlib import Path
from typing import Any, Sequence

from . import __version__
from ._word_ops_common import (
    atomic_write_bytes,
    check_ooxml_container_format,
    make_blocked_result,
    md_inline_safe,
    parse_xml_safe,
    read_zip_member_bounded,
    validate_input_file,
)
from ._word_semantics import classify_semantic_change_risk, count_risk_levels
from .docx_template_norm import (
    MAX_SINGLE_XML_BYTES,
    MAX_ZIP_ENTRIES,
    MAX_ZIP_UNCOMPRESSED_BYTES,
    compute_file_sha256,
)
from .word_ops_types import (
    DocResourceRefKind,
    SourceDigest,
    WordArtifactMeta,
    WordFinding,
    WordJobResult,
)

MAX_DIFF_PARAGRAPHS = 20000
_MAX_MD_PARA_CHANGES = 200
_MAX_MD_TABLE_CHANGES = 100
_MAX_CELL_DIFFS_PER_TABLE = 20
_MAX_SUGGESTED_COMMENT_ACTIONS = 6
_LARGE_DIFF_PRODUCT_THRESHOLD = 4_000_000
_PREVIEW_MAX_CHARS = 2500
_MAX_ROW_PREVIEWS_PER_TABLE = 5
_REVISION_MARKER_RE = re.compile(r"\[\+([^\]]*)\]|\[\-([^\]]*)\]")
_EXTRA_DIFF_PARTS: frozenset[str] = frozenset({
    "word/document.xml",
    "word/_rels/document.xml.rels",
    "word/footnotes.xml",
    "word/endnotes.xml",
    "word/comments.xml",
})
_VALID_REF_KINDS: frozenset[str] = frozenset({
    "cloud_file",
    "user_template",
    "local_cas",
    "local_path",
})

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W = f"{{{_W_NS}}}"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_R = f"{{{_R_NS}}}"


def _local_name(tag: Any) -> str:
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _strip_revision_markers(text: str) -> str:
    """剥离 `[+新增]` / `[-删除]` 修订展示标记，恢复纯文本以便风险判断与批注锚定。"""
    if not text or ("[" not in text):
        return text or ""
    return _REVISION_MARKER_RE.sub(lambda m: m.group(1) if m.group(1) is not None else "", text)


def _pick_comment_anchor_text(primary: str, fallback: str = "", *, max_len: int = 24) -> str:
    """提取单行、无修订标记的批注锚定子串，避免换行或 `[+]` 导致批注匹配失败。"""
    for raw in (primary, fallback):
        cleaned = _strip_revision_markers(str(raw or ""))
        for line in cleaned.splitlines():
            candidate = line.strip()
            if len(candidate) >= 2:
                return candidate[:max_len].strip()
        single = cleaned.strip()
        if single:
            return single[:max_len].strip()
    return ""


def _validate_and_read_ooxml_parts(
    path: Path,
    *,
    job_id: str,
    executor: str,
    source_hashes: dict[str, str],
    source_digests: list[SourceDigest],
) -> tuple[dict[str, bytes], WordJobResult | None]:
    """单遍流式安全校验 ZIP，并缓存 `document.xml`、rels 与 header/footer XML 字节。"""
    parts: dict[str, bytes] = {}
    try:
        with zipfile.ZipFile(path, "r") as zf:
            infos = zf.infolist()
            if len(infos) > MAX_ZIP_ENTRIES:
                return {}, make_blocked_result(
                    job_id=job_id,
                    op="diff",
                    executor=executor,
                    source_hashes=source_hashes,
                    source_digests=source_digests,
                    error_code="ZIP_ENTRY_LIMIT",
                    error_message=f"压缩包条目数超出 {MAX_ZIP_ENTRIES} 安全上限",
                )
            total_actual = 0
            for info in infos:
                if info.is_dir():
                    continue
                if info.compress_size > 0 and info.file_size / info.compress_size > 100:
                    return {}, make_blocked_result(
                        job_id=job_id,
                        op="diff",
                        executor=executor,
                        source_hashes=source_hashes,
                        source_digests=source_digests,
                        error_code="ZIP_BOMB_SUSPECTED",
                        error_message=f"检测到异常高压缩比条目: {info.filename}",
                    )
                is_xml = info.filename.lower().endswith(".xml")
                member_limit = MAX_SINGLE_XML_BYTES if is_xml else MAX_ZIP_UNCOMPRESSED_BYTES
                remaining = MAX_ZIP_UNCOMPRESSED_BYTES - total_actual
                cap = min(member_limit, remaining)
                if cap < 0:
                    return {}, make_blocked_result(
                        job_id=job_id,
                        op="diff",
                        executor=executor,
                        source_hashes=source_hashes,
                        source_digests=source_digests,
                        error_code="ZIP_UNCOMPRESSED_LIMIT",
                        error_message="压缩包实际解压总量超过 300 MiB 安全上限",
                    )
                try:
                    data = read_zip_member_bounded(zf, info, max_bytes=cap)
                except ValueError as exc:
                    code = "XML_PART_TOO_LARGE" if is_xml else "ZIP_UNCOMPRESSED_LIMIT"
                    return {}, make_blocked_result(
                        job_id=job_id,
                        op="diff",
                        executor=executor,
                        source_hashes=source_hashes,
                        source_digests=source_digests,
                        error_code=code,
                        error_message=str(exc),
                    )
                total_actual += len(data)
                name = info.filename
                if (
                    name in _EXTRA_DIFF_PARTS
                    or (
                        name.startswith(("word/header", "word/footer"))
                        and name.endswith(".xml")
                    )
                ):
                    parts[name] = data
    except (zipfile.BadZipFile, OSError, RuntimeError, EOFError) as exc:
        return {}, make_blocked_result(
            job_id=job_id,
            op="diff",
            executor=executor,
            source_hashes=source_hashes,
            source_digests=source_digests,
            error_code="ZIP_CORRUPT",
            error_message=f"文件不是有效的 OOXML/ZIP 容器: {exc}",
        )
    if "word/document.xml" not in parts:
        return {}, make_blocked_result(
            job_id=job_id,
            op="diff",
            executor=executor,
            source_hashes=source_hashes,
            source_digests=source_digests,
            error_code="CORE_XML_MISSING",
            error_message=f"缺少核心部件 word/document.xml: {path.name}",
        )
    return parts, None


def _extract_paragraph_text_with_revisions(p_elem: Any) -> tuple[str, bool]:
    """提取段落完整可见文本（含 `w:ins`/`w:moveTo` 新增与 `w:del`/`w:moveFrom` 删除标注）。"""
    parts: list[str] = []
    has_rev = False

    def _walk(node: Any, mode: str) -> None:
        nonlocal has_rev
        if not isinstance(node.tag, str):
            return
        lname = _local_name(node.tag)
        if lname in ("ins", "moveTo"):
            has_rev = True
            inner: list[str] = []
            _collect_sub(node, inner, "ins")
            text = "".join(inner)
            if text:
                parts.append(f"[+{text}]")
            return
        if lname in ("del", "moveFrom"):
            has_rev = True
            inner_del: list[str] = []
            _collect_sub(node, inner_del, "del")
            text = "".join(inner_del)
            if text:
                parts.append(f"[-{text}]")
            return
        if lname == "t" and node.text:
            parts.append(node.text)
            return
        if lname == "delText" and node.text:
            has_rev = True
            parts.append(f"[-{node.text}]")
            return
        if lname == "tab":
            parts.append("\t")
            return
        if lname in ("br", "cr"):
            parts.append("\n")
            return
        for child in node:
            _walk(child, mode)

    def _collect_sub(node: Any, buf: list[str], mode: str) -> None:
        for child in node:
            if not isinstance(child.tag, str):
                continue
            cname = _local_name(child.tag)
            if cname in ("t", "delText") and child.text:
                buf.append(child.text)
            elif cname == "tab":
                buf.append("\t")
            elif cname in ("br", "cr"):
                buf.append("\n")
            else:
                _collect_sub(child, buf, mode)

    _walk(p_elem, "normal")
    return "".join(parts).strip(), has_rev


def _iter_block_children(container: Any) -> Any:
    """按文档顺序展开容器子节点，穿透 `w:sdt/w:sdtContent` 内容控件以避免静默遗漏。"""
    for child in container:
        if not isinstance(child.tag, str):
            continue
        lname = _local_name(child.tag)
        if lname == "sdt":
            sdt_content = child.find(f"{_W}sdtContent")
            if sdt_content is not None:
                yield from _iter_block_children(sdt_content)
            continue
        yield child


def _extract_cell_text_and_nested(
    tc_elem: Any,
    parent_label: str,
    tables_out: list[dict[str, Any]],
) -> tuple[str, bool]:
    """提取单元格文本（包含修订标记）并递归收集单元格内嵌表格（穿透 `w:sdt`）。"""
    p_texts: list[str] = []
    has_rev = False
    nested_idx = 0
    for child in _iter_block_children(tc_elem):
        lname = _local_name(child.tag)
        if lname == "p":
            txt, rev = _extract_paragraph_text_with_revisions(child)
            if txt:
                p_texts.append(txt)
            has_rev = has_rev or rev
        elif lname == "tbl":
            nested_idx += 1
            nested_label = f"{parent_label} > 嵌套表格{nested_idx}"
            tbl_rev = _extract_table_recursive(child, nested_label, tables_out, depth=1)
            has_rev = has_rev or tbl_rev
    return "\n".join(p_texts).strip(), has_rev


def _extract_table_recursive(
    tbl_elem: Any,
    label: str,
    tables_out: list[dict[str, Any]],
    *,
    depth: int = 0,
) -> bool:
    rows: list[list[str]] = []
    has_rev = False
    grid_span_count = 0
    vmerge_count = 0
    for r_idx, tr in enumerate(_iter_block_children(tbl_elem)):
        if not isinstance(tr.tag, str) or _local_name(tr.tag) != "tr":
            continue
        trpr = tr.find(f"{_W}trPr")
        if trpr is not None:
            for mark in trpr:
                if _local_name(mark.tag) in ("ins", "del"):
                    has_rev = True
        cells: list[str] = []
        logical_col = 0
        for tc in _iter_block_children(tr):
            if not isinstance(tc.tag, str) or _local_name(tc.tag) != "tc":
                continue
            span = 1
            is_vmerge_cont = False
            tcpr = tc.find(f"{_W}tcPr")
            if tcpr is not None:
                for mark in tcpr:
                    if _local_name(mark.tag) in ("cellIns", "cellDel", "cellMerge"):
                        has_rev = True
                gs = tcpr.find(f"{_W}gridSpan")
                if gs is not None:
                    raw_span = gs.attrib.get(f"{_W}val") or "1"
                    if raw_span.isdigit() and int(raw_span) > 1:
                        span = int(raw_span)
                        grid_span_count += 1
                vm = tcpr.find(f"{_W}vMerge")
                if vm is not None:
                    vmerge_count += 1
                    if (vm.attrib.get(f"{_W}val") or "").lower() != "restart":
                        is_vmerge_cont = True
            logical_col += 1
            cell_txt, cell_rev = _extract_cell_text_and_nested(
                tc, f"{label}(R{r_idx + 1}C{logical_col})", tables_out
            )
            if is_vmerge_cont and not cell_txt:
                cells.append("")
            else:
                cells.append(cell_txt)
            # 按 gridSpan 逻辑列展开占位，避免合并列导致右侧单元格对齐错位
            for _ in range(span - 1):
                cells.append("")
                logical_col += 1
            has_rev = has_rev or cell_rev
        rows.append(cells)
    tables_out.append({
        "label": label,
        "depth": depth,
        "rows": rows,
        "grid_span_count": grid_span_count,
        "vmerge_count": vmerge_count,
    })
    return has_rev


def _parse_rels_map(parts: dict[str, bytes]) -> dict[str, str]:
    rels_bytes = parts.get("word/_rels/document.xml.rels")
    if not rels_bytes:
        return {}
    try:
        rels_root = parse_xml_safe(rels_bytes)
    except ValueError:
        return {}
    mapping: dict[str, str] = {}
    for rel in rels_root:
        if _local_name(rel.tag) != "Relationship":
            continue
        rid = rel.attrib.get("Id") or ""
        raw_target = (rel.attrib.get("Target") or "").replace("\\", "/").strip()
        if not rid or not raw_target:
            continue
        if raw_target.startswith("/"):
            norm = posixpath.normpath(raw_target.lstrip("/"))
        else:
            norm = posixpath.normpath(posixpath.join("word", raw_target))
        if norm.startswith(".."):
            continue
        mapping[rid] = norm
    return mapping


def _extract_part_text(parts: dict[str, bytes], target: str) -> tuple[str, bool]:
    raw = parts.get(target)
    if not raw:
        return "", False
    try:
        root = parse_xml_safe(raw)
    except ValueError:
        return "", False
    texts: list[str] = []
    has_rev = False
    for elem in root.iter():
        if isinstance(elem.tag, str) and _local_name(elem.tag) == "p":
            txt, rev = _extract_paragraph_text_with_revisions(elem)
            if txt:
                texts.append(txt)
            has_rev = has_rev or rev
    return " / ".join(texts), has_rev


def _extract_section_info(
    sect_pr: Any,
    idx: int,
    parts: dict[str, bytes],
    rels_map: dict[str, str],
) -> tuple[dict[str, Any], bool]:
    headers: dict[str, str] = {}
    footers: dict[str, str] = {}
    has_rev = False
    for child in sect_pr:
        if not isinstance(child.tag, str):
            continue
        lname = _local_name(child.tag)
        if lname in ("headerReference", "footerReference"):
            ref_type = child.attrib.get(f"{_W}type") or "default"
            rid = child.attrib.get(f"{_R}id") or ""
            target = rels_map.get(rid, "")
            if target:
                txt, rev = _extract_part_text(parts, target)
                has_rev = has_rev or rev
                if lname == "headerReference":
                    headers[ref_type] = txt
                else:
                    footers[ref_type] = txt
    pg_sz = sect_pr.find(f"{_W}pgSz")
    pg_mar = sect_pr.find(f"{_W}pgMar")
    page_setup: dict[str, str] = {}
    if pg_sz is not None:
        page_setup["w"] = pg_sz.attrib.get(f"{_W}w") or ""
        page_setup["h"] = pg_sz.attrib.get(f"{_W}h") or ""
        page_setup["orient"] = pg_sz.attrib.get(f"{_W}orient") or "portrait"
    if pg_mar is not None:
        for k in ("top", "bottom", "left", "right"):
            page_setup[k] = pg_mar.attrib.get(f"{_W}{k}") or ""
    return {
        "section": str(idx),
        "headers": headers,
        "footers": footers,
        "page_setup": page_setup,
    }, has_rev


def _extract_notes_map(
    parts: dict[str, bytes],
    part_name: str,
    item_tag: str,
) -> tuple[dict[str, dict[str, str]], bool]:
    """提取 footnotes.xml / endnotes.xml / comments.xml 的结构化条目映射（跳过分隔符 id=0/-1）。"""
    raw = parts.get(part_name)
    if not raw:
        return {}, False
    try:
        root = parse_xml_safe(raw)
    except ValueError:
        return {}, False
    items: dict[str, dict[str, str]] = {}
    has_rev = False
    is_note = item_tag in ("footnote", "endnote")
    for elem in root:
        if not isinstance(elem.tag, str) or _local_name(elem.tag) != item_tag:
            continue
        eid = elem.attrib.get(f"{_W}id") or elem.attrib.get("id") or ""
        if not eid:
            continue
        if is_note and eid in ("0", "-1"):
            continue
        p_texts: list[str] = []
        for sub in elem.iter():
            if isinstance(sub.tag, str) and _local_name(sub.tag) == "p":
                txt, rev = _extract_paragraph_text_with_revisions(sub)
                if txt:
                    p_texts.append(txt)
                has_rev = has_rev or rev
        entry: dict[str, str] = {"id": eid, "text": "\n".join(p_texts).strip()}
        if item_tag == "comment":
            entry["author"] = elem.attrib.get(f"{_W}author") or elem.attrib.get("author") or "未知作者"
        items[eid] = entry
    return items, has_rev


def _extract_doc_snapshot(parts: dict[str, bytes]) -> dict[str, Any]:
    doc_root = parse_xml_safe(parts["word/document.xml"])
    body = doc_root.find(f"{_W}body")
    rels_map = _parse_rels_map(parts)

    paragraphs: list[str] = []
    tables: list[dict[str, Any]] = []
    sections: list[dict[str, Any]] = []
    has_revisions = False
    tbl_counter = 0

    if body is not None:
        for child in _iter_block_children(body):
            lname = _local_name(child.tag)
            if lname == "p":
                txt, rev = _extract_paragraph_text_with_revisions(child)
                paragraphs.append(txt)
                has_revisions = has_revisions or rev
                ppr = child.find(f"{_W}pPr")
                if ppr is not None:
                    sect_pr = ppr.find(f"{_W}sectPr")
                    if sect_pr is not None:
                        sec, srev = _extract_section_info(
                            sect_pr, len(sections), parts, rels_map
                        )
                        sections.append(sec)
                        has_revisions = has_revisions or srev
            elif lname == "tbl":
                tbl_counter += 1
                trev = _extract_table_recursive(child, f"表格{tbl_counter}", tables, depth=0)
                has_revisions = has_revisions or trev
            elif lname == "sectPr":
                sec, srev = _extract_section_info(
                    child, len(sections), parts, rels_map
                )
                sections.append(sec)
                has_revisions = has_revisions or srev

    footnotes, fn_rev = _extract_notes_map(parts, "word/footnotes.xml", "footnote")
    endnotes, en_rev = _extract_notes_map(parts, "word/endnotes.xml", "endnote")
    comments, cm_rev = _extract_notes_map(parts, "word/comments.xml", "comment")

    return {
        "paragraphs": paragraphs,
        "tables": tables,
        "sections": sections,
        "footnotes": footnotes,
        "endnotes": endnotes,
        "comments": comments,
        "has_revisions": has_revisions or fn_rev or en_rev or cm_rev,
    }


def _lis_indices(pairs: list[tuple[int, int]]) -> list[tuple[int, int]]:
    """按右侧下标求最长递增子序列（O(m log m)），用于 patience 锚点分块。"""
    if not pairs:
        return []
    tails: list[int] = []
    tail_pos: list[int] = []
    prev = [-1] * len(pairs)
    for i, (_li, ri) in enumerate(pairs):
        pos = bisect_left(tails, ri)
        if pos == len(tails):
            tails.append(ri)
            tail_pos.append(i)
        else:
            tails[pos] = ri
            tail_pos[pos] = i
        if pos > 0:
            prev[i] = tail_pos[pos - 1]
    res: list[tuple[int, int]] = []
    k = tail_pos[-1]
    while k != -1:
        res.append(pairs[k])
        k = prev[k]
    res.reverse()
    return res


def _diff_slice_to_changes(
    left_lines: list[str],
    right_lines: list[str],
    left_offset: int,
    right_offset: int,
) -> list[dict[str, Any]]:
    if not left_lines and not right_lines:
        return []
    if len(left_lines) * len(right_lines) > _LARGE_DIFF_PRODUCT_THRESHOLD:
        return [{
            "op": "replace",
            "left_index": left_offset + 1,
            "right_index": right_offset + 1,
            "left_text": "\n".join(left_lines[:50]),
            "right_text": "\n".join(right_lines[:50]),
            "truncated": True,
            "left_truncated_count": max(0, len(left_lines) - 50),
            "right_truncated_count": max(0, len(right_lines) - 50),
        }]
    sm = difflib.SequenceMatcher(a=left_lines, b=right_lines, autojunk=True)
    out: list[dict[str, Any]] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        if tag == "replace":
            out.append({
                "op": "replace",
                "left_index": left_offset + i1 + 1,
                "right_index": right_offset + j1 + 1,
                "left_text": "\n".join(left_lines[i1:i2]),
                "right_text": "\n".join(right_lines[j1:j2]),
            })
        elif tag == "delete":
            for idx in range(i1, i2):
                out.append({
                    "op": "delete",
                    "left_index": left_offset + idx + 1,
                    "right_index": None,
                    "left_text": left_lines[idx],
                    "right_text": "",
                })
        elif tag == "insert":
            for idx in range(j1, j2):
                out.append({
                    "op": "insert",
                    "left_index": None,
                    "right_index": right_offset + idx + 1,
                    "left_text": "",
                    "right_text": right_lines[idx],
                })
    return out


def _compute_paragraph_changes(
    left_lines: list[str],
    right_lines: list[str],
) -> list[dict[str, Any]]:
    """公共前后缀剥离 + 唯一行锚点分块 Diff（规避 20,000 段 O(n²) 退化）。"""
    prefix = 0
    min_len = min(len(left_lines), len(right_lines))
    while prefix < min_len and left_lines[prefix] == right_lines[prefix]:
        prefix += 1
    l_end = len(left_lines)
    r_end = len(right_lines)
    while (
        l_end > prefix
        and r_end > prefix
        and left_lines[l_end - 1] == right_lines[r_end - 1]
    ):
        l_end -= 1
        r_end -= 1
    if prefix == l_end and prefix == r_end:
        return []

    a_mid = left_lines[prefix:l_end]
    b_mid = right_lines[prefix:r_end]
    if len(a_mid) * len(b_mid) <= _LARGE_DIFF_PRODUCT_THRESHOLD:
        return _diff_slice_to_changes(a_mid, b_mid, prefix, prefix)

    # Patience 唯一行锚点切分
    left_counts = Counter(a_mid)
    right_counts = Counter(b_mid)
    right_pos = {
        line: idx for idx, line in enumerate(b_mid) if line and right_counts[line] == 1
    }
    anchors_raw = [
        (idx, right_pos[line])
        for idx, line in enumerate(a_mid)
        if line and left_counts[line] == 1 and line in right_pos
    ]
    anchors = _lis_indices(anchors_raw)
    if not anchors:
        return _diff_slice_to_changes(a_mid, b_mid, prefix, prefix)

    changes: list[dict[str, Any]] = []
    cur_l = 0
    cur_r = 0
    for al, ar in anchors:
        changes.extend(
            _diff_slice_to_changes(
                a_mid[cur_l:al], b_mid[cur_r:ar], prefix + cur_l, prefix + cur_r
            )
        )
        cur_l = al + 1
        cur_r = ar + 1
    changes.extend(
        _diff_slice_to_changes(
            a_mid[cur_l:], b_mid[cur_r:], prefix + cur_l, prefix + cur_r
        )
    )
    return changes


def _table_exact_key(tbl: dict[str, Any]) -> tuple[Any, ...]:
    rows = tbl.get("rows") or []
    return tuple(tuple(str(c) for c in r) for r in rows)


def _row_preview_text(row: list[str], *, max_len: int = 80) -> str:
    joined = " | ".join(c.strip().replace("\n", " ") for c in row if c and c.strip())
    return joined[:max_len]


def _diff_table_rows(
    l_rows: list[list[str]],
    r_rows: list[list[str]],
) -> tuple[list[dict[str, Any]], int, int, int, list[dict[str, Any]], list[dict[str, Any]]]:
    """按行精确锚点对齐后计算单元格与增删行差异，并保留增删行文本摘要避免漏检关键条款。"""
    l_keys = [tuple(str(c) for c in r) for r in l_rows]
    r_keys = [tuple(str(c) for c in r) for r in r_rows]
    prefix = 0
    min_len = min(len(l_keys), len(r_keys))
    while prefix < min_len and l_keys[prefix] == r_keys[prefix]:
        prefix += 1
    l_end = len(l_keys)
    r_end = len(r_keys)
    while l_end > prefix and r_end > prefix and l_keys[l_end - 1] == r_keys[r_end - 1]:
        l_end -= 1
        r_end -= 1

    cell_diffs: list[dict[str, Any]] = []
    total_cell_diffs = 0
    inserted_rows = 0
    deleted_rows = 0
    inserted_row_previews: list[dict[str, Any]] = []
    deleted_row_previews: list[dict[str, Any]] = []

    def _emit_row_pair_diff(li: int, ri: int) -> None:
        nonlocal total_cell_diffs
        lr = l_rows[li]
        rr = r_rows[ri]
        max_cols = max(len(lr), len(rr))
        for c_idx in range(max_cols):
            lv = lr[c_idx] if c_idx < len(lr) else ""
            rv = rr[c_idx] if c_idx < len(rr) else ""
            if lv != rv:
                total_cell_diffs += 1
                if len(cell_diffs) < _MAX_CELL_DIFFS_PER_TABLE:
                    cell_diffs.append({
                        "row": ri + 1,
                        "left_row": li + 1,
                        "col": c_idx + 1,
                        "left_text": lv[:80],
                        "right_text": rv[:80],
                    })

    def _record_deleted(start: int, end: int) -> None:
        nonlocal deleted_rows
        deleted_rows += end - start
        for idx in range(start, end):
            if len(deleted_row_previews) >= _MAX_ROW_PREVIEWS_PER_TABLE:
                break
            preview = _row_preview_text(l_rows[idx])
            if preview:
                deleted_row_previews.append({"row": idx + 1, "text": preview})

    def _record_inserted(start: int, end: int) -> None:
        nonlocal inserted_rows
        inserted_rows += end - start
        for idx in range(start, end):
            if len(inserted_row_previews) >= _MAX_ROW_PREVIEWS_PER_TABLE:
                break
            preview = _row_preview_text(r_rows[idx])
            if preview:
                inserted_row_previews.append({"row": idx + 1, "text": preview})

    sm = difflib.SequenceMatcher(a=l_keys[prefix:l_end], b=r_keys[prefix:r_end], autojunk=True)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        if tag == "replace":
            pair_count = min(i2 - i1, j2 - j1)
            for k in range(pair_count):
                _emit_row_pair_diff(prefix + i1 + k, prefix + j1 + k)
            if i2 - i1 > pair_count:
                _record_deleted(prefix + i1 + pair_count, prefix + i2)
            if j2 - j1 > pair_count:
                _record_inserted(prefix + j1 + pair_count, prefix + j2)
        elif tag == "delete":
            _record_deleted(prefix + i1, prefix + i2)
        elif tag == "insert":
            _record_inserted(prefix + j1, prefix + j2)

    return (
        cell_diffs,
        total_cell_diffs,
        inserted_rows,
        deleted_rows,
        inserted_row_previews,
        deleted_row_previews,
    )


def _align_table_group(
    left_group: list[dict[str, Any]],
    right_group: list[dict[str, Any]],
) -> list[tuple[int, dict[str, Any] | None, dict[str, Any] | None]]:
    """在同一层级内对齐左右表格（先精确内容匹配，再对未匹配片段按序配对）。"""
    if len(left_group) == len(right_group):
        return [(idx + 1, left_group[idx], right_group[idx]) for idx in range(len(left_group))]

    l_keys = [_table_exact_key(t) for t in left_group]
    r_keys = [_table_exact_key(t) for t in right_group]
    sm = difflib.SequenceMatcher(a=l_keys, b=r_keys, autojunk=False)
    pairs: list[tuple[int, dict[str, Any] | None, dict[str, Any] | None]] = []
    seq = 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                seq += 1
                pairs.append((seq, left_group[i1 + k], right_group[j1 + k]))
        elif tag == "replace":
            pair_count = min(i2 - i1, j2 - j1)
            for k in range(pair_count):
                seq += 1
                pairs.append((seq, left_group[i1 + k], right_group[j1 + k]))
            for k in range(pair_count, i2 - i1):
                seq += 1
                pairs.append((seq, left_group[i1 + k], None))
            for k in range(pair_count, j2 - j1):
                seq += 1
                pairs.append((seq, None, right_group[j1 + k]))
        elif tag == "delete":
            for k in range(i1, i2):
                seq += 1
                pairs.append((seq, left_group[k], None))
        elif tag == "insert":
            for k in range(j1, j2):
                seq += 1
                pairs.append((seq, None, right_group[k]))
    return pairs


def _diff_tables(
    left_tables: list[dict[str, Any]],
    right_tables: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    table_changes: list[dict[str, Any]] = []
    l_top = [t for t in left_tables if not t.get("depth")]
    r_top = [t for t in right_tables if not t.get("depth")]
    l_nested = [t for t in left_tables if t.get("depth")]
    r_nested = [t for t in right_tables if t.get("depth")]

    all_pairs = _align_table_group(l_top, r_top)
    top_count = len(all_pairs)
    for n_idx, lt, rt in _align_table_group(l_nested, r_nested):
        all_pairs.append((top_count + n_idx, lt, rt))

    for t_idx, lt, rt in all_pairs:
        if lt is not None and rt is not None and (
            _table_exact_key(lt) == _table_exact_key(rt)
            and lt.get("grid_span_count") == rt.get("grid_span_count")
            and lt.get("vmerge_count") == rt.get("vmerge_count")
        ):
            continue
        label = (lt or rt or {}).get("label") or f"表格{t_idx}"
        if lt is None:
            r_rows = (rt or {}).get("rows") or []
            r_previews = [
                {"row": idx + 1, "text": _row_preview_text(row)}
                for idx, row in enumerate(r_rows[:_MAX_ROW_PREVIEWS_PER_TABLE])
                if _row_preview_text(row)
            ]
            joined = " ".join(str(p["text"]) for p in r_previews)
            lvl, reason = classify_semantic_change_risk("", joined, "insert", joined)
            table_changes.append({
                "table_index": t_idx,
                "label": label,
                "summary": f"右侧新增（{len(r_rows)} 行）",
                "cell_diffs": [],
                "inserted_row_previews": r_previews,
                "deleted_row_previews": [],
                "risk_level": lvl,
                "risk_reason": reason,
            })
            continue
        if rt is None:
            l_rows = lt.get("rows") or []
            l_previews = [
                {"row": idx + 1, "text": _row_preview_text(row)}
                for idx, row in enumerate(l_rows[:_MAX_ROW_PREVIEWS_PER_TABLE])
                if _row_preview_text(row)
            ]
            joined = " ".join(str(p["text"]) for p in l_previews)
            lvl, reason = classify_semantic_change_risk(joined, "", "delete", joined)
            table_changes.append({
                "table_index": t_idx,
                "label": label,
                "summary": f"左侧被移除（{len(l_rows)} 行）",
                "cell_diffs": [],
                "inserted_row_previews": [],
                "deleted_row_previews": l_previews,
                "risk_level": lvl,
                "risk_reason": reason,
            })
            continue
        l_rows = lt.get("rows") or []
        r_rows = rt.get("rows") or []
        (
            cell_diffs,
            total_cell_diffs,
            inserted_rows,
            deleted_rows,
            inserted_row_previews,
            deleted_row_previews,
        ) = _diff_table_rows(l_rows, r_rows)
        sample = "；".join(
            f"R{d['row']}C{d['col']}「{d['left_text'][:20]}」→「{d['right_text'][:20]}」"
            for d in cell_diffs[:3]
        )
        suffix = f"（{sample}）" if sample else ""
        if total_cell_diffs > len(cell_diffs):
            suffix += f" 等共 {total_cell_diffs} 个单元格"
        row_op_parts: list[str] = []
        if inserted_rows:
            row_op_parts.append(f"新增 {inserted_rows} 行")
        if deleted_rows:
            row_op_parts.append(f"删除 {deleted_rows} 行")
        row_op_note = f"，{'、'.join(row_op_parts)}" if row_op_parts else ""
        merged_note = ""
        if (
            lt.get("grid_span_count") != rt.get("grid_span_count")
            or lt.get("vmerge_count") != rt.get("vmerge_count")
        ):
            merged_note = (
                f"，合并结构变化(gridSpan {lt.get('grid_span_count', 0)}→{rt.get('grid_span_count', 0)}"
                f"/vMerge {lt.get('vmerge_count', 0)}→{rt.get('vmerge_count', 0)})"
            )
        tbl_risk_rank = {"low": 0, "medium": 1, "high": 2}
        tbl_risk_level = "low"
        tbl_risk_reason = "表格结构或一般内容调整"
        tbl_highlight: dict[str, str] | None = None

        def _consider_tbl_risk(
            before: str, after: str, op_kind: str, target_hint: str, note: str
        ) -> None:
            nonlocal tbl_risk_level, tbl_risk_reason, tbl_highlight
            b_clean = _strip_revision_markers(before)
            a_clean = _strip_revision_markers(after)
            lvl, reason = classify_semantic_change_risk(
                b_clean, a_clean, op_kind, f"{b_clean} {a_clean}"
            )
            if tbl_risk_rank[lvl] > tbl_risk_rank[tbl_risk_level]:
                tbl_risk_level = lvl
                tbl_risk_reason = reason
                tbl_highlight = {
                    "target_text": target_hint,
                    "comment": note,
                }

        for d in cell_diffs:
            row_ctx = _row_preview_text(
                r_rows[d["row"] - 1] if 0 < d["row"] <= len(r_rows) else []
            )
            b_clean = _strip_revision_markers(d["left_text"])
            a_clean = _strip_revision_markers(d["right_text"])
            lvl, reason = classify_semantic_change_risk(
                b_clean, a_clean, "replace", f"{row_ctx} {b_clean} {a_clean}"
            )
            d["risk_level"] = lvl
            d["risk_reason"] = reason
            if tbl_risk_rank[lvl] > tbl_risk_rank[tbl_risk_level]:
                tbl_risk_level = lvl
                tbl_risk_reason = reason
                tbl_highlight = {
                    "target_text": _pick_comment_anchor_text(a_clean, b_clean),
                    "comment": (
                        f"【表格差异预警 · {reason}】{label} R{d['row']}C{d['col']} "
                        f"原「{b_clean[:30]}」改为「{a_clean[:40]}」，请复核确认。"
                    ),
                }
        for rp in inserted_row_previews:
            _consider_tbl_risk(
                "",
                rp["text"],
                "insert",
                _pick_comment_anchor_text(rp["text"]),
                f"【表格差异预警 · 关键行新增】{label} 第 {rp['row']} 行新增「{rp['text'][:40]}」，请复核确认。",
            )
        for rp in deleted_row_previews:
            _consider_tbl_risk(
                rp["text"],
                "",
                "delete",
                _pick_comment_anchor_text(rp["text"]),
                f"【表格差异预警 · 关键行删除】{label} 原第 {rp['row']} 行删除「{rp['text'][:40]}」，请复核确认。",
            )

        table_entry: dict[str, Any] = {
            "table_index": t_idx,
            "label": label,
            "summary": f"左 {len(l_rows)} 行 → 右 {len(r_rows)} 行{row_op_note}{merged_note}，变更 {total_cell_diffs} 格{suffix}",
            "cell_diffs": cell_diffs,
            "cell_diffs_truncated": total_cell_diffs > len(cell_diffs),
            "inserted_rows": inserted_rows,
            "deleted_rows": deleted_rows,
            "inserted_row_previews": inserted_row_previews,
            "deleted_row_previews": deleted_row_previews,
            "risk_level": tbl_risk_level,
            "risk_reason": tbl_risk_reason,
        }
        if tbl_highlight and tbl_highlight["target_text"]:
            table_entry["highlight_action"] = tbl_highlight
        table_changes.append(table_entry)
    return table_changes


def _diff_notes_map(
    left_map: dict[str, dict[str, str]],
    right_map: dict[str, dict[str, str]],
) -> list[dict[str, Any]]:
    """对比脚注/尾注/批注部件映射，输出新增/删除/修改条目。"""
    changes: list[dict[str, Any]] = []
    all_ids = sorted(
        set(left_map.keys()) | set(right_map.keys()),
        key=lambda x: (0, int(x)) if x.isdigit() else (1, x),
    )
    for eid in all_ids:
        lv = left_map.get(eid)
        rv = right_map.get(eid)
        if lv == rv:
            continue
        if lv is None and rv is not None:
            changes.append({
                "id": eid,
                "op": "insert",
                "author": rv.get("author", ""),
                "left_text": "",
                "right_text": rv.get("text", ""),
            })
        elif rv is None and lv is not None:
            changes.append({
                "id": eid,
                "op": "delete",
                "author": lv.get("author", ""),
                "left_text": lv.get("text", ""),
                "right_text": "",
            })
        elif lv is not None and rv is not None:
            changes.append({
                "id": eid,
                "op": "replace",
                "author": rv.get("author") or lv.get("author", ""),
                "left_text": lv.get("text", ""),
                "right_text": rv.get("text", ""),
            })
    return changes


def _describe_section_diff(
    ls: dict[str, Any] | None,
    rs: dict[str, Any] | None,
) -> tuple[str, list[str]]:
    """生成可读的节属性/页眉页脚差异描述，替代原始字典 repr。"""
    if ls is None:
        return "右侧新增分节", ["新增分节"]
    if rs is None:
        return "左侧分节被移除", ["移除分节"]
    diffs: list[str] = []
    type_labels = {"default": "默认", "first": "首页", "even": "偶数页"}
    for field_key, field_label in (("headers", "页眉"), ("footers", "页脚")):
        lm = ls.get(field_key) or {}
        rm = rs.get(field_key) or {}
        for ref_type in sorted(set(lm.keys()) | set(rm.keys())):
            lt = str(lm.get(ref_type) or "")
            rt = str(rm.get(ref_type) or "")
            if lt != rt:
                tlabel = type_labels.get(ref_type, ref_type)
                diffs.append(f"{tlabel}{field_label}：「{lt[:30]}」→「{rt[:30]}」")
    lp = ls.get("page_setup") or {}
    rp = rs.get("page_setup") or {}
    setup_labels = {
        "w": "页宽",
        "h": "页高",
        "orient": "纸张方向",
        "top": "上边距",
        "bottom": "下边距",
        "left": "左边距",
        "right": "右边距",
    }
    for k in sorted(set(lp.keys()) | set(rp.keys())):
        lv = str(lp.get(k) or "")
        rv = str(rp.get(k) or "")
        if lv != rv:
            diffs.append(f"{setup_labels.get(k, k)}：{lv or '默认'}→{rv or '默认'}")
    summary = "；".join(diffs) if diffs else "节属性存在差异"
    return summary, diffs


def _build_suggested_comment_actions(
    para_changes: list[dict[str, Any]],
    table_changes: list[dict[str, Any]] | None = None,
) -> list[dict[str, str]]:
    """基于高风险段落与表格差异自动生成建议原生批注动作（单行且不含修订展示标记）。"""
    actions: list[dict[str, str]] = []
    for item in para_changes:
        if item.get("risk_level") != "high":
            continue
        op = str(item.get("op") or "replace")
        left_clean = _strip_revision_markers(str(item.get("left_text") or "")).strip()
        right_clean = _strip_revision_markers(str(item.get("right_text") or "")).strip()
        reason = str(item.get("risk_reason") or "关键变动")
        if op == "replace":
            target_txt = _pick_comment_anchor_text(right_clean, left_clean)
            comment_txt = (
                f"【差异预警 · {reason}】原「{left_clean.replace(chr(10), ' ')[:30]}」"
                f"改为「{right_clean.replace(chr(10), ' ')[:40]}」，请复核确认。"
            )
        elif op == "insert":
            target_txt = _pick_comment_anchor_text(right_clean)
            comment_txt = (
                f"【差异预警 · {reason}】新增「{right_clean.replace(chr(10), ' ')[:40]}」，请复核确认。"
            )
        else:
            target_txt = _pick_comment_anchor_text(left_clean)
            comment_txt = (
                f"【差异预警 · {reason}】删除「{left_clean.replace(chr(10), ' ')[:40]}」，请复核确认。"
            )
        if target_txt:
            actions.append({
                "op": "add_comment",
                "target_text": target_txt,
                "comment": comment_txt,
            })
        if len(actions) >= _MAX_SUGGESTED_COMMENT_ACTIONS:
            return actions

    for titem in table_changes or []:
        if titem.get("risk_level") != "high":
            continue
        hl = titem.get("highlight_action")
        if not isinstance(hl, dict):
            continue
        target_txt = _pick_comment_anchor_text(str(hl.get("target_text") or ""))
        comment_txt = str(hl.get("comment") or "").strip()
        if target_txt and comment_txt:
            actions.append({
                "op": "add_comment",
                "target_text": target_txt,
                "comment": comment_txt,
            })
        if len(actions) >= _MAX_SUGGESTED_COMMENT_ACTIONS:
            break
    return actions


def _extract_inline_diff_snippet(left_text: str, right_text: str) -> str:
    """对长单段替换生成字符级差异窗口（含安全转义），便于快速定位改动点。"""
    if not left_text and not right_text:
        return ""
    if len(left_text) <= 80 and len(right_text) <= 80:
        return ""
    if len(left_text) * len(right_text) > 1_000_000:
        return ""
    sm = difflib.SequenceMatcher(a=left_text, b=right_text, autojunk=False)
    snippets: list[str] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        before_ctx = md_inline_safe(left_text[max(0, i1 - 8) : i1])
        after_ctx = md_inline_safe(left_text[i2 : min(len(left_text), i2 + 8)])
        del_part = md_inline_safe(left_text[i1:i2])
        ins_part = md_inline_safe(right_text[j1:j2])
        if tag == "replace":
            snippets.append(f"…{before_ctx}~~{del_part}~~**{ins_part}**{after_ctx}…")
        elif tag == "delete":
            snippets.append(f"…{before_ctx}~~{del_part}~~{after_ctx}…")
        elif tag == "insert":
            snippets.append(f"…{before_ctx}**{ins_part}**{after_ctx}…")
        if len(snippets) >= 3:
            break
    return " ｜ ".join(snippets)


def _render_markdown_report(
    left_name: str,
    right_name: str,
    changes: list[dict[str, Any]],
    table_changes: list[dict[str, Any]],
    section_changes: list[dict[str, Any]],
    degraded: bool,
    *,
    has_revisions: bool = False,
    risk_counts: dict[str, int] | None = None,
    footnote_changes: list[dict[str, Any]] | None = None,
    endnote_changes: list[dict[str, Any]] | None = None,
    comment_changes: list[dict[str, Any]] | None = None,
) -> str:
    fn_changes = footnote_changes or []
    en_changes = endnote_changes or []
    cm_changes = comment_changes or []
    lines = [
        f"# 双文档差异对比报告：{md_inline_safe(left_name)} ↔ {md_inline_safe(right_name)}",
        "",
        f"- 段落变更条目：{len(changes)}",
        f"- 表格结构/内容变更：{len(table_changes)}",
        f"- 节与页眉页脚变更：{len(section_changes)}",
    ]
    if fn_changes or en_changes or cm_changes:
        lines.append(
            f"- 附注与批注变更：脚注 {len(fn_changes)} ｜ 尾注 {len(en_changes)} ｜ 批注 {len(cm_changes)}"
        )
    if risk_counts:
        lines.append(
            f"- 风险分布：高风险 **{risk_counts.get('high', 0)}** ｜ 中风险 **{risk_counts.get('medium', 0)}** ｜ 一般调整 **{risk_counts.get('low', 0)}**"
        )
    if has_revisions:
        lines.append(
            "- **修订提示**：文档内包含未定稿修订标记，差异正文已以 `[+新增]` / `[-删除]` 标注。"
        )
    if degraded:
        lines.append(
            "- **版式提示**：未完成版式视觉对比（当前仅包含文本与结构级差异）。"
        )
    lines.append("")
    if (
        not changes
        and not table_changes
        and not section_changes
        and not fn_changes
        and not en_changes
        and not cm_changes
    ):
        lines.append("两份文档的段落、表格、页眉页脚、附注及批注结构完全一致。")
        return "\n".join(lines) + "\n"
    if changes:
        high_items = [c for c in changes if c.get("risk_level") == "high"]
        if high_items:
            lines.append("## 零、高风险差异预警")
            for item in high_items[:30]:
                reason = item.get("risk_reason") or "关键变动"
                loc = f"L{item['left_index']}→R{item['right_index']}" if item["op"] == "replace" else (
                    f"L{item['left_index']}" if item["op"] == "delete" else f"R{item['right_index']}"
                )
                snippet = item.get("inline_snippet") or (
                    f"`{md_inline_safe(str(item.get('left_text', '')))[:60]}` → `{md_inline_safe(str(item.get('right_text', '')))[:60]}`"
                )
                lines.append(f"- **[{reason}]** {loc}：{snippet}")
            lines.append("")
        lines.append("## 一、段落差异")
        for item in changes[:_MAX_MD_PARA_CHANGES]:
            tag = item["op"]
            lvl_tag = {"high": "高风险", "medium": "中风险", "low": "一般"}.get(
                str(item.get("risk_level") or "low"), "一般"
            )
            if tag == "replace":
                lines.append(
                    f"- **[修改 · {lvl_tag}]** L{item['left_index']} → R{item['right_index']}"
                )
                if item.get("inline_snippet"):
                    lines.append(f"  - 变更片段：{item['inline_snippet']}")
                lines.append(f"  - 原文：{md_inline_safe(item['left_text'])}")
                lines.append(f"  - 新文：{md_inline_safe(item['right_text'])}")
            elif tag == "delete":
                lines.append(
                    f"- **[删除 · {lvl_tag}]** L{item['left_index']}：{md_inline_safe(item['left_text'])}"
                )
            elif tag == "insert":
                lines.append(
                    f"- **[新增 · {lvl_tag}]** R{item['right_index']}：{md_inline_safe(item['right_text'])}"
                )
        if len(changes) > _MAX_MD_PARA_CHANGES:
            lines.append(
                f"\n> 已截断：仅展示前 {_MAX_MD_PARA_CHANGES}/{len(changes)} 条段落差异，完整明细见 diff_report.json。"
            )
        lines.append("")
    if table_changes:
        lines.append("## 二、表格差异")
        for item in table_changes[:_MAX_MD_TABLE_CHANGES]:
            label = item.get("label") or f"表格 {item['table_index']}"
            lvl_tag = {"high": "高风险", "medium": "中风险", "low": "一般"}.get(
                str(item.get("risk_level") or "low"), "一般"
            )
            lines.append(f"- **[{lvl_tag}]** {label}：{md_inline_safe(item['summary'])}")
            for rp in (item.get("deleted_row_previews") or [])[:3]:
                lines.append(f"  - 删除行 R{rp['row']}：{md_inline_safe(rp['text'])}")
            for rp in (item.get("inserted_row_previews") or [])[:3]:
                lines.append(f"  - 新增行 R{rp['row']}：{md_inline_safe(rp['text'])}")
        if len(table_changes) > _MAX_MD_TABLE_CHANGES:
            lines.append(
                f"\n> 已截断：仅展示前 {_MAX_MD_TABLE_CHANGES}/{len(table_changes)} 项表格差异，完整明细见 diff_report.json。"
            )
        lines.append("")
    if section_changes:
        lines.append("## 三、节与页眉页脚差异")
        for item in section_changes:
            lines.append(f"- 节 {item['section']}：{md_inline_safe(item['summary'])}")
        lines.append("")
    if fn_changes or en_changes or cm_changes:
        lines.append("## 四、脚注、尾注与批注差异")
        for label, subset in (
            ("脚注", fn_changes),
            ("尾注", en_changes),
            ("批注", cm_changes),
        ):
            for item in subset[:50]:
                author_note = f"（{md_inline_safe(item['author'])}）" if item.get("author") else ""
                op_zh = {"insert": "新增", "delete": "删除", "replace": "修改"}.get(
                    item["op"], item["op"]
                )
                if item["op"] == "replace":
                    body = f"「{md_inline_safe(item['left_text'])[:60]}」→「{md_inline_safe(item['right_text'])[:60]}」"
                elif item["op"] == "insert":
                    body = md_inline_safe(item["right_text"])[:100]
                else:
                    body = md_inline_safe(item["left_text"])[:100]
                lines.append(f"- **[{label}{op_zh}]** #{item['id']}{author_note}：{body}")
        lines.append("")
    return "\n".join(lines) + "\n"


def _normalize_ref_kind(raw: str | None) -> DocResourceRefKind:
    if raw and raw in _VALID_REF_KINDS:
        return raw  # type: ignore[return-value]
    return "local_path"


def diff_docx(
    left_path: Path | str,
    right_path: Path | str,
    out_dir: Path | str,
    *,
    render_pdf: bool = False,
    job_id: str = "diff-cli",
    executor: str = "cloud_sandbox",
    input_ref_kinds: Sequence[str] | None = None,
) -> WordJobResult:
    """执行两份 `.docx` 的文本与结构级差异对比（含修订文本感知），输出 `.json` 与 `.md` 报告。"""
    left = Path(left_path)
    right = Path(right_path)
    left_sha, err = validate_input_file(
        left, job_id=job_id, op="diff", executor=executor
    )
    if err is not None:
        return err
    right_sha, err = validate_input_file(
        right, job_id=job_id, op="diff", executor=executor
    )
    if err is not None:
        return err

    left_kind = _normalize_ref_kind(
        input_ref_kinds[0] if input_ref_kinds and len(input_ref_kinds) > 0 else None
    )
    right_kind = _normalize_ref_kind(
        input_ref_kinds[1] if input_ref_kinds and len(input_ref_kinds) > 1 else None
    )
    source_hashes = {"input_0": left_sha, "input_1": right_sha}
    source_digests = [
        SourceDigest(input_index=0, ref_kind=left_kind, sha256=left_sha),
        SourceDigest(input_index=1, ref_kind=right_kind, sha256=right_sha),
    ]

    for side in (left, right):
        magic_err = check_ooxml_container_format(
            side,
            job_id=job_id,
            op="diff",
            executor=executor,
            source_hashes=source_hashes,
            source_digests=source_digests,
        )
        if magic_err is not None:
            return magic_err

    left_parts, zip_err = _validate_and_read_ooxml_parts(
        left,
        job_id=job_id,
        executor=executor,
        source_hashes=source_hashes,
        source_digests=source_digests,
    )
    if zip_err is not None:
        return zip_err
    right_parts, zip_err = _validate_and_read_ooxml_parts(
        right,
        job_id=job_id,
        executor=executor,
        source_hashes=source_hashes,
        source_digests=source_digests,
    )
    if zip_err is not None:
        return zip_err

    try:
        left_snap = _extract_doc_snapshot(left_parts)
        right_snap = _extract_doc_snapshot(right_parts)
    except ValueError as exc:
        return make_blocked_result(
            job_id=job_id,
            op="diff",
            executor=executor,
            source_hashes=source_hashes,
            source_digests=source_digests,
            error_code="CORE_XML_SYNTAX_ERROR",
            error_message=f"文档 XML 损坏，无法完成差异对比：{exc}",
        )

    if (
        len(left_snap["paragraphs"]) > MAX_DIFF_PARAGRAPHS
        or len(right_snap["paragraphs"]) > MAX_DIFF_PARAGRAPHS
    ):
        return make_blocked_result(
            job_id=job_id,
            op="diff",
            executor=executor,
            source_hashes=source_hashes,
            source_digests=source_digests,
            error_code="DIFF_PARAGRAPH_LIMIT",
            error_message=f"单侧文档段落超过 {MAX_DIFF_PARAGRAPHS} 段上限，已拒绝全量对比",
        )

    para_changes = _compute_paragraph_changes(
        left_snap["paragraphs"], right_snap["paragraphs"]
    )
    for item in para_changes:
        left_clean = _strip_revision_markers(str(item.get("left_text") or ""))
        right_clean = _strip_revision_markers(str(item.get("right_text") or ""))
        lvl, reason = classify_semantic_change_risk(
            left_clean,
            right_clean,
            item.get("op", "replace"),
            f"{left_clean} {right_clean}",
        )
        item["risk_level"] = lvl
        item["risk_reason"] = reason
        if item.get("op") == "replace":
            snippet = _extract_inline_diff_snippet(left_clean, right_clean)
            if snippet:
                item["inline_snippet"] = snippet
    has_slice_truncation = any(bool(c.get("truncated")) for c in para_changes)
    table_changes = _diff_tables(left_snap["tables"], right_snap["tables"])
    risk_counts = count_risk_levels([*para_changes, *table_changes])
    suggested_comment_actions = _build_suggested_comment_actions(
        para_changes, table_changes
    )
    footnote_changes = _diff_notes_map(left_snap["footnotes"], right_snap["footnotes"])
    endnote_changes = _diff_notes_map(left_snap["endnotes"], right_snap["endnotes"])
    comment_changes = _diff_notes_map(left_snap["comments"], right_snap["comments"])

    section_changes: list[dict[str, Any]] = []
    max_secs = max(len(left_snap["sections"]), len(right_snap["sections"]))
    for s_idx in range(max_secs):
        ls = (
            left_snap["sections"][s_idx] if s_idx < len(left_snap["sections"]) else None
        )
        rs = (
            right_snap["sections"][s_idx]
            if s_idx < len(right_snap["sections"])
            else None
        )
        if ls != rs:
            sec_summary, sec_diffs = _describe_section_diff(ls, rs)
            section_changes.append({
                "section": s_idx + 1,
                "summary": sec_summary,
                "diffs": sec_diffs,
            })

    executed_layers: list[str] = ["structure"]
    degraded = True
    findings: list[WordFinding] = []
    if has_slice_truncation:
        findings.append(
            WordFinding(
                severity="warning",
                code="DIFF_SLICE_TRUNCATED",
                layer="structure",
                location=f"{left.name} vs {right.name}",
                message="存在超大无锚点差异片段，已按前 50 行截断展示，请缩小文档范围后复核。",
            )
        )
    has_revs = bool(left_snap["has_revisions"] or right_snap["has_revisions"])
    if has_revs:
        findings.append(
            WordFinding(
                severity="warning",
                code="UNRESOLVED_REVISIONS_PRESENT",
                layer="structure",
                location=f"{left.name} vs {right.name}",
                message="文档包含未定稿原生修订，差异文本已以 [+新增] / [-删除] 显式标注。",
            )
        )

    page_count_info: dict[str, Any] | None = None
    if render_pdf and executor != "local_client":
        from .sandbox_postprocess import count_pages

        lp = count_pages(left, out_dir=out_dir)
        rp = count_pages(right, out_dir=out_dir)
        if lp is not None and rp is not None:
            page_count_info = {
                "left_pages": lp,
                "right_pages": rp,
                "equal": lp == rp,
            }
            findings.append(
                WordFinding(
                    severity="info",
                    code="PAGE_COUNT_ONLY",
                    layer="render",
                    location=f"{left.name} vs {right.name}",
                    message=f"已完成 PDF 页数统计（左 {lp} 页 / 右 {rp} 页），尚未执行页面像素与版式视觉差异对比；页数一致不代表版式一致。",
                )
            )
        else:
            findings.append(
                WordFinding(
                    severity="warning",
                    code="PDF_RENDER_UNAVAILABLE",
                    layer="render",
                    location=f"{left.name} vs {right.name}",
                    message="未完成版式视觉对比（渲染组件不可用）",
                )
            )

    target_dir = Path(out_dir)
    target_dir.mkdir(parents=True, exist_ok=True)
    report_payload = {
        "left": {
            "filename": left.name,
            "sha256": left_sha,
            "paragraph_count": len(left_snap["paragraphs"]),
            "has_revisions": left_snap["has_revisions"],
        },
        "right": {
            "filename": right.name,
            "sha256": right_sha,
            "paragraph_count": len(right_snap["paragraphs"]),
            "has_revisions": right_snap["has_revisions"],
        },
        "paragraph_changes": para_changes,
        "risk_counts": risk_counts,
        "suggested_comment_actions": suggested_comment_actions,
        "table_changes": table_changes,
        "section_changes": section_changes,
        "footnote_changes": footnote_changes,
        "endnote_changes": endnote_changes,
        "comment_changes": comment_changes,
        "diff_truncated": has_slice_truncation,
        "page_count": page_count_info,
        "degraded": degraded,
        "tool_version": __version__,
    }
    json_path = target_dir / "diff_report.json"
    atomic_write_bytes(
        json_path,
        json.dumps(report_payload, ensure_ascii=False, indent=2).encode("utf-8"),
    )
    md_text = _render_markdown_report(
        left.name,
        right.name,
        para_changes,
        table_changes,
        section_changes,
        degraded,
        has_revisions=has_revs,
        risk_counts=risk_counts,
        footnote_changes=footnote_changes,
        endnote_changes=endnote_changes,
        comment_changes=comment_changes,
    )
    md_path = target_dir / "diff_report.md"
    atomic_write_bytes(md_path, md_text.encode("utf-8"))

    is_identical = not (
        para_changes
        or table_changes
        or section_changes
        or footnote_changes
        or endnote_changes
        or comment_changes
    )
    return WordJobResult(
        job_id=job_id,
        op="diff",
        status="ok",
        completeness="complete",
        executor=executor,  # type: ignore[arg-type]
        executed_layers=executed_layers,  # type: ignore[arg-type]
        degraded=degraded,
        source_hashes=source_hashes,
        source_digests=source_digests,
        findings=findings,
        artifacts=[
            WordArtifactMeta(
                role="diff_report",
                filename="diff_report.json",
                sha256=compute_file_sha256(json_path),
                byte_size=json_path.stat().st_size,
            ),
            WordArtifactMeta(
                role="diff_report_markdown",
                filename="diff_report.md",
                sha256=compute_file_sha256(md_path),
                byte_size=md_path.stat().st_size,
            ),
        ],
        summary={
            "paragraph_change_count": len(para_changes),
            "paragraph_changes_truncated": len(para_changes) > _MAX_MD_PARA_CHANGES,
            "diff_truncated": has_slice_truncation,
            "table_change_count": len(table_changes),
            "table_changes_truncated": len(table_changes) > _MAX_MD_TABLE_CHANGES,
            "section_change_count": len(section_changes),
            "footnote_change_count": len(footnote_changes),
            "endnote_change_count": len(endnote_changes),
            "comment_change_count": len(comment_changes),
            "risk_counts": risk_counts,
            "suggested_comment_actions": suggested_comment_actions,
            "left_has_revisions": left_snap["has_revisions"],
            "right_has_revisions": right_snap["has_revisions"],
            "is_identical": is_identical,
            "markdown_preview": md_text[:_PREVIEW_MAX_CHARS],
            "markdown_preview_truncated": len(md_text) > _PREVIEW_MAX_CHARS,
            "page_count": page_count_info,
        },
        tool_version=__version__,
    )


__all__ = ["MAX_DIFF_PARAGRAPHS", "diff_docx"]
