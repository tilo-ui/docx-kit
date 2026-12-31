"""docx_kit.docx_revisions — Word 原生修订与批注解析及受控定稿副本生成。

职责：
  1. 解析 `w:ins`/`w:del`/`w:moveFrom`/`w:moveTo`/范围标记、格式与表格修订
     （`w:rPrChange`/`w:pPrChange`/`w:sectPrChange`/`w:tblPrChange`/`w:trPrChange`/`w:tcPrChange`/`w:tblGridChange`/`w:numberingChange`、`w:cellIns`/`w:cellDel`/`w:cellMerge`）
     及 `word/comments.xml`（含 `commentsExtended.xml` 回复线程）；
  2. Fail-Closed：单遍流式 ZIP 安全校验并缓存 XML 部件，扫描 `word/*.xml` 中任何未知 `*Change` 或扩展命名空间修订元素，
     命中即产出 `blocking/REVISION_KIND_UNSUPPORTED`，`comments*.xml` 解析失败阻断为 `CORE_XML_SYNTAX_ERROR`；
  3. 受控定稿：支持 `accept_all` / `reject_all` / `by_author` / `by_revision_id` 与显式 `action`（`accept`/`reject`）；
     两阶段移除祖先 `<w:tr>`/`<w:tc>` 与还原 `*PrChange` 旧属性，避免跳过紧邻行/单元格或同级属性修订；
     全量策略写出前复检零残留，原件只读不变。
"""

from __future__ import annotations

import os
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Literal, Sequence

from lxml import etree

from . import __version__
from ._word_ops_common import (
    build_source_digests,
    check_ooxml_container_format,
    make_blocked_result,
    parse_xml_safe,
    read_zip_member_bounded,
    validate_input_file,
)
from ._word_semantics import count_risk_levels, extract_semantic_changes
from .docx_template_norm import (
    MAX_SINGLE_XML_BYTES,
    MAX_ZIP_ENTRIES,
    MAX_ZIP_UNCOMPRESSED_BYTES,
    compute_file_sha256,
)
from .word_ops_types import (
    RevisionResolveStrategy,
    WordArtifactMeta,
    WordFinding,
    WordJobResult,
)

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W = f"{{{_W_NS}}}"
_W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml"
_W15 = f"{{{_W15_NS}}}"

_EXTENDED_REVISION_NAMESPACES: frozenset[str] = frozenset({
    "http://schemas.microsoft.com/office/word/2010/wordml",
    _W15_NS,
    "http://schemas.microsoft.com/office/word/2015/wordml/symex",
    "http://schemas.microsoft.com/office/word/2016/wordml/cid",
    "http://schemas.microsoft.com/office/word/2018/wordml/cex",
    "http://schemas.microsoft.com/office/word/2018/wordml",
    "http://schemas.microsoft.com/office/word/2020/wordml",
    "http://schemas.microsoft.com/office/word/2023/wordml/word16du",
})

_SKIP_REVISION_XML_PARTS: frozenset[str] = frozenset({
    "word/styles.xml",
    "word/fontTable.xml",
    "word/settings.xml",
    "word/theme/theme1.xml",
})

_MAX_REVISIONS_RETURNED = 500
_MAX_COMMENTS_RETURNED = 200

KNOWN_REVISION_TAGS: frozenset[str] = frozenset({
    "ins",
    "del",
    "moveFrom",
    "moveTo",
    "moveFromRangeStart",
    "moveFromRangeEnd",
    "moveToRangeStart",
    "moveToRangeEnd",
    "rPrChange",
    "pPrChange",
    "sectPrChange",
    "tblPrChange",
    "trPrChange",
    "tcPrChange",
    "tblGridChange",
    "numberingChange",
    "cellIns",
    "cellDel",
    "cellMerge",
})
_CHANGE_ELEMENT_SUFFIX = "Change"
_UNKNOWN_REVISION_PREFIXES = (
    "customXmlInsRange",
    "customXmlDelRange",
    "customXmlMove",
    "insRange",
    "delRange",
    "moveFromRange",
    "moveToRange",
)
_EXTENDED_UNKNOWN_TOKENS = (
    "Change",
    "InsRange",
    "DelRange",
    "MoveFrom",
    "MoveTo",
    "CellIns",
    "CellDel",
    "CellMerge",
)
_RANGE_TAGS = frozenset({
    "moveFromRangeStart",
    "moveFromRangeEnd",
    "moveToRangeStart",
    "moveToRangeEnd",
})
_PROP_CHANGE_MAP = {
    "rPrChange": "rPr",
    "pPrChange": "pPr",
    "sectPrChange": "sectPr",
    "tblPrChange": "tblPr",
    "trPrChange": "trPr",
    "tcPrChange": "tcPr",
    "tblGridChange": "tblGrid",
}
_OTHER_PROP_CHANGES = frozenset({"numberingChange", "cellIns", "cellDel", "cellMerge"})


def _local_name(tag: Any) -> str:
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _namespace_of(tag: Any) -> str:
    if not isinstance(tag, str) or not tag.startswith("{"):
        return ""
    end = tag.find("}")
    return tag[1:end] if end > 1 else ""


def _collect_text(elem: Any) -> str:
    parts: list[str] = []
    for node in elem.iter():
        lname = _local_name(node.tag)
        if lname in ("t", "delText") and node.text:
            parts.append(node.text)
    return "".join(parts)


def _attr(elem: Any, name: str) -> str:
    return elem.attrib.get(f"{_W}{name}") or elem.attrib.get(name) or ""


def _is_heading_paragraph(p_elem: Any) -> bool:
    ppr = p_elem.find(f"{_W}pPr")
    if ppr is None:
        return False
    pstyle = ppr.find(f"{_W}pStyle")
    if pstyle is not None:
        val = (pstyle.attrib.get(f"{_W}val") or "").lower()
        if val.startswith("heading") or val.startswith("标题") or val in ("title", "subtitle"):
            return True
    outline = ppr.find(f"{_W}outlineLvl")
    return outline is not None


def _is_revision_xml_part(name: str) -> bool:
    return (
        name.startswith("word/")
        and name.endswith(".xml")
        and name not in _SKIP_REVISION_XML_PARTS
    )


def _validate_and_cache_zip_parts(
    path: Path,
    *,
    job_id: str,
    op: str,
    executor: str,
    source_hashes: dict[str, str],
) -> tuple[dict[str, bytes], list[tuple[zipfile.ZipInfo, bytes | None]], WordJobResult | None]:
    """单遍打开 ZIP 完成安全限长校验，并缓存 `word/*.xml` 字节供后续扫描与写副本复用。"""
    xml_cache: dict[str, bytes] = {}
    member_entries: list[tuple[zipfile.ZipInfo, bytes | None]] = []
    try:
        with zipfile.ZipFile(path, "r") as zf:
            infos = zf.infolist()
            if len(infos) > MAX_ZIP_ENTRIES:
                return {}, [], make_blocked_result(
                    job_id=job_id,
                    op=op,
                    executor=executor,
                    source_hashes=source_hashes,
                    error_code="ZIP_ENTRY_LIMIT",
                    error_message=f"压缩包条目数超出 {MAX_ZIP_ENTRIES} 安全上限",
                )
            total_actual = 0
            for info in infos:
                if info.is_dir():
                    member_entries.append((info, None))
                    continue
                if info.compress_size > 0 and info.file_size / info.compress_size > 100:
                    return {}, [], make_blocked_result(
                        job_id=job_id,
                        op=op,
                        executor=executor,
                        source_hashes=source_hashes,
                        error_code="ZIP_BOMB_SUSPECTED",
                        error_message=f"检测到异常高压缩比条目: {info.filename}",
                    )
                is_xml = info.filename.lower().endswith(".xml")
                member_limit = MAX_SINGLE_XML_BYTES if is_xml else MAX_ZIP_UNCOMPRESSED_BYTES
                remaining = MAX_ZIP_UNCOMPRESSED_BYTES - total_actual
                cap = min(member_limit, remaining)
                if cap < 0:
                    return {}, [], make_blocked_result(
                        job_id=job_id,
                        op=op,
                        executor=executor,
                        source_hashes=source_hashes,
                        error_code="ZIP_UNCOMPRESSED_LIMIT",
                        error_message="压缩包实际解压总量超过 300 MiB 安全上限",
                    )
                try:
                    data = read_zip_member_bounded(zf, info, max_bytes=cap)
                except ValueError as exc:
                    code = "XML_PART_TOO_LARGE" if is_xml else "ZIP_UNCOMPRESSED_LIMIT"
                    return {}, [], make_blocked_result(
                        job_id=job_id,
                        op=op,
                        executor=executor,
                        source_hashes=source_hashes,
                        error_code=code,
                        error_message=str(exc),
                    )
                total_actual += len(data)
                if _is_revision_xml_part(info.filename):
                    xml_cache[info.filename] = data
                member_entries.append((info, data if _is_revision_xml_part(info.filename) else None))
    except (zipfile.BadZipFile, OSError, RuntimeError, EOFError) as exc:
        return {}, [], make_blocked_result(
            job_id=job_id,
            op=op,
            executor=executor,
            source_hashes=source_hashes,
            error_code="ZIP_CORRUPT",
            error_message=f"文件不是有效的 OOXML/ZIP 容器: {exc}",
        )
    return xml_cache, member_entries, None


def _parse_comments(
    xml_cache: dict[str, bytes],
    corrupt_parts: list[dict[str, str]],
) -> list[dict[str, Any]]:
    """解析 `word/comments.xml` 与 `word/commentsExtended.xml`；任一部件损坏均写入 `corrupt_parts` 阻断。"""
    if "word/comments.xml" not in xml_cache:
        return []
    parent_map: dict[str, str] = {}
    if "word/commentsExtended.xml" in xml_cache:
        try:
            ext_root = parse_xml_safe(xml_cache["word/commentsExtended.xml"])
            for node in ext_root.iter():
                if _local_name(node.tag) == "commentEx":
                    para_id = node.attrib.get(f"{_W15}paraId") or ""
                    parent_para_id = node.attrib.get(f"{_W15}paraIdParent") or ""
                    if para_id and parent_para_id:
                        parent_map[para_id] = parent_para_id
        except ValueError as exc:
            corrupt_parts.append({"part": "word/commentsExtended.xml", "error": str(exc)})

    comments: list[dict[str, Any]] = []
    try:
        root = parse_xml_safe(xml_cache["word/comments.xml"])
    except ValueError as exc:
        corrupt_parts.append({"part": "word/comments.xml", "error": str(exc)})
        return comments

    for node in root.iter():
        if _local_name(node.tag) != "comment":
            continue
        cid = _attr(node, "id")
        para_id = ""
        for p in node.iter():
            if _local_name(p.tag) == "p":
                para_id = (
                    p.attrib.get(f"{_W15}paraId") or p.attrib.get(f"{_W}rsidR") or ""
                )
                if para_id:
                    break
        comments.append({
            "comment_id": cid,
            "author": _attr(node, "author") or "未知作者",
            "date": _attr(node, "date") or "",
            "text": _collect_text(node).strip(),
            "parent_para_id": parent_map.get(para_id) if para_id else None,
        })
    return comments


def _is_unsupported_revision_element(tag: str, lname: str) -> bool:
    if lname in KNOWN_REVISION_TAGS:
        return False
    ns = _namespace_of(tag)
    if ns == _W_NS:
        return lname.endswith(_CHANGE_ELEMENT_SUFFIX) or lname.startswith(
            _UNKNOWN_REVISION_PREFIXES
        )
    if ns in _EXTENDED_REVISION_NAMESPACES:
        return any(tok in lname for tok in _EXTENDED_UNKNOWN_TOKENS)
    return False


def _scan_part_revisions(
    name: str,
    raw_xml: bytes,
) -> tuple[list[dict[str, Any]], list[dict[str, str]], dict[str, str] | None]:
    try:
        root = parse_xml_safe(raw_xml)
    except ValueError as exc:
        return [], [], {"part": name, "error": str(exc)}

    revisions: list[dict[str, Any]] = []
    unsupported: list[dict[str, str]] = []
    state = {"p_idx": 0, "tbl_idx": 0, "section": ""}

    def _visit(elem: Any, tbl_ctx: tuple[int, int, int] | None) -> None:
        if not isinstance(elem.tag, str):
            return
        lname = _local_name(elem.tag)
        next_ctx = tbl_ctx

        if lname == "tbl":
            state["tbl_idx"] += 1
            next_ctx = (state["tbl_idx"], 0, 0)
        elif lname == "tr" and tbl_ctx is not None:
            next_ctx = (tbl_ctx[0], tbl_ctx[1] + 1, 0)
        elif lname == "tc" and tbl_ctx is not None:
            next_ctx = (tbl_ctx[0], tbl_ctx[1], tbl_ctx[2] + 1)
        elif lname == "p":
            state["p_idx"] += 1
            if _is_heading_paragraph(elem):
                heading = _collect_text(elem).strip()[:60]
                if heading:
                    state["section"] = heading

        if next_ctx is not None and next_ctx[1] > 0:
            col_part = f"c[{next_ctx[2]}]" if next_ctx[2] > 0 else ""
            loc = f"{name}#tbl[{next_ctx[0]}]r[{next_ctx[1]}]{col_part}"
        else:
            loc = f"{name}#p[{state['p_idx']}]"

        if lname in KNOWN_REVISION_TAGS:
            if lname not in _RANGE_TAGS:
                item: dict[str, Any] = {
                    "revision_id": _attr(elem, "id"),
                    "kind": lname,
                    "author": _attr(elem, "author") or "未知作者",
                    "date": _attr(elem, "date") or "",
                    "location": loc,
                    "text_preview": _collect_text(elem).strip()[:120],
                }
                if state["section"]:
                    item["section_title"] = state["section"]
                revisions.append(item)
        elif _is_unsupported_revision_element(elem.tag, lname):
            unsupported.append({"part": name, "tag": lname, "location": loc})

        for child in elem:
            _visit(child, next_ctx)

    _visit(root, None)
    return revisions, unsupported, None


def _scan_revisions_and_unknown(
    xml_cache: dict[str, bytes],
) -> tuple[list[dict[str, Any]], list[dict[str, str]], list[dict[str, str]]]:
    revisions: list[dict[str, Any]] = []
    unsupported: list[dict[str, str]] = []
    corrupt_parts: list[dict[str, str]] = []
    for name in sorted(xml_cache.keys()):
        part_revs, part_unsup, part_err = _scan_part_revisions(name, xml_cache[name])
        if part_err is not None:
            corrupt_parts.append(part_err)
            continue
        revisions.extend(part_revs)
        unsupported.extend(part_unsup)
    return revisions, unsupported, corrupt_parts


def _build_inspect_summary(
    revisions: list[dict[str, Any]],
    comments: list[dict[str, Any]],
    by_author: dict[str, int],
    by_kind: dict[str, int],
    *,
    semantic_changes: list[dict[str, Any]] | None = None,
    unsupported_count: int = 0,
    corrupt_part_count: int = 0,
) -> dict[str, Any]:
    sem_list = semantic_changes if semantic_changes is not None else []
    summary: dict[str, Any] = {
        "revision_count": len(revisions),
        "revisions_total": len(revisions),
        "revisions_truncated": len(revisions) > _MAX_REVISIONS_RETURNED,
        "comment_count": len(comments),
        "comments_total": len(comments),
        "comments_truncated": len(comments) > _MAX_COMMENTS_RETURNED,
        "by_author": by_author,
        "by_kind": by_kind,
        "revisions": revisions[:_MAX_REVISIONS_RETURNED],
        "comments": comments[:_MAX_COMMENTS_RETURNED],
        "semantic_change_count": len(sem_list),
        "semantic_changes_truncated": len(sem_list) > _MAX_REVISIONS_RETURNED,
        "semantic_changes": sem_list[:_MAX_REVISIONS_RETURNED],
        "risk_counts": count_risk_levels(sem_list),
        "unsupported_count": unsupported_count,
    }
    if corrupt_part_count:
        summary["corrupt_part_count"] = corrupt_part_count
    return summary


def inspect_revisions(
    docx_path: Path | str,
    *,
    job_id: str = "revisions-inspect",
    executor: str = "cloud_sandbox",
) -> WordJobResult:
    """只读提取 `.docx` 原生修订与批注，遇未知修订元素或损坏部件按 Fail-Closed 阻断。"""
    path = Path(docx_path)
    src_sha, err = validate_input_file(
        path, job_id=job_id, op="revisions_inspect", executor=executor
    )
    if err is not None:
        return err
    source_hashes, source_digests = build_source_digests([src_sha])
    magic_err = check_ooxml_container_format(
        path,
        job_id=job_id,
        op="revisions_inspect",
        executor=executor,
        source_hashes=source_hashes,
        source_digests=source_digests,
    )
    if magic_err is not None:
        return magic_err
    xml_cache, _, zip_err = _validate_and_cache_zip_parts(
        path,
        job_id=job_id,
        op="revisions_inspect",
        executor=executor,
        source_hashes=source_hashes,
    )
    if zip_err is not None:
        return zip_err

    return _inspect_from_cache(
        xml_cache=xml_cache,
        job_id=job_id,
        executor=executor,
        source_hashes=source_hashes,
        source_digests=source_digests,
    )


def _inspect_from_cache(
    *,
    xml_cache: dict[str, bytes],
    job_id: str,
    executor: str,
    source_hashes: dict[str, str],
    source_digests: list[Any],
) -> WordJobResult:
    revisions, unsupported, corrupt_parts = _scan_revisions_and_unknown(xml_cache)
    comments = _parse_comments(xml_cache, corrupt_parts)
    semantic_changes = extract_semantic_changes(xml_cache) if not corrupt_parts else []

    by_author: dict[str, int] = {}
    by_kind: dict[str, int] = {}
    for rev in revisions:
        by_author[rev["author"]] = by_author.get(rev["author"], 0) + 1
        by_kind[rev["kind"]] = by_kind.get(rev["kind"], 0) + 1

    findings: list[WordFinding] = [
        WordFinding(
            severity="blocking",
            code="CORE_XML_SYNTAX_ERROR",
            layer="structure",
            location=cp["part"],
            target=cp["part"],
            message=f"XML 部件损坏，无法保证修订完整性：{cp['error']}",
        )
        for cp in corrupt_parts
    ] + [
        WordFinding(
            severity="blocking",
            code="REVISION_KIND_UNSUPPORTED",
            layer="structure",
            location=bad["location"],
            target=bad["part"],
            message=f"检测到暂不支持的修订元素 w:{bad['tag']}，已停止自动定稿",
        )
        for bad in unsupported
    ]
    summary = _build_inspect_summary(
        revisions,
        comments,
        by_author,
        by_kind,
        semantic_changes=semantic_changes,
        unsupported_count=len(unsupported),
        corrupt_part_count=len(corrupt_parts),
    )
    if corrupt_parts:
        return make_blocked_result(
            job_id=job_id,
            op="revisions_inspect",
            executor=executor,
            source_hashes=source_hashes,
            source_digests=source_digests,
            findings=findings,
            summary=summary,
            error_code="CORE_XML_SYNTAX_ERROR",
            error_message="文档存在损坏 XML 部件，已停止解析以防静默遗漏修订",
        )
    if unsupported:
        return make_blocked_result(
            job_id=job_id,
            op="revisions_inspect",
            executor=executor,
            source_hashes=source_hashes,
            source_digests=source_digests,
            findings=findings,
            summary=summary,
            error_code="REVISION_KIND_UNSUPPORTED",
            error_message="存在不支持的修订元素，无法完整解析",
        )

    return WordJobResult(
        job_id=job_id,
        op="revisions_inspect",
        status="ok",
        completeness="complete",
        executor=executor,  # type: ignore[arg-type]
        executed_layers=["structure"],
        source_hashes=source_hashes,
        source_digests=source_digests,
        findings=findings,
        summary=summary,
        tool_version=__version__,
    )


def _should_apply(
    elem: Any,
    strategy: RevisionResolveStrategy,
    authors: set[str],
    revision_ids: set[str],
) -> bool:
    if strategy in ("accept_all", "reject_all"):
        return True
    if strategy == "by_author":
        return (_attr(elem, "author") or "未知作者") in authors
    if strategy == "by_revision_id":
        return _attr(elem, "id") in revision_ids
    return False


def _is_paragraph_mark_rpr(elem: Any) -> bool:
    """判断元素是否为段落标记的运行属性 `w:pPr/w:rPr`（其下的 ins/del 修订作用于段落标记本身）。

    Args:
        elem: 修订元素的直接父节点。

    Returns:
        bool: 父节点为 `w:rPr` 且其父为 `w:pPr` 时为 True。
    """
    if not isinstance(getattr(elem, "tag", None), str) or _local_name(elem.tag) != "rPr":
        return False
    owner = elem.getparent()
    return (
        owner is not None
        and isinstance(owner.tag, str)
        and _local_name(owner.tag) == "pPr"
    )


def _find_ancestor_tag(elem: Any, tag_local: str) -> Any:
    cur = elem
    while cur is not None:
        if isinstance(cur.tag, str) and _local_name(cur.tag) == tag_local:
            return cur
        cur = cur.getparent()
    return None


def _restore_old_props(change_elem: Any, prop_parent: Any) -> None:
    """拒绝格式修订：用 `*PrChange/w:*Pr` 中保存的旧属性节点替换现行属性。"""
    expected_tag = f"{_W}{_PROP_CHANGE_MAP[_local_name(change_elem.tag)]}"
    old_props = change_elem.find(expected_tag)
    grandparent = prop_parent.getparent()
    if old_props is None or grandparent is None:
        if change_elem.getparent() is prop_parent:
            prop_parent.remove(change_elem)
        return
    idx = list(grandparent).index(prop_parent)
    old_copy = etree.fromstring(etree.tostring(old_props))
    grandparent.remove(prop_parent)
    grandparent.insert(idx, old_copy)


def _prune_empty_tables(tables_to_check: list[Any]) -> None:
    seen: set[int] = set()
    for tbl in tables_to_check:
        if id(tbl) in seen:
            continue
        seen.add(id(tbl))
        if tbl.getparent() is None:
            continue
        has_row = any(
            isinstance(c.tag, str) and _local_name(c.tag) == "tr" for c in tbl
        )
        if not has_row:
            tbl.getparent().remove(tbl)


def _transform_xml_revisions(
    xml_bytes: bytes,
    *,
    strategy: RevisionResolveStrategy,
    accept_mode: bool,
    authors: set[str],
    revision_ids: set[str],
) -> tuple[bytes, int]:
    """在 XML 树上接受或拒绝匹配的修订节点；祖先 `tr`/`tc` 删除与属性还原采用两阶段防跳过。"""
    root = parse_xml_safe(xml_bytes)
    changed = 0
    matched_ids: set[str] = set()
    ancestors_to_remove: list[Any] = []
    prop_restores: list[tuple[Any, Any]] = []

    def _walk(parent: Any) -> None:
        nonlocal changed
        idx = 0
        while idx < len(parent):
            child = parent[idx]
            if not isinstance(child.tag, str):
                idx += 1
                continue
            lname = _local_name(child.tag)
            if lname in _RANGE_TAGS:
                idx += 1
                continue
            if lname in ("ins", "moveTo"):
                if _should_apply(child, strategy, authors, revision_ids):
                    rev_id = _attr(child, "id")
                    if rev_id:
                        matched_ids.add(rev_id)
                    if not accept_mode and _is_paragraph_mark_rpr(parent):
                        raise ValueError(
                            "REVISION_KIND_UNSUPPORTED: 暂不支持自动拒绝段落标记插入（需合并段落），请在 Word/WPS 中定稿"
                        )
                    if _local_name(parent.tag) == "trPr" and lname == "ins":
                        if not accept_mode:
                            tr = _find_ancestor_tag(parent, "tr")
                            if tr is not None:
                                ancestors_to_remove.append(tr)
                                changed += 1
                                idx += 1
                                continue
                        parent.remove(child)
                        changed += 1
                        continue
                    _walk(child)
                    children = list(child)
                    parent.remove(child)
                    if accept_mode:
                        for offset, grand in enumerate(children):
                            parent.insert(idx + offset, grand)
                        idx += len(children)
                    changed += 1
                    continue
            elif lname in ("del", "moveFrom"):
                if _should_apply(child, strategy, authors, revision_ids):
                    rev_id = _attr(child, "id")
                    if rev_id:
                        matched_ids.add(rev_id)
                    if accept_mode and _is_paragraph_mark_rpr(parent):
                        raise ValueError(
                            "REVISION_KIND_UNSUPPORTED: 暂不支持自动接受段落标记删除（需合并段落），请在 Word/WPS 中定稿"
                        )
                    if _local_name(parent.tag) == "trPr" and lname == "del":
                        if accept_mode:
                            tr = _find_ancestor_tag(parent, "tr")
                            if tr is not None:
                                ancestors_to_remove.append(tr)
                                changed += 1
                                idx += 1
                                continue
                        parent.remove(child)
                        changed += 1
                        continue
                    _walk(child)
                    children = list(child)
                    parent.remove(child)
                    if not accept_mode:
                        for offset, grand in enumerate(children):
                            for gnode in grand.iter():
                                if isinstance(gnode.tag, str):
                                    gname = _local_name(gnode.tag)
                                    if gname == "delText":
                                        gnode.tag = f"{_W}t"
                                    elif gname == "delInstrText":
                                        gnode.tag = f"{_W}instrText"
                            parent.insert(idx + offset, grand)
                        idx += len(children)
                    changed += 1
                    continue
            elif lname in _PROP_CHANGE_MAP:
                if _should_apply(child, strategy, authors, revision_ids):
                    rev_id = _attr(child, "id")
                    if rev_id:
                        matched_ids.add(rev_id)
                    if accept_mode:
                        parent.remove(child)
                        changed += 1
                        continue
                    prop_restores.append((child, parent))
                    changed += 1
                    idx += 1
                    continue
            elif lname in _OTHER_PROP_CHANGES:
                if _should_apply(child, strategy, authors, revision_ids):
                    rev_id = _attr(child, "id")
                    if rev_id:
                        matched_ids.add(rev_id)
                    if lname == "cellIns" and not accept_mode:
                        tc = _find_ancestor_tag(parent, "tc")
                        if tc is not None:
                            ancestors_to_remove.append(tc)
                            changed += 1
                            idx += 1
                            continue
                        parent.remove(child)
                    elif lname == "cellDel" and accept_mode:
                        tc = _find_ancestor_tag(parent, "tc")
                        if tc is not None:
                            ancestors_to_remove.append(tc)
                            changed += 1
                            idx += 1
                            continue
                        parent.remove(child)
                    elif lname == "numberingChange" and not accept_mode:
                        raise ValueError(
                            "REVISION_KIND_UNSUPPORTED: 暂不支持自动拒绝 w:numberingChange 编号变更"
                        )
                    elif lname == "cellMerge" and not accept_mode:
                        raise ValueError(
                            "REVISION_KIND_UNSUPPORTED: 暂不支持自动拒绝 w:cellMerge 单元格合并修订"
                        )
                    else:
                        parent.remove(child)
                    changed += 1
                    continue
            _walk(child)
            idx += 1

    _walk(root)

    # 阶段 2a：统一执行属性节点还原（避免提前 return 跳过同级其他修订）
    restored_parents: set[int] = set()
    for change_elem, prop_parent in prop_restores:
        if id(prop_parent) in restored_parents or prop_parent.getparent() is None:
            if change_elem.getparent() is prop_parent:
                prop_parent.remove(change_elem)
            continue
        restored_parents.add(id(prop_parent))
        _restore_old_props(change_elem, prop_parent)

    # 阶段 2b：统一摘除标记删除的整行 tr / 单元格 tc，并清理空表格
    affected_tables: list[Any] = []
    removed_ids: set[int] = set()
    for node in ancestors_to_remove:
        if id(node) in removed_ids:
            continue
        removed_ids.add(id(node))
        parent = node.getparent()
        if parent is None:
            continue
        if _local_name(node.tag) == "tr" and _local_name(parent.tag) == "tbl":
            affected_tables.append(parent)
        parent.remove(node)
    if affected_tables:
        _prune_empty_tables(affected_tables)

    # 仅清理属于本次被处理修订集合的 move*RangeStart/End，绝不误删其他作者未选中的标记
    if strategy in ("accept_all", "reject_all") or matched_ids:
        for elem in list(root.iter()):
            if not isinstance(elem.tag, str):
                continue
            if _local_name(elem.tag) in _RANGE_TAGS:
                rid = _attr(elem, "id")
                if strategy in ("accept_all", "reject_all") or (
                    rid and rid in matched_ids
                ):
                    parent = elem.getparent()
                    if parent is not None:
                        parent.remove(elem)
                        changed += 1

    return etree.tostring(root, encoding="utf-8", xml_declaration=True), changed


def _verify_zero_remaining_revisions(output_xml_cache: dict[str, bytes]) -> list[dict[str, Any]]:
    revs, unsup, _ = _scan_revisions_and_unknown(output_xml_cache)
    return [*revs, *unsup]


def resolve_revisions(
    docx_path: Path | str,
    out_dir: Path | str,
    *,
    strategy: RevisionResolveStrategy = "accept_all",
    action: Literal["accept", "reject"] = "accept",
    authors: Sequence[str] = (),
    revision_ids: Sequence[str] = (),
    job_id: str = "revisions-resolve",
    executor: str = "cloud_sandbox",
) -> WordJobResult:
    """在隔离副本上受控接受/拒绝修订，原件保持只读不变；单遍校验复用 XML 并对全量策略复检零残留。"""
    src = Path(docx_path)
    src_sha, err = validate_input_file(
        src, job_id=job_id, op="revisions_resolve", executor=executor
    )
    if err is not None:
        return err
    source_hashes, source_digests = build_source_digests([src_sha])
    magic_err = check_ooxml_container_format(
        src,
        job_id=job_id,
        op="revisions_resolve",
        executor=executor,
        source_hashes=source_hashes,
        source_digests=source_digests,
    )
    if magic_err is not None:
        return magic_err
    xml_cache, _, zip_err = _validate_and_cache_zip_parts(
        src,
        job_id=job_id,
        op="revisions_resolve",
        executor=executor,
        source_hashes=source_hashes,
    )
    if zip_err is not None:
        return zip_err

    inspect_res = _inspect_from_cache(
        xml_cache=xml_cache,
        job_id=job_id,
        executor=executor,
        source_hashes=source_hashes,
        source_digests=source_digests,
    )
    if inspect_res.status == "blocked":
        return inspect_res.model_copy(update={"op": "revisions_resolve"})

    accept_mode = (
        False
        if strategy == "reject_all"
        else True
        if strategy == "accept_all"
        else (action != "reject")
    )
    target_dir = Path(out_dir)
    target_dir.mkdir(parents=True, exist_ok=True)
    author_set = {a.strip() for a in authors if a.strip()}
    rev_id_set = {r.strip() for r in revision_ids if r.strip()}
    out_name = f"{src.stem}_修订定稿副本{src.suffix}"
    out_path = target_dir / out_name

    total_resolved = 0
    output_xml_cache: dict[str, bytes] = {}
    tmp_fd, tmp_name = tempfile.mkstemp(dir=target_dir, suffix=".tmp")
    os.close(tmp_fd)
    tmp_out = Path(tmp_name)
    try:
        with (
            zipfile.ZipFile(src, "r") as zin,
            zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout,
        ):
            for info in zin.infolist():
                if (
                    info.filename in xml_cache
                    and info.filename != "word/comments.xml"
                    and info.filename != "word/commentsExtended.xml"
                ):
                    new_data, cnt = _transform_xml_revisions(
                        xml_cache[info.filename],
                        strategy=strategy,
                        accept_mode=accept_mode,
                        authors=author_set,
                        revision_ids=rev_id_set,
                    )
                    total_resolved += cnt
                    output_xml_cache[info.filename] = new_data
                    zout.writestr(info, new_data)
                else:
                    zout.writestr(info, zin.read(info.filename))
    except ValueError as exc:
        tmp_out.unlink(missing_ok=True)
        return make_blocked_result(
            job_id=job_id,
            op="revisions_resolve",
            executor=executor,
            source_hashes=source_hashes,
            source_digests=source_digests,
            error_code="REVISION_KIND_UNSUPPORTED"
            if "REVISION_KIND_UNSUPPORTED" in str(exc)
            else "CORE_XML_SYNTAX_ERROR",
            error_message=str(exc),
        )
    except Exception:
        tmp_out.unlink(missing_ok=True)
        raise

    if strategy in ("accept_all", "reject_all"):
        remaining = _verify_zero_remaining_revisions(output_xml_cache)
        if remaining:
            tmp_out.unlink(missing_ok=True)
            return make_blocked_result(
                job_id=job_id,
                op="revisions_resolve",
                executor=executor,
                source_hashes=source_hashes,
                source_digests=source_digests,
                findings=[
                    WordFinding(
                        severity="blocking",
                        code="REVISION_RESIDUAL_DETECTED",
                        layer="structure",
                        location=str(item.get("location") or ""),
                        message=f"定稿复检仍残留修订元素：{item.get('kind') or item.get('tag')}",
                    )
                    for item in remaining[:20]
                ],
                error_code="REVISION_RESIDUAL_DETECTED",
                error_message=f"定稿复检仍残留 {len(remaining)} 处修订标记，已阻断输出不完整副本",
            )
    os.replace(tmp_out, out_path)

    out_sha = compute_file_sha256(out_path)
    return WordJobResult(
        job_id=job_id,
        op="revisions_resolve",
        status="ok",
        completeness="complete",
        executor=executor,  # type: ignore[arg-type]
        executed_layers=["structure"],
        source_hashes=source_hashes,
        source_digests=source_digests,
        artifacts=[
            WordArtifactMeta(
                role="revisions_resolved_copy",
                filename=out_name,
                sha256=out_sha,
                byte_size=out_path.stat().st_size,
            )
        ],
        summary={
            "strategy": strategy,
            "action": "accept" if accept_mode else "reject",
            "resolved_count": total_resolved,
            "output_filename": out_name,
            "authors": sorted(author_set),
            "revision_ids": sorted(rev_id_set),
        },
        tool_version=__version__,
    )


__all__ = [
    "KNOWN_REVISION_TAGS",
    "inspect_revisions",
    "resolve_revisions",
]
