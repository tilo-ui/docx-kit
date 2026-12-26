"""docx_kit.docx_revisions — Word 原生修订与批注解析及受控定稿副本生成。

职责：
  1. 解析 `w:ins`/`w:del`/`w:moveFrom`/`w:moveTo`/范围标记、格式与表格修订
     （`w:rPrChange`/`w:pPrChange`/`w:sectPrChange`/`w:tblPrChange`/`w:trPrChange`/`w:tcPrChange`/`w:numberingChange`、`w:cellIns`/`w:cellDel`）
     及 `word/comments.xml`（含 `commentsExtended.xml` 回复线程）；
  2. Fail-Closed：扫描 `word/*.xml` 中任何未知 `*Change` 或未知修订元素，命中即产出
     `blocking/REVISION_KIND_UNSUPPORTED`（`status="blocked"`），绝不宣称「已全部接受」；
  3. 受控定稿：支持 `accept_all` / `reject_all` / `by_author` / `by_revision_id` 与显式 `action`（`accept`/`reject`）；
     仅清理匹配修订 `w:id` 的范围标记，拒绝格式修订时恢复 `*PrChange` 内保存的旧属性节点；
     前置流式 ZIP 炸弹与 XML 实体防护。
"""

from __future__ import annotations

import zipfile
from pathlib import Path
from typing import Any, Literal, Sequence

from lxml import etree

from .word_ops_types import (
    RevisionResolveStrategy,
    WordArtifactMeta,
    WordFinding,
    WordJobResult,
)

from . import __version__
from ._word_ops_common import (
    build_source_digests,
    make_blocked_result,
    parse_xml_safe,
    validate_input_file,
    validate_zip_safety,
)
from .docx_template_norm import compute_file_sha256

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W = f"{{{_W_NS}}}"
_W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml"
_W15 = f"{{{_W15_NS}}}"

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


def _collect_text(elem: Any) -> str:
    parts: list[str] = []
    for node in elem.iter():
        lname = _local_name(node.tag)
        if lname in ("t", "delText") and node.text:
            parts.append(node.text)
    return "".join(parts)


def _attr(elem: Any, name: str) -> str:
    return elem.attrib.get(f"{_W}{name}") or elem.attrib.get(name) or ""


def _parse_comments(zf: zipfile.ZipFile) -> list[dict[str, Any]]:
    names = set(zf.namelist())
    if "word/comments.xml" not in names:
        return []
    parent_map: dict[str, str] = {}
    if "word/commentsExtended.xml" in names:
        try:
            ext_root = parse_xml_safe(zf.read("word/commentsExtended.xml"))
            for node in ext_root.iter():
                if _local_name(node.tag) == "commentEx":
                    para_id = node.attrib.get(f"{_W15}paraId") or ""
                    parent_para_id = node.attrib.get(f"{_W15}paraIdParent") or ""
                    if para_id and parent_para_id:
                        parent_map[para_id] = parent_para_id
        except ValueError:
            pass

    comments: list[dict[str, Any]] = []
    try:
        root = parse_xml_safe(zf.read("word/comments.xml"))
    except ValueError:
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


def _scan_revisions_and_unknown(
    zf: zipfile.ZipFile,
) -> tuple[list[dict[str, Any]], list[dict[str, str]], list[dict[str, str]]]:
    revisions: list[dict[str, Any]] = []
    unsupported: list[dict[str, str]] = []
    corrupt_parts: list[dict[str, str]] = []
    xml_files = [
        n
        for n in sorted(zf.namelist())
        if n.startswith("word/")
        and n.endswith(".xml")
        and n
        not in (
            "word/styles.xml",
            "word/fontTable.xml",
            "word/settings.xml",
            "word/theme/theme1.xml",
        )
    ]
    for name in xml_files:
        try:
            root = parse_xml_safe(zf.read(name))
        except ValueError as exc:
            corrupt_parts.append({"part": name, "error": str(exc)})
            continue
        p_idx = 0
        for elem in root.iter():
            if not isinstance(elem.tag, str):
                continue
            lname = _local_tag_rev(elem.tag)
            if lname == "p":
                p_idx += 1
            if lname in KNOWN_REVISION_TAGS:
                if lname in _RANGE_TAGS:
                    continue
                revisions.append({
                    "revision_id": _attr(elem, "id"),
                    "kind": lname,
                    "author": _attr(elem, "author") or "未知作者",
                    "date": _attr(elem, "date") or "",
                    "location": f"{name}#p[{p_idx}]",
                    "text_preview": _collect_text(elem).strip()[:120],
                })
            elif (
                elem.tag.startswith(f"{{{_W_NS}}}")
                and (
                    lname.endswith(_CHANGE_ELEMENT_SUFFIX)
                    or lname.startswith((
                        "customXmlInsRange",
                        "customXmlDelRange",
                        "customXmlMove",
                    ))
                )
                and lname not in KNOWN_REVISION_TAGS
            ):
                unsupported.append({
                    "part": name,
                    "tag": lname,
                    "location": f"{name}#p[{p_idx}]",
                })
    return revisions, unsupported, corrupt_parts


def _local_tag_rev(tag: str) -> str:
    return _local_name(tag)


def inspect_revisions(
    docx_path: Path | str,
    *,
    job_id: str = "revisions-inspect",
    executor: str = "cloud_sandbox",
) -> WordJobResult:
    """只读提取 `.docx` 原生修订与批注，遇未知修订元素按 Fail-Closed 阻断。"""
    path = Path(docx_path)
    src_sha, err = validate_input_file(
        path, job_id=job_id, op="revisions_inspect", executor=executor
    )
    if err is not None:
        return err
    source_hashes, source_digests = build_source_digests([src_sha])
    zip_err = validate_zip_safety(
        path,
        job_id=job_id,
        op="revisions_inspect",
        executor=executor,
        source_hashes=source_hashes,
    )
    if zip_err is not None:
        return zip_err

    with zipfile.ZipFile(path, "r") as zf:
        revisions, unsupported, corrupt_parts = _scan_revisions_and_unknown(zf)
        comments = _parse_comments(zf)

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
    if corrupt_parts:
        return make_blocked_result(
            job_id=job_id,
            op="revisions_inspect",
            executor=executor,
            source_hashes=source_hashes,
            source_digests=source_digests,
            findings=findings,
            summary={
                "revision_count": len(revisions),
                "comment_count": len(comments),
                "by_author": by_author,
                "by_kind": by_kind,
                "revisions": revisions[:500],
                "comments": comments[:200],
                "corrupt_part_count": len(corrupt_parts),
            },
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
            summary={
                "revision_count": len(revisions),
                "comment_count": len(comments),
                "by_author": by_author,
                "by_kind": by_kind,
                "revisions": revisions[:500],
                "comments": comments[:200],
                "unsupported_count": len(unsupported),
            },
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
        summary={
            "revision_count": len(revisions),
            "comment_count": len(comments),
            "by_author": by_author,
            "by_kind": by_kind,
            "revisions": revisions[:500],
            "comments": comments[:200],
            "unsupported_count": 0,
        },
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


def _restore_old_props(change_elem: Any, prop_parent: Any) -> None:
    """拒绝格式修订：用 `*PrChange/w:*Pr` 中保存的旧属性节点替换现行属性。"""
    expected_tag = f"{_W}{_PROP_CHANGE_MAP[_local_name(change_elem.tag)]}"
    old_props = change_elem.find(expected_tag)
    grandparent = prop_parent.getparent()
    if old_props is None or grandparent is None:
        prop_parent.remove(change_elem)
        return
    # 复制旧属性节点替换现行 prop_parent（保持原有属性顺序位置）
    idx = list(grandparent).index(prop_parent)
    old_copy = etree.fromstring(etree.tostring(old_props))
    grandparent.remove(prop_parent)
    grandparent.insert(idx, old_copy)


def _transform_xml_revisions(
    xml_bytes: bytes,
    *,
    strategy: RevisionResolveStrategy,
    accept_mode: bool,
    authors: set[str],
    revision_ids: set[str],
) -> tuple[bytes, int]:
    """在 XML 树上接受或拒绝匹配的修订节点；范围标记仅清理匹配 `w:id` 的成对标记。"""
    root = parse_xml_safe(xml_bytes)
    changed = 0
    matched_ids: set[str] = set()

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
                    # 段落标记插入 <w:pPr><w:rPr><w:ins/>（含 moveTo）：reject 需与下一段合并，未实现前交人工定稿；
                    # accept 仅移除插入标记保留段落，语义正确可直接放行。
                    if not accept_mode and _is_paragraph_mark_rpr(parent):
                        raise ValueError(
                            "REVISION_KIND_UNSUPPORTED: 暂不支持自动拒绝段落标记插入（需合并段落），请在 Word/WPS 中定稿"
                        )
                    # 表格行属性级插入标记 <w:trPr><w:ins/></w:trPr>：reject 必须移除整行 <w:tr>
                    if _local_name(parent.tag) == "trPr" and lname == "ins":
                        if not accept_mode:
                            tr = _find_ancestor_tag(parent, "tr")
                            if tr is not None and tr.getparent() is not None:
                                tr.getparent().remove(tr)
                                changed += 1
                                return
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
                    # 段落标记删除 <w:pPr><w:rPr><w:del/>：accept 需跨段落合并，未实现前 Fail-Closed 交人工定稿；
                    # reject 仅移除删除标记保留原段落，语义正确可直接放行。
                    if accept_mode and _is_paragraph_mark_rpr(parent):
                        raise ValueError(
                            "REVISION_KIND_UNSUPPORTED: 暂不支持自动接受段落标记删除（需合并段落），请在 Word/WPS 中定稿"
                        )
                    # 表格行属性级删除标记 <w:trPr><w:del/></w:trPr>：accept 必须移除整行 <w:tr>
                    if _local_name(parent.tag) == "trPr" and lname == "del":
                        if accept_mode:
                            tr = _find_ancestor_tag(parent, "tr")
                            if tr is not None and tr.getparent() is not None:
                                tr.getparent().remove(tr)
                                changed += 1
                                return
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
                    else:
                        _restore_old_props(child, parent)
                        # parent 可能已被替换，直接中止当前父节点剩余扫描
                        changed += 1
                        return
                    changed += 1
                    continue
            elif lname in _OTHER_PROP_CHANGES:
                if _should_apply(child, strategy, authors, revision_ids):
                    rev_id = _attr(child, "id")
                    if rev_id:
                        matched_ids.add(rev_id)
                    if lname == "cellIns" and not accept_mode:
                        tc = _find_ancestor_tag(parent, "tc")
                        if tc is not None and tc.getparent() is not None:
                            tc.getparent().remove(tc)
                            changed += 1
                            return
                        parent.remove(child)
                    elif lname == "cellDel" and accept_mode:
                        tc = _find_ancestor_tag(parent, "tc")
                        if tc is not None and tc.getparent() is not None:
                            tc.getparent().remove(tc)
                            changed += 1
                            return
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


def _is_paragraph_mark_rpr(elem: Any) -> bool:
    """判断元素是否为段落标记的运行属性 `w:pPr/w:rPr`（其下的 ins/del 修订作用于段落标记本身）。

    Args:
        elem: 修订元素的直接父节点。

    Returns:
        bool: 父节点为 `w:rPr` 且其父为 `w:pPr` 时为 True。
    """
    if (
        not isinstance(getattr(elem, "tag", None), str)
        or _local_name(elem.tag) != "rPr"
    ):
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
    """在隔离副本上受控接受/拒绝修订，原件保持只读不变；遇未知修订元素 Fail-Closed。"""
    inspect_res = inspect_revisions(docx_path, job_id=job_id, executor=executor)
    if inspect_res.status == "blocked":
        return inspect_res.model_copy(update={"op": "revisions_resolve"})

    accept_mode = True
    if strategy == "reject_all":
        accept_mode = False
    elif strategy == "accept_all":
        accept_mode = True
    else:
        accept_mode = action != "reject"

    src = Path(docx_path)
    target_dir = Path(out_dir)
    target_dir.mkdir(parents=True, exist_ok=True)
    author_set = {a.strip() for a in authors if a.strip()}
    rev_id_set = {r.strip() for r in revision_ids if r.strip()}
    out_name = f"{src.stem}_修订定稿副本{src.suffix}"
    out_path = target_dir / out_name

    total_resolved = 0
    try:
        with (
            zipfile.ZipFile(src, "r") as zin,
            zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout,
        ):
            for info in zin.infolist():
                data = zin.read(info.filename)
                if (
                    info.filename.startswith("word/")
                    and info.filename.endswith(".xml")
                    and info.filename != "word/comments.xml"
                ):
                    new_data, cnt = _transform_xml_revisions(
                        data,
                        strategy=strategy,
                        accept_mode=accept_mode,
                        authors=author_set,
                        revision_ids=rev_id_set,
                    )
                    total_resolved += cnt
                    zout.writestr(info, new_data)
                else:
                    zout.writestr(info, data)
    except ValueError as exc:
        if out_path.exists():
            out_path.unlink(missing_ok=True)
        return make_blocked_result(
            job_id=job_id,
            op="revisions_resolve",
            executor=executor,
            source_hashes=inspect_res.source_hashes,
            source_digests=inspect_res.source_digests,
            error_code="REVISION_KIND_UNSUPPORTED"
            if "REVISION_KIND_UNSUPPORTED" in str(exc)
            else "CORE_XML_SYNTAX_ERROR",
            error_message=str(exc),
        )

    src_sha = inspect_res.source_hashes.get("input_0", compute_file_sha256(src))
    out_sha = compute_file_sha256(out_path)
    return WordJobResult(
        job_id=job_id,
        op="revisions_resolve",
        status="ok",
        completeness="complete",
        executor=executor,  # type: ignore[arg-type]
        executed_layers=["structure"],
        source_hashes={"input_0": src_sha},
        source_digests=inspect_res.source_digests,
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
