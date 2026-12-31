"""docx_kit.docx_comments — 安全向 `.docx` 独立副本批量追加原生 Word 批注。

加固要点：
  - 全部 XML 解析走 `parse_xml_safe`（禁实体扩展、禁网络、禁大树）；
  - 前置 `validate_input_file` + `check_ooxml_container_format` + `validate_zip_safety`；
  - 原件保持只读不变，在隔离 `out_dir` 生成新副本；
  - 支持 `target_text` 锚定或 `paragraph_index` 定位，自动维护 `word/comments.xml`、
    `[Content_Types].xml` Override 与 `word/_rels/document.xml.rels` Relationship（去重）。
"""

from __future__ import annotations

import os
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Sequence

from lxml import etree

from . import __version__
from ._word_ops_common import (
    build_source_digests,
    check_ooxml_container_format,
    make_blocked_result,
    parse_xml_safe,
    read_zip_member_bounded,
    validate_input_file,
    validate_zip_safety,
)
from .docx_template_norm import (
    MAX_SINGLE_XML_BYTES,
    MAX_ZIP_UNCOMPRESSED_BYTES,
    compute_file_sha256,
)
from .word_ops_types import WordArtifactMeta, WordFinding, WordJobResult

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W = f"{{{_W_NS}}}"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_COMMENTS_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
)
_COMMENTS_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
)


def _now_iso_utc() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.%fZ")


def _local_name(tag: Any) -> str:
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


_SIMPLE_RUN_CHILD_TAGS = frozenset({"rPr", "t"})


def _collect_paragraph_text(p_elem: Any) -> str:
    parts: list[str] = []
    for node in p_elem.iter():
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


def _is_plain_text_run(elem: Any) -> bool:
    """判断直接子节点是否为仅含可选 `w:rPr` 与单个 `w:t` 的普通文本 run，可安全切分包裹批注。"""
    if not isinstance(elem.tag, str) or _local_name(elem.tag) != "r":
        return False
    t_count = 0
    for ch in elem:
        if not isinstance(ch.tag, str):
            return False
        lname = _local_name(ch.tag)
        if lname not in _SIMPLE_RUN_CHILD_TAGS:
            return False
        if lname == "t":
            t_count += 1
    return t_count == 1


def _split_plain_run(run_elem: Any, start: int, end: int) -> tuple[Any | None, Any, Any | None]:
    """按字符偏移将普通文本 run 切分为 (前段, 命中段, 后段)，保留原 `w:rPr` 格式。"""
    t_elem = run_elem.find(f"{_W}t")
    text = (t_elem.text or "") if t_elem is not None else ""
    rpr = run_elem.find(f"{_W}rPr")

    def _make_run(seg: str) -> Any:
        new_r = etree.Element(f"{_W}r")
        if rpr is not None:
            new_r.append(etree.fromstring(etree.tostring(rpr)))
        new_t = etree.SubElement(new_r, f"{_W}t")
        new_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        new_t.text = seg
        return new_r

    before = _make_run(text[:start]) if start > 0 else None
    middle = _make_run(text[start:end])
    after = _make_run(text[end:]) if end < len(text) else None
    return before, middle, after


def _wrap_target_span_or_paragraph(
    target_p: Any,
    target_text: str,
    start_elem: Any,
    end_elem: Any,
    ref_r: Any,
) -> bool:
    """优先在普通连续 `w:r` 内按 `target_text` 精确包裹批注范围，失败时平滑回退整段包裹。"""
    needle = (target_text or "").strip()
    if needle:
        children = list(target_p)
        segments: list[tuple[int, Any, str]] = []
        for idx, ch in enumerate(children):
            if _is_plain_text_run(ch):
                t_el = ch.find(f"{_W}t")
                txt = (t_el.text or "") if t_el is not None else ""
                segments.append((idx, ch, txt))
            elif segments:
                # 仅在连续普通 run 序列内匹配，避免跨越修订/超链接/域节点破坏 XML 语义
                hit = _try_wrap_contiguous_runs(
                    target_p, segments, needle, start_elem, end_elem, ref_r
                )
                if hit:
                    return True
                segments = []
        if segments and _try_wrap_contiguous_runs(
            target_p, segments, needle, start_elem, end_elem, ref_r
        ):
            return True

    ppr = target_p.find(f"{_W}pPr")
    target_p.insert(1 if ppr is not None else 0, start_elem)
    target_p.append(end_elem)
    target_p.append(ref_r)
    return False


def _try_wrap_contiguous_runs(
    target_p: Any,
    segments: list[tuple[int, Any, str]],
    needle: str,
    start_elem: Any,
    end_elem: Any,
    ref_r: Any,
) -> bool:
    joined = "".join(seg[2] for seg in segments)
    hit_start = joined.find(needle)
    if hit_start < 0:
        return False
    hit_end = hit_start + len(needle)

    offsets: list[tuple[int, int, Any, str]] = []
    cursor = 0
    for _orig_idx, elem, txt in segments:
        offsets.append((cursor, cursor + len(txt), elem, txt))
        cursor += len(txt)

    first_idx = next(i for i, (_s, e, _el, _t) in enumerate(offsets) if e > hit_start)
    last_idx = next(i for i, (s, e, _el, _t) in enumerate(offsets) if s < hit_end <= e)

    first_s, _first_e, first_el, _first_t = offsets[first_idx]
    last_s, _last_e, last_el, _last_t = offsets[last_idx]
    local_start = hit_start - first_s
    local_end = hit_end - last_s

    if first_idx == last_idx:
        before_r, mid_r, after_r = _split_plain_run(first_el, local_start, local_end)
        pos = target_p.index(first_el)
        target_p.remove(first_el)
        insert_items = [
            x for x in (before_r, start_elem, mid_r, end_elem, ref_r, after_r) if x is not None
        ]
        for offset_idx, node in enumerate(insert_items):
            target_p.insert(pos + offset_idx, node)
        return True

    # 跨多个普通 run：先切尾 run 再切首 run，避免下标偏移互相影响
    last_before, last_mid, last_after = _split_plain_run(last_el, 0, local_end)
    last_pos = target_p.index(last_el)
    target_p.remove(last_el)
    tail_items = [x for x in (last_before, last_mid, end_elem, ref_r, last_after) if x is not None]
    for offset_idx, node in enumerate(tail_items):
        target_p.insert(last_pos + offset_idx, node)

    first_before, first_mid, first_after = _split_plain_run(first_el, local_start, len(offsets[first_idx][3]))
    first_pos = target_p.index(first_el)
    target_p.remove(first_el)
    head_items = [x for x in (first_before, start_elem, first_mid, first_after) if x is not None]
    for offset_idx, node in enumerate(head_items):
        target_p.insert(first_pos + offset_idx, node)
    return True


def _resolve_target_paragraph_index(
    all_paras: list[Any],
    para_texts: list[str],
    item: dict[str, Any],
) -> tuple[int, str, bool]:
    target_text = str(item.get("target_text") or "").strip()
    if target_text:
        for idx, ptext in enumerate(para_texts):
            if target_text in ptext:
                return idx, "target_text", True
    raw_idx = item.get("paragraph_index")
    if isinstance(raw_idx, int) and 0 <= raw_idx < len(all_paras):
        return raw_idx, "paragraph_index", True
    return 0, "fallback_first_para", False


def append_native_comments(
    docx_path: Path | str,
    out_dir: Path | str,
    comments: Sequence[dict[str, Any]],
    *,
    job_id: str = "comments-append",
    executor: str = "cloud_sandbox",
) -> WordJobResult:
    """在隔离副本上批量写入原生 Word 批注，原件保持只读不变。

    每条批注 dict 支持字段：
      - `text` (str, 必填非空)
      - `target_text` (str, 可选，优先匹配首个包含该文本的段落)
      - `paragraph_index` (int, 可选，未命中 `target_text` 时使用；越界回退为 0)
      - `author` (str, 默认 `Tilo`)
      - `initials` (str, 可选)
    """
    src = Path(docx_path)
    src_sha, err = validate_input_file(
        src, job_id=job_id, op="comments_append", executor=executor
    )
    if err is not None:
        return err
    source_hashes, source_digests = build_source_digests([src_sha])
    fmt_err = check_ooxml_container_format(
        src,
        job_id=job_id,
        op="comments_append",
        executor=executor,
        source_hashes=source_hashes,
        source_digests=source_digests,
    )
    if fmt_err is not None:
        return fmt_err
    zip_err = validate_zip_safety(
        src,
        job_id=job_id,
        op="comments_append",
        executor=executor,
        source_hashes=source_hashes,
    )
    if zip_err is not None:
        return zip_err

    valid_items = [
        item
        for item in comments
        if isinstance(item, dict) and str(item.get("text") or "").strip()
    ]
    if not valid_items:
        return make_blocked_result(
            job_id=job_id,
            op="comments_append",
            executor=executor,
            source_hashes=source_hashes,
            source_digests=source_digests,
            error_code="EMPTY_COMMENTS",
            error_message="没有可写入的有效批注内容",
        )

    target_dir = Path(out_dir)
    target_dir.mkdir(parents=True, exist_ok=True)
    out_name = f"{src.stem}_已批注副本{src.suffix}"
    out_path = target_dir / out_name
    date_iso = _now_iso_utc()
    created: list[dict[str, Any]] = []
    tmp_fd, tmp_name = tempfile.mkstemp(dir=target_dir, suffix=".tmp")
    os.close(tmp_fd)
    tmp_out = Path(tmp_name)

    def _read_bounded(zf: zipfile.ZipFile, info: zipfile.ZipInfo, remaining: int) -> bytes:
        is_xml = info.filename.lower().endswith(".xml")
        cap = min(MAX_SINGLE_XML_BYTES if is_xml else MAX_ZIP_UNCOMPRESSED_BYTES, remaining)
        if cap < 0:
            raise ValueError("压缩包实际解压总量超过 300 MiB 安全上限")
        return read_zip_member_bounded(zf, info, max_bytes=cap)

    try:
        with zipfile.ZipFile(src, "r") as zin:
            info_map = {info.filename: info for info in zin.infolist() if not info.is_dir()}
            if "word/document.xml" not in info_map:
                tmp_out.unlink(missing_ok=True)
                return make_blocked_result(
                    job_id=job_id,
                    op="comments_append",
                    executor=executor,
                    source_hashes=source_hashes,
                    source_digests=source_digests,
                    error_code="CORE_XML_MISSING",
                    error_message=f"缺少核心部件 word/document.xml: {src.name}",
                )

            comments_root = (
                parse_xml_safe(_read_bounded(zin, info_map["word/comments.xml"], MAX_ZIP_UNCOMPRESSED_BYTES))
                if "word/comments.xml" in info_map
                else etree.Element(f"{_W}comments", nsmap={"w": _W_NS})
            )
            existing_ids = [
                int(el.attrib.get(f"{_W}id", "0"))
                for el in comments_root.findall(f"{_W}comment")
                if el.attrib.get(f"{_W}id", "").isdigit()
            ]
            next_id = (max(existing_ids) + 1) if existing_ids else 1

            doc_root = parse_xml_safe(
                _read_bounded(zin, info_map["word/document.xml"], MAX_ZIP_UNCOMPRESSED_BYTES)
            )
            body = doc_root.find(f"{_W}body")
            all_paras = body.findall(f".//{_W}p") if body is not None else []
            if not all_paras:
                tmp_out.unlink(missing_ok=True)
                return make_blocked_result(
                    job_id=job_id,
                    op="comments_append",
                    executor=executor,
                    source_hashes=source_hashes,
                    source_digests=source_digests,
                    error_code="DOCUMENT_EMPTY",
                    error_message="文档无可挂载批注的正文段落",
                )
            para_texts = [_collect_paragraph_text(p) for p in all_paras]
            findings: list[WordFinding] = []

            for item_idx, item in enumerate(valid_items):
                author = str(item.get("author") or "Tilo").strip()[:40] or "Tilo"
                text = str(item.get("text") or "").strip()[:2000]
                initials = str(item.get("initials") or "").strip()[:8] or (
                    "".join(ch for ch in author[:2]).upper() or "TL"
                )
                target_text = str(item.get("target_text") or "").strip()
                target_idx, match_mode, matched = _resolve_target_paragraph_index(
                    all_paras, para_texts, item
                )
                cid = str(next_id)
                next_id += 1

                c_elem = etree.SubElement(comments_root, f"{_W}comment")
                c_elem.set(f"{_W}id", cid)
                c_elem.set(f"{_W}author", author)
                c_elem.set(f"{_W}date", date_iso)
                c_elem.set(f"{_W}initials", initials)
                cp = etree.SubElement(c_elem, f"{_W}p")
                cr = etree.SubElement(cp, f"{_W}r")
                ct = etree.SubElement(cr, f"{_W}t")
                ct.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                ct.text = text

                target_p = all_paras[target_idx]
                start = etree.Element(f"{_W}commentRangeStart")
                start.set(f"{_W}id", cid)
                end = etree.Element(f"{_W}commentRangeEnd")
                end.set(f"{_W}id", cid)
                ref_r = etree.Element(f"{_W}r")
                ref_rpr = etree.SubElement(ref_r, f"{_W}rPr")
                rstyle = etree.SubElement(ref_rpr, f"{_W}rStyle")
                rstyle.set(f"{_W}val", "CommentReference")
                ref = etree.SubElement(ref_r, f"{_W}commentReference")
                ref.set(f"{_W}id", cid)

                span_wrapped = _wrap_target_span_or_paragraph(
                    target_p,
                    target_text if match_mode == "target_text" else "",
                    start,
                    end,
                    ref_r,
                )
                if not matched:
                    hint = target_text[:30] or f"paragraph_index={item.get('paragraph_index')}"
                    findings.append(
                        WordFinding(
                            severity="warning",
                            code="COMMENT_TARGET_NOT_FOUND",
                            layer="structure",
                            location=f"comment[{item_idx}]",
                            target=hint,
                            message=f"未命中目标定位「{hint}」，已兜底挂载至首段，请在 Word 中复核批注位置。",
                        )
                    )
                created.append({
                    "comment_id": cid,
                    "paragraph_index": target_idx,
                    "author": author,
                    "date": date_iso,
                    "text": text,
                    "match_mode": match_mode,
                    "matched": matched,
                    "range_scoped": span_wrapped,
                })

            comments_bytes = etree.tostring(
                comments_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
            doc_bytes = etree.tostring(
                doc_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )

            total_written = 0
            with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
                wrote_comments = False
                for info in zin.infolist():
                    if info.is_dir():
                        zout.writestr(info, b"")
                        continue
                    data = _read_bounded(
                        zin, info, MAX_ZIP_UNCOMPRESSED_BYTES - total_written
                    )
                    total_written += len(data)
                    if info.filename == "word/document.xml":
                        data = doc_bytes
                    elif info.filename == "word/comments.xml":
                        data = comments_bytes
                        wrote_comments = True
                    elif info.filename == "[Content_Types].xml":
                        ct_root = parse_xml_safe(data)
                        if not any(
                            el.attrib.get("PartName") == "/word/comments.xml"
                            for el in ct_root.findall(f"{{{_CT_NS}}}Override")
                        ):
                            ov = etree.SubElement(ct_root, f"{{{_CT_NS}}}Override")
                            ov.set("PartName", "/word/comments.xml")
                            ov.set("ContentType", _COMMENTS_CONTENT_TYPE)
                        data = etree.tostring(
                            ct_root,
                            xml_declaration=True,
                            encoding="UTF-8",
                            standalone=True,
                        )
                    elif info.filename == "word/_rels/document.xml.rels":
                        rel_root = parse_xml_safe(data)
                        existing_rids = {
                            el.attrib.get("Id", "")
                            for el in rel_root.findall(f"{{{_REL_NS}}}Relationship")
                        }
                        if not any(
                            el.attrib.get("Type") == _COMMENTS_REL_TYPE
                            or (el.attrib.get("Target") or "").endswith("comments.xml")
                            for el in rel_root.findall(f"{{{_REL_NS}}}Relationship")
                        ):
                            ridx = 100
                            while f"rId{ridx}" in existing_rids:
                                ridx += 1
                            rel = etree.SubElement(
                                rel_root, f"{{{_REL_NS}}}Relationship"
                            )
                            rel.set("Id", f"rId{ridx}")
                            rel.set("Type", _COMMENTS_REL_TYPE)
                            rel.set("Target", "comments.xml")
                        data = etree.tostring(
                            rel_root,
                            xml_declaration=True,
                            encoding="UTF-8",
                            standalone=True,
                        )
                    zout.writestr(info, data)
                if not wrote_comments:
                    zout.writestr("word/comments.xml", comments_bytes)
        os.replace(tmp_out, out_path)
    except ValueError as exc:
        tmp_out.unlink(missing_ok=True)
        return make_blocked_result(
            job_id=job_id,
            op="comments_append",
            executor=executor,
            source_hashes=source_hashes,
            source_digests=source_digests,
            error_code="CORE_XML_SYNTAX_ERROR",
            error_message=f"文档 XML 损坏，无法写入批注：{exc}",
        )
    except Exception:
        tmp_out.unlink(missing_ok=True)
        raise

    out_sha = compute_file_sha256(out_path)
    fallback_count = sum(1 for item in created if not item.get("matched", True))
    return WordJobResult(
        job_id=job_id,
        op="comments_append",
        status="ok",
        completeness="complete",
        executor=executor,  # type: ignore[arg-type]
        executed_layers=["structure"],
        source_hashes=source_hashes,
        source_digests=source_digests,
        findings=findings,
        artifacts=[
            WordArtifactMeta(
                role="commented_copy",
                filename=out_name,
                sha256=out_sha,
                byte_size=out_path.stat().st_size,
            )
        ],
        summary={
            "appended_count": len(created),
            "fallback_count": fallback_count,
            "comments": created,
            "output_filename": out_name,
        },
        tool_version=__version__,
    )


__all__ = ["append_native_comments"]
