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
from .word_ops_types import WordArtifactMeta, WordJobResult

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


def _collect_paragraph_text(p_elem: Any) -> str:
    parts: list[str] = []
    for node in p_elem.iter():
        if _local_name(node.tag) in ("t", "delText") and node.text:
            parts.append(node.text)
    return "".join(parts)


def _resolve_target_paragraph_index(
    all_paras: list[Any],
    para_texts: list[str],
    item: dict[str, Any],
) -> int:
    target_text = str(item.get("target_text") or "").strip()
    if target_text:
        for idx, ptext in enumerate(para_texts):
            if target_text in ptext:
                return idx
    raw_idx = item.get("paragraph_index")
    if isinstance(raw_idx, int) and 0 <= raw_idx < len(all_paras):
        return raw_idx
    return 0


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

            for item in valid_items:
                author = str(item.get("author") or "Tilo").strip()[:40] or "Tilo"
                text = str(item.get("text") or "").strip()[:2000]
                initials = str(item.get("initials") or "").strip()[:8] or (
                    "".join(ch for ch in author[:2]).upper() or "TL"
                )
                target_idx = _resolve_target_paragraph_index(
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

                ppr = target_p.find(f"{_W}pPr")
                target_p.insert(1 if ppr is not None else 0, start)
                target_p.append(end)
                target_p.append(ref_r)
                created.append({
                    "comment_id": cid,
                    "paragraph_index": target_idx,
                    "author": author,
                    "date": date_iso,
                    "text": text,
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
    return WordJobResult(
        job_id=job_id,
        op="comments_append",
        status="ok",
        completeness="complete",
        executor=executor,  # type: ignore[arg-type]
        executed_layers=["structure"],
        source_hashes=source_hashes,
        source_digests=source_digests,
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
            "comments": created,
            "output_filename": out_name,
        },
        tool_version=__version__,
    )


__all__ = ["append_native_comments"]
