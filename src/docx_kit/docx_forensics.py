"""docx_kit.docx_forensics — 损坏 Word 文档分层取证诊断与有界内容抢救。

红线：
  - 先流式计算原件 SHA-256，全流程仅在隔离临时副本上操作，绝不修改原件；
  - 强制资源上限：单文件 ≤ 50 MiB、ZIP 条目 ≤ 5,000、解压总量 ≤ 300 MiB、单 XML ≤ 64 MiB、压缩比 > 100 拦截；
  - 五层确定性取证：ZIP 容器魔数/中央目录/CRC → `[Content_Types].xml` → 核心 XML 语法行列定位 → `_rels` 断链/循环 → 媒体与容错正文提取；
  - 诚实交付底线：所有抢救产物强制 `is_incomplete_rescue=True`、`missing_items=[...]`、文件名带 `_抢救件`，结果标 `completeness="partial_rescued"`。
"""

from __future__ import annotations

import html
import json
import re
import shutil
import struct
import tempfile
import zipfile
import zlib
from datetime import datetime, timezone, timedelta
from pathlib import Path

from docx import Document

from .word_ops_types import (
    SourceDigest,
    WordArtifactMeta,
    WordFinding,
    WordJobResult,
)

from . import __version__
from ._word_ops_common import (
    parse_xml_safe,
    read_zip_member_bounded,
    validate_input_file,
)
from .docx_template_norm import (
    MAX_SINGLE_XML_BYTES,
    MAX_ZIP_ENTRIES,
    MAX_ZIP_UNCOMPRESSED_BYTES,
    compute_file_sha256,
)

_CORE_XML_TARGETS = (
    "word/document.xml",
    "word/styles.xml",
    "word/numbering.xml",
    "word/footnotes.xml",
    "word/endnotes.xml",
)
_CST = timezone(timedelta(hours=8))


def _now_cst_iso() -> str:
    return datetime.now(_CST).replace(tzinfo=None).isoformat()


def _detect_magic(head: bytes) -> str:
    if head.startswith(b"PK\x03\x04"):
        return "zip"
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        return "ole2_doc"
    if b"%PDF-" in head[:4096]:
        return "pdf"
    if head.startswith(b"Rar!\x1a\x07"):
        return "rar"
    if head.startswith(b"7z\xbc\xaf\x27\x1c"):
        return "7z"
    if head[:5].lower() == b"{\\rtf":
        return "rtf"
    return "unknown"


def _regex_rescue_text(raw_xml: bytes) -> list[str]:
    text = raw_xml.decode("utf-8", errors="ignore")
    paras: list[str] = []
    for p_match in re.finditer(r"<w:p\b[^>]*>(.*?)</w:p>", text, flags=re.DOTALL):
        chunks = [
            html.unescape(c)
            for c in re.findall(r"<w:t\b[^>]*>([^<]*)</w:t>", p_match.group(1))
        ]
        line = "".join(chunks).strip()
        if line:
            paras.append(line)
    if not paras:
        fallback = "".join(
            html.unescape(c) for c in re.findall(r"<w:t\b[^>]*>([^<]*)</w:t>", text)
        ).strip()
        if fallback:
            paras.append(fallback)
    return paras


def _recover_entries_from_local_headers(
    raw_zip: bytes,
) -> tuple[dict[str, bytes], list[str], list[str]]:
    """当 ZIP 中央目录缺失/截断时，有界顺序扫描 local file header (`PK\\x03\\x04`) 抢救可读条目。"""
    sig = b"PK\x03\x04"
    recovered: dict[str, bytes] = {}
    partial_entries: list[str] = []
    corrupt_entries: list[str] = []
    pos = 0
    total_len = len(raw_zip)
    total_out = 0
    count = 0

    while (
        pos + 30 <= total_len
        and count < MAX_ZIP_ENTRIES
        and total_out < MAX_ZIP_UNCOMPRESSED_BYTES
    ):
        idx = raw_zip.find(sig, pos)
        if idx == -1 or idx + 30 > total_len:
            break
        try:
            (
                _sig,
                _ver,
                flags,
                method,
                _mod_time,
                _mod_date,
                _crc,
                comp_size,
                uncomp_size,
                fname_len,
                extra_len,
            ) = struct.unpack_from("<4sHHHHHIIIHH", raw_zip, idx)
        except struct.error:
            break

        header_end = idx + 30 + fname_len + extra_len
        if fname_len == 0 or fname_len > 1024 or header_end > total_len:
            pos = idx + 4
            continue

        try:
            name = raw_zip[idx + 30 : idx + 30 + fname_len].decode(
                "utf-8", errors="ignore"
            )
        except Exception:
            pos = idx + 4
            continue
        if not name or name.endswith("/") or ".." in name.split("/"):
            pos = header_end
            continue

        count += 1
        is_xml = name.lower().endswith(".xml")
        member_cap = min(
            MAX_SINGLE_XML_BYTES if is_xml else MAX_ZIP_UNCOMPRESSED_BYTES,
            max(0, MAX_ZIP_UNCOMPRESSED_BYTES - total_out),
        )
        has_dd = bool(flags & 0x08)
        if not has_dd and comp_size > 0 and header_end + comp_size <= total_len:
            payload = raw_zip[header_end : header_end + comp_size]
            next_pos = header_end + comp_size
        else:
            # 数据描述符或尾部截断：截取到下一个 local header 或 EOF
            next_sig = raw_zip.find(sig, header_end)
            end_bound = next_sig if next_sig != -1 else total_len
            payload = raw_zip[header_end:end_bound]
            next_pos = end_bound

        if method == 0:
            if len(payload) > member_cap:
                corrupt_entries.append(name)
                pos = next_pos
                continue
            recovered[name] = payload
            total_out += len(payload)
            if not has_dd and comp_size > len(payload):
                partial_entries.append(name)
        elif method == 8:
            decomp = zlib.decompressobj(-15)
            chunks: list[bytes] = []
            out_len = 0
            truncated = False
            overflow = False
            try:
                view = memoryview(payload)
                step = 65536
                for off in range(0, len(view), step):
                    block = bytes(view[off : off + step])
                    out = decomp.decompress(block, max(1, member_cap - out_len + 1))
                    if out:
                        out_len += len(out)
                        if out_len > member_cap:
                            overflow = True
                            break
                        chunks.append(out)
                if not overflow:
                    tail = decomp.flush(max(1, member_cap - out_len + 1))
                    if tail:
                        out_len += len(tail)
                        if out_len > member_cap:
                            overflow = True
                        else:
                            chunks.append(tail)
                    if not decomp.eof:
                        truncated = True
            except zlib.error:
                truncated = True
            if overflow:
                corrupt_entries.append(name)
            else:
                data = b"".join(chunks)
                if data:
                    recovered[name] = data
                    total_out += len(data)
                    if truncated or (
                        not has_dd and uncomp_size > 0 and len(data) < uncomp_size
                    ):
                        partial_entries.append(name)
                else:
                    corrupt_entries.append(name)
        else:
            corrupt_entries.append(name)

        pos = max(next_pos, idx + 4)

    return recovered, partial_entries, corrupt_entries


def _resolve_rel_target(rels_path: str, target: str) -> str:
    base_dir = Path(rels_path).parent.parent
    cleaned = target.lstrip("/")
    if target.startswith("/"):
        return cleaned
    parts: list[str] = []
    for seg in (base_dir / cleaned).as_posix().split("/"):
        if not seg or seg == ".":
            continue
        if seg == "..":
            if parts:
                parts.pop()
        else:
            parts.append(seg)
    return "/".join(parts)


def diagnose_docx(
    source_path: Path | str,
    out_dir: Path | str,
    *,
    rescue_text: bool = True,
    rescue_media: bool = True,
    rebuild_docx: bool = True,
    job_id: str = "diagnose-cli",
    executor: str = "cloud_sandbox",
    operator_user_id: str | None = None,
) -> WordJobResult:
    """对疑似损坏的 `.docx` 执行五层只读取证诊断与有界抢救。"""
    src = Path(source_path)
    src_sha, err = validate_input_file(
        src, job_id=job_id, op="diagnose", executor=executor
    )
    if err is not None:
        return err
    file_size = src.stat().st_size
    executed_at = _now_cst_iso()
    tmp_dir = Path(tempfile.mkdtemp(prefix="tilo-forensics-"))
    work_copy = tmp_dir / src.name
    shutil.copy2(src, work_copy)

    findings: list[WordFinding] = []
    missing_items: list[str] = []
    rescued_paragraphs: list[str] = []
    intact_media: list[tuple[str, bytes]] = []
    corrupt_media: list[str] = []
    artifacts: list[WordArtifactMeta] = []
    target_dir = Path(out_dir)
    target_dir.mkdir(parents=True, exist_ok=True)
    magic = "unknown"

    try:
        with work_copy.open("rb") as f:
            magic = _detect_magic(f.read(4096))
        if magic != "zip":
            findings.append(
                WordFinding(
                    severity="blocking",
                    code="WRONG_FILE_SIGNATURE",
                    layer="zip_container",
                    location=src.name,
                    message=f"文件实际魔数类型为「{magic}」，不是有效的 .docx ZIP 容器（可能误改后缀或文件头被破坏）",
                )
            )
            missing_items.append(f"容器层无法按 .docx 打开（检测格式: {magic}）")
        else:
            try:
                zf = zipfile.ZipFile(work_copy, "r")
            except zipfile.BadZipFile as exc:
                findings.append(
                    WordFinding(
                        severity="blocking",
                        code="ZIP_CENTRAL_DIR_CORRUPT",
                        layer="zip_container",
                        location=src.name,
                        message=f"ZIP 中央目录已损坏或被截断: {exc}",
                    )
                )
                missing_items.append("ZIP 中央目录损坏，无法完整枚举包内文档部件")
                zf = None

            good_bytes: dict[str, bytes] = {}
            entry_names: set[str] = set()
            zip_open_ok = False

            if zf is not None:
                zip_open_ok = True
                with zf:
                    infos = zf.infolist()
                    if len(infos) > MAX_ZIP_ENTRIES:
                        return WordJobResult(
                            job_id=job_id,
                            op="diagnose",
                            status="blocked",
                            source_hashes={"input_0": src_sha},
                            error_code="ZIP_ENTRY_LIMIT",
                            error_message="压缩包条目数超出安全上限",
                            tool_version=__version__,
                        )
                    total_uncompressed = 0
                    for info in infos:
                        total_uncompressed += info.file_size
                        if (
                            info.compress_size > 0
                            and info.file_size / info.compress_size > 100
                        ):
                            return WordJobResult(
                                job_id=job_id,
                                op="diagnose",
                                status="blocked",
                                source_hashes={"input_0": src_sha},
                                error_code="ZIP_BOMB_SUSPECTED",
                                error_message=f"检测到异常高压缩比条目: {info.filename}",
                                tool_version=__version__,
                            )
                        if (
                            info.file_size > MAX_SINGLE_XML_BYTES
                            and info.filename.lower().endswith(".xml")
                        ):
                            findings.append(
                                WordFinding(
                                    severity="blocking",
                                    code="XML_PART_TOO_LARGE",
                                    layer="core_xml",
                                    location=info.filename,
                                    message="单个 XML 部件超过 64 MiB 安全上限",
                                )
                            )
                            missing_items.append(info.filename)
                    if total_uncompressed > MAX_ZIP_UNCOMPRESSED_BYTES:
                        return WordJobResult(
                            job_id=job_id,
                            op="diagnose",
                            status="blocked",
                            source_hashes={"input_0": src_sha},
                            error_code="ZIP_UNCOMPRESSED_LIMIT",
                            error_message="压缩包解压总量超过 300 MiB 安全上限",
                            tool_version=__version__,
                        )

                    entry_names = {i.filename for i in infos}
                    actual_total = 0
                    for info in infos:
                        if info.is_dir():
                            continue
                        is_xml = info.filename.lower().endswith(".xml")
                        member_cap = min(
                            MAX_SINGLE_XML_BYTES
                            if is_xml
                            else MAX_ZIP_UNCOMPRESSED_BYTES,
                            max(0, MAX_ZIP_UNCOMPRESSED_BYTES - actual_total),
                        )
                        try:
                            data = read_zip_member_bounded(
                                zf, info, max_bytes=member_cap
                            )
                            actual_total += len(data)
                            good_bytes[info.filename] = data
                        except ValueError as exc:
                            findings.append(
                                WordFinding(
                                    severity="blocking",
                                    code="ZIP_UNCOMPRESSED_LIMIT",
                                    layer="zip_container",
                                    location=info.filename,
                                    message=f"条目实际解压体积超出安全上限（防 ZIP 炸弹）: {exc}",
                                )
                            )
                            missing_items.append(info.filename)
                            if info.filename.startswith("word/media/"):
                                corrupt_media.append(info.filename)
                        except (
                            zipfile.BadZipFile,
                            RuntimeError,
                            OSError,
                            EOFError,
                        ) as exc:
                            findings.append(
                                WordFinding(
                                    severity="blocking",
                                    code="ZIP_CRC_ERROR",
                                    layer="zip_container",
                                    location=info.filename,
                                    message=f"条目 CRC 或读取失败: {exc}",
                                )
                            )
                            missing_items.append(info.filename)
                            if info.filename.startswith("word/media/"):
                                corrupt_media.append(info.filename)
            else:
                # 中央目录损坏/尾部截断：执行有界 local-file-header 顺序扫描抢救
                recovered, partial_entries, corrupt_entries = (
                    _recover_entries_from_local_headers(work_copy.read_bytes())
                )
                good_bytes = recovered
                entry_names = set(recovered.keys())
                for pname in partial_entries:
                    missing_items.append(f"{pname}（仅抢救出部分截断数据）")
                for cname in corrupt_entries:
                    missing_items.append(cname)
                    if cname.startswith("word/media/"):
                        corrupt_media.append(cname)

            if good_bytes or zip_open_ok:
                # 第 2 层：[Content_Types].xml
                ct_data = good_bytes.get("[Content_Types].xml")
                if ct_data is None:
                    findings.append(
                        WordFinding(
                            severity="blocking",
                            code="CONTENT_TYPES_MISSING",
                            layer="content_types",
                            location="[Content_Types].xml",
                            message="缺少 [Content_Types].xml 关键声明文件",
                        )
                    )
                    missing_items.append("[Content_Types].xml")
                else:
                    try:
                        parse_xml_safe(ct_data)
                    except ValueError as exc:
                        findings.append(
                            WordFinding(
                                severity="blocking",
                                code="CONTENT_TYPES_MALFORMED",
                                layer="content_types",
                                location=f"[Content_Types].xml ({exc})",
                                message=f"[Content_Types].xml 语法损坏: {exc}",
                            )
                        )
                        missing_items.append("[Content_Types].xml")

                # 第 3 层：核心 XML 语法定位
                xml_check_list = list(_CORE_XML_TARGETS) + [
                    n
                    for n in sorted(entry_names)
                    if re.match(r"^word/(?:header|footer)\d*\.xml$", n)
                ]
                for part in xml_check_list:
                    if part == "word/document.xml" and part not in entry_names:
                        findings.append(
                            WordFinding(
                                severity="blocking",
                                code="CORE_XML_MISSING",
                                layer="core_xml",
                                location=part,
                                message="缺少核心正文部件 word/document.xml",
                            )
                        )
                        missing_items.append(part)
                        continue
                    raw_part = good_bytes.get(part)
                    if raw_part is None:
                        continue
                    try:
                        parse_xml_safe(raw_part)
                    except ValueError as exc:
                        findings.append(
                            WordFinding(
                                severity="blocking",
                                code="CORE_XML_SYNTAX_ERROR",
                                layer="core_xml",
                                location=f"{part} ({exc})",
                                message=f"XML 语法错误: {exc}",
                            )
                        )
                        missing_items.append(part)

                # 第 4 层：关系层断链与循环检测
                graph: dict[str, set[str]] = {}
                for rels_path in ("_rels/.rels", "word/_rels/document.xml.rels"):
                    raw_rels = good_bytes.get(rels_path)
                    if raw_rels is None:
                        continue
                    try:
                        rels_root = parse_xml_safe(raw_rels)
                    except ValueError as exc:
                        findings.append(
                            WordFinding(
                                severity="warning",
                                code="RELS_MALFORMED",
                                layer="relationships",
                                location=f"{rels_path} ({exc})",
                                message=f"关系文件 XML 损坏: {exc}",
                            )
                        )
                        continue
                    src_node = (
                        "ROOT" if rels_path == "_rels/.rels" else "word/document.xml"
                    )
                    for rel in rels_root.iter():
                        if not rel.tag.endswith("Relationship"):
                            continue
                        mode = rel.attrib.get("TargetMode", "")
                        target = rel.attrib.get("Target", "")
                        if mode.lower() == "external" or not target:
                            continue
                        resolved = _resolve_rel_target(rels_path, target)
                        graph.setdefault(src_node, set()).add(resolved)
                        if resolved == src_node:
                            findings.append(
                                WordFinding(
                                    severity="blocking",
                                    code="RELS_CYCLE_DETECTED",
                                    layer="relationships",
                                    location=f"{rels_path} -> {target}",
                                    message=f"检测到关系循环引用: {resolved}",
                                )
                            )
                        elif resolved not in entry_names:
                            findings.append(
                                WordFinding(
                                    severity="warning",
                                    code="RELS_BROKEN_TARGET",
                                    layer="relationships",
                                    location=f"{rels_path} -> {target}",
                                    message=f"关系引用目标缺失: {resolved}",
                                )
                            )

                # 第 5 层：媒体清单与容错正文提取
                for name, data in sorted(good_bytes.items()):
                    if name.startswith("word/media/"):
                        intact_media.append((name, data))

                doc_xml = good_bytes.get("word/document.xml")
                if doc_xml is not None:
                    if zip_open_ok:
                        try:
                            parse_xml_safe(doc_xml)
                            doc_obj = Document(str(work_copy))
                            for p in doc_obj.paragraphs:
                                txt = (p.text or "").strip()
                                if txt:
                                    rescued_paragraphs.append(txt)
                            for tbl in doc_obj.tables:
                                for row in tbl.rows:
                                    row_txt = " | ".join(
                                        (c.text or "").strip() for c in row.cells
                                    ).strip()
                                    if row_txt:
                                        rescued_paragraphs.append(row_txt)
                        except Exception:  # noqa: BLE001 - 损坏 XML 走正则容错抢救
                            rescued_paragraphs = _regex_rescue_text(doc_xml)
                    else:
                        rescued_paragraphs = _regex_rescue_text(doc_xml)

        missing_items = sorted(set(missing_items))
        has_damage = any(f.severity == "blocking" for f in findings) or bool(
            missing_items
        )

        # 输出诊断报告（.json + .md）
        report_payload = {
            "source_filename": src.name,
            "source_sha256": src_sha,
            "file_size": file_size,
            "detected_magic": magic,
            "has_damage": has_damage,
            "missing_items": missing_items,
            "intact_media_count": len(intact_media),
            "corrupt_media": corrupt_media,
            "rescued_paragraph_count": len(rescued_paragraphs),
            "tool_version": __version__,
            "executed_at": executed_at,
            "operator_user_id": operator_user_id,
            "findings": [f.model_dump() for f in findings],
            "disclaimer": "本报告仅提供有界取证与可提取内容抢救，不承诺对物理截断、密文损坏或二进制覆盖文件的通用无损修复。",
        }
        rep_json_path = target_dir / "diagnostic_report.json"
        rep_json_path.write_text(
            json.dumps(report_payload, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        artifacts.append(
            WordArtifactMeta(
                role="diagnostic_report",
                filename="diagnostic_report.json",
                sha256=compute_file_sha256(rep_json_path),
                byte_size=rep_json_path.stat().st_size,
            )
        )

        md_lines = [
            f"# 文档取证诊断报告：{src.name}",
            "",
            f"- **原文件 SHA-256**：`{src_sha}`",
            f"- **检测容器类型**：`{magic}`",
            f"- **诊断时间**：{executed_at}",
            f"- **工具版本**：`{__version__}`",
            f"- **可提取段落/表格行**：{len(rescued_paragraphs)}",
            f"- **完好媒体数**：{len(intact_media)}（损坏 {len(corrupt_media)}）",
            "",
            "> 本工具仅提供有界抢救产物（可能缺失样式/部分内容），不承诺对任意损坏文件的通用无损修复。",
            "",
        ]
        if missing_items:
            md_lines.append("## 丢失/损坏部件清单")
            for item in missing_items:
                md_lines.append(f"- {item}")
            md_lines.append("")
        if findings:
            md_lines.append("## 诊断明细")
            for f in findings[:100]:
                md_lines.append(
                    f"- `[{f.severity}] {f.code}` ({f.location})：{f.message}"
                )
            md_lines.append("")
        rep_md_path = target_dir / "diagnostic_report.md"
        rep_md_path.write_text("\n".join(md_lines) + "\n", encoding="utf-8")
        artifacts.append(
            WordArtifactMeta(
                role="diagnostic_report_markdown",
                filename="diagnostic_report.md",
                sha256=compute_file_sha256(rep_md_path),
                byte_size=rep_md_path.stat().st_size,
            )
        )

        # 有界抢救产物（仅在检测到损坏时生成，全部强制 is_incomplete_rescue=True 与 _抢救件 后缀）
        if has_damage and rescue_text and rescued_paragraphs:
            rescue_md_name = f"{src.stem}_抢救件.md"
            rescue_md_path = target_dir / rescue_md_name
            header = (
                "> 【有界抢救产物】可能缺失版式、表格结构或部分受损内容，"
                f"原件 SHA-256: `{src_sha}`\n\n"
            )
            rescue_md_path.write_text(
                header + "\n\n".join(rescued_paragraphs) + "\n", encoding="utf-8"
            )
            artifacts.append(
                WordArtifactMeta(
                    role="rescued_text",
                    filename=rescue_md_name,
                    sha256=compute_file_sha256(rescue_md_path),
                    byte_size=rescue_md_path.stat().st_size,
                    is_incomplete_rescue=True,
                    missing_items=list(missing_items),
                )
            )

        if has_damage and rescue_media and intact_media:
            media_zip_name = f"{src.stem}_完好媒体_抢救件.zip"
            media_zip_path = target_dir / media_zip_name
            with zipfile.ZipFile(media_zip_path, "w", zipfile.ZIP_DEFLATED) as zmedia:
                for mname, mdata in intact_media:
                    zmedia.writestr(Path(mname).name, mdata)
            artifacts.append(
                WordArtifactMeta(
                    role="rescue_media_zip",
                    filename=media_zip_name,
                    sha256=compute_file_sha256(media_zip_path),
                    byte_size=media_zip_path.stat().st_size,
                    is_incomplete_rescue=True,
                    missing_items=list(corrupt_media or missing_items),
                )
            )

        if rebuild_docx and rescued_paragraphs and has_damage:
            rebuilt_name = f"{src.stem}_抢救件.docx"
            rebuilt_path = target_dir / rebuilt_name
            rebuilt = Document()
            rebuilt.add_paragraph(
                "【有界抢救产物】本文件由可提取文本重建，可能缺失原样式或部分内容。"
            )
            for line in rescued_paragraphs:
                rebuilt.add_paragraph(line)
            rebuilt.save(str(rebuilt_path))
            artifacts.append(
                WordArtifactMeta(
                    role="rescued_docx",
                    filename=rebuilt_name,
                    sha256=compute_file_sha256(rebuilt_path),
                    byte_size=rebuilt_path.stat().st_size,
                    is_incomplete_rescue=True,
                    missing_items=list(missing_items),
                )
            )

        completeness = (
            "partial_rescued"
            if (has_damage and (rescued_paragraphs or intact_media))
            else "complete"
        )
        status = (
            "ok" if (not has_damage or completeness == "partial_rescued") else "blocked"
        )
        return WordJobResult(
            job_id=job_id,
            op="diagnose",
            status=status,  # type: ignore[arg-type]
            completeness=completeness,  # type: ignore[arg-type]
            executor=executor,  # type: ignore[arg-type]
            executed_layers=["structure"],
            source_hashes={"input_0": src_sha},
            source_digests=[
                SourceDigest(input_index=0, ref_kind="local_path", sha256=src_sha)
            ],
            findings=findings,
            artifacts=artifacts,
            summary=report_payload,
            tool_version=__version__,
            executed_at=executed_at,
            operator_user_id=operator_user_id,
        )
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


__all__ = ["diagnose_docx"]
