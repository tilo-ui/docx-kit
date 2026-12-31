"""_word_ops_common.py — Word 内核共享校验、流式 ZIP 安全防线与 XXE 防护工具。

收口：
  - 单文件存在与 50 MiB 体积校验 + SHA-256；
  - 流式 ZIP 成员限长读取与 ZIP 炸弹检测（条目数 ≤ 5,000、压缩比 ≤ 100、单 XML ≤ 64 MiB、总解压 ≤ 300 MiB，
    不轻信 ZIP header 伪造的 `info.file_size`）；
  - `lxml.etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)` 安全 XML 解析；
  - 统一 `make_blocked_result`。
"""

from __future__ import annotations

import io
import os
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Literal, Sequence, Union

from .word_ops_types import SourceDigest, WordFinding, WordJobResult

from . import __version__
from .docx_template_norm import (
    MAX_SINGLE_XML_BYTES,
    MAX_WORD_FILE_BYTES,
    MAX_ZIP_ENTRIES,
    MAX_ZIP_UNCOMPRESSED_BYTES,
    compute_file_sha256,
)

_READ_CHUNK_BYTES = 64 * 1024


def make_blocked_result(
    *,
    job_id: str,
    op: str,
    error_code: str,
    error_message: str,
    executor: str = "cloud_sandbox",
    source_hashes: dict[str, str] | None = None,
    source_digests: list[SourceDigest] | None = None,
    findings: list[WordFinding] | None = None,
    summary: dict[str, Any] | None = None,
    plan_token: str | None = None,
) -> WordJobResult:
    """统一构造阻断态 WordJobResult 信封。"""
    return WordJobResult(
        job_id=job_id,
        op=op,
        status="blocked",
        completeness="complete",
        executor=executor,  # type: ignore[arg-type]
        executed_layers=["structure"],
        source_hashes=dict(source_hashes or {}),
        source_digests=list(source_digests or []),
        findings=list(findings or []),
        summary=dict(summary or {}),
        plan_token=plan_token,
        error_code=error_code,
        error_message=error_message,
        tool_version=__version__,
    )


def validate_input_file(
    path: Path,
    *,
    job_id: str,
    op: str,
    executor: str = "cloud_sandbox",
) -> tuple[str, WordJobResult | None]:
    """校验输入文件存在、体积 ≤ 50 MiB 并计算 SHA-256。"""
    if not path.is_file():
        return "", make_blocked_result(
            job_id=job_id,
            op=op,
            executor=executor,
            error_code="FILE_NOT_FOUND",
            error_message=f"文件不存在: {path.name}",
        )
    if path.stat().st_size > MAX_WORD_FILE_BYTES:
        return "", make_blocked_result(
            job_id=job_id,
            op=op,
            executor=executor,
            error_code="FILE_TOO_LARGE",
            error_message=f"单文件超过 {MAX_WORD_FILE_BYTES // (1024 * 1024)} MiB 上限: {path.name}",
        )
    return compute_file_sha256(path), None


def read_zip_member_bounded(
    zf: zipfile.ZipFile,
    info: zipfile.ZipInfo,
    *,
    max_bytes: int,
) -> bytes:
    """流式分块限长读取 ZIP 成员，防止伪造 header `file_size` 引发解压 OOM。"""
    chunks: list[bytes] = []
    total = 0
    with zf.open(info, "r") as stream:
        while True:
            chunk = stream.read(_READ_CHUNK_BYTES)
            if not chunk:
                break
            total += len(chunk)
            if total > max_bytes:
                raise ValueError(
                    f"ZIP_PART_SIZE_LIMIT: {info.filename} 实际解压体积超出 {max_bytes} 字节上限"
                )
            chunks.append(chunk)
    return b"".join(chunks)


def _consume_zip_member_bounded(
    zf: zipfile.ZipFile,
    info: zipfile.ZipInfo,
    *,
    max_bytes: int,
) -> int:
    """流式分块限长消耗 ZIP 成员并仅累计字节数，避免校验阶段分配整包解压内存。"""
    total = 0
    with zf.open(info, "r") as stream:
        while True:
            chunk = stream.read(_READ_CHUNK_BYTES)
            if not chunk:
                break
            total += len(chunk)
            if total > max_bytes:
                raise ValueError(
                    f"ZIP_PART_SIZE_LIMIT: {info.filename} 实际解压体积超出 {max_bytes} 字节上限"
                )
            if info.compress_size > 0 and total / info.compress_size > 100:
                raise ValueError(
                    f"ZIP_BOMB_SUSPECTED: 检测到异常高压缩比条目: {info.filename}"
                )
    return total


def validate_zip_safety(
    source: Union[Path, bytes],
    *,
    job_id: str,
    op: str,
    executor: str = "cloud_sandbox",
    source_hashes: dict[str, str] | None = None,
) -> WordJobResult | None:
    """验证 ZIP 结构与真实解压总量（防 ZIP 炸弹与伪造头信息，流式零缓冲计数）。"""
    target: Any = (
        io.BytesIO(source) if isinstance(source, (bytes, bytearray)) else source
    )
    try:
        with zipfile.ZipFile(target, "r") as zf:
            infos = zf.infolist()
            if len(infos) > MAX_ZIP_ENTRIES:
                return make_blocked_result(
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
                    continue
                if info.compress_size > 0 and info.file_size / info.compress_size > 100:
                    return make_blocked_result(
                        job_id=job_id,
                        op=op,
                        executor=executor,
                        source_hashes=source_hashes,
                        error_code="ZIP_BOMB_SUSPECTED",
                        error_message=f"检测到异常高压缩比条目: {info.filename}",
                    )
                is_xml = info.filename.lower().endswith(".xml")
                member_limit = (
                    MAX_SINGLE_XML_BYTES if is_xml else MAX_ZIP_UNCOMPRESSED_BYTES
                )
                remaining = MAX_ZIP_UNCOMPRESSED_BYTES - total_actual
                cap = min(member_limit, remaining)
                if cap < 0:
                    return make_blocked_result(
                        job_id=job_id,
                        op=op,
                        executor=executor,
                        source_hashes=source_hashes,
                        error_code="ZIP_UNCOMPRESSED_LIMIT",
                        error_message="压缩包实际解压总量超过 300 MiB 安全上限",
                    )
                try:
                    total_actual += _consume_zip_member_bounded(zf, info, max_bytes=cap)
                except ValueError as exc:
                    msg = str(exc)
                    if msg.startswith("ZIP_BOMB_SUSPECTED:"):
                        code = "ZIP_BOMB_SUSPECTED"
                        msg = msg.removeprefix("ZIP_BOMB_SUSPECTED:").strip()
                    else:
                        code = (
                            "XML_PART_TOO_LARGE" if is_xml else "ZIP_UNCOMPRESSED_LIMIT"
                        )
                    return make_blocked_result(
                        job_id=job_id,
                        op=op,
                        executor=executor,
                        source_hashes=source_hashes,
                        error_code=code,
                        error_message=msg,
                    )
    except (zipfile.BadZipFile, OSError, RuntimeError, EOFError) as exc:
        return make_blocked_result(
            job_id=job_id,
            op=op,
            executor=executor,
            source_hashes=source_hashes,
            error_code="ZIP_CORRUPT",
            error_message=f"文件不是有效的 OOXML/ZIP 容器: {exc}",
        )
    return None


def parse_xml_safe(raw: bytes) -> Any:
    """使用 lxml 安全解析器解析 XML（禁实体扩展、禁网络访问、禁大树）。"""
    from lxml import etree

    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    try:
        return etree.fromstring(raw, parser=parser)
    except etree.XMLSyntaxError as exc:
        line = getattr(exc, "lineno", None)
        col = getattr(exc, "offset", None)
        raise ValueError(
            f"line={line or 'unknown'}, col={col or 'unknown'}: {exc}"
        ) from exc


def build_source_digests(
    shas: Sequence[str], *, ref_kind: str = "local_path"
) -> tuple[dict[str, str], list[SourceDigest]]:
    """构建 source_hashes 与 source_digests 双字段。"""
    hashes = {f"input_{idx}": sha for idx, sha in enumerate(shas)}
    digests = [
        SourceDigest(input_index=idx, ref_kind=ref_kind, sha256=sha)  # type: ignore[arg-type]
        for idx, sha in enumerate(shas)
    ]
    return hashes, digests


WordContainerFormat = Literal[
    "ooxml", "encrypted_ole2", "ole2_doc", "pseudo_text_doc", "unknown"
]


_ENCRYPTED_PACKAGE_MARKER = (
    b"E\x00n\x00c\x00r\x00y\x00p\x00t\x00e\x00d\x00P\x00a\x00c\x00k\x00a\x00g\x00e"
)


def _file_contains_encrypted_marker(fh: Any, head_bytes: bytes) -> bool:
    """有界流式扫描 OLE2 文件中的 EncryptedPackage 标记（常数内存，与字节分支语义一致）。"""
    if _ENCRYPTED_PACKAGE_MARKER in head_bytes:
        return True
    overlap_len = len(_ENCRYPTED_PACKAGE_MARKER) - 1
    prev_tail = head_bytes[-overlap_len:]
    scanned = len(head_bytes)
    while scanned < MAX_WORD_FILE_BYTES:
        chunk = fh.read(_READ_CHUNK_BYTES)
        if not chunk:
            break
        scanned += len(chunk)
        buf = prev_tail + chunk
        if _ENCRYPTED_PACKAGE_MARKER in buf:
            return True
        prev_tail = buf[-overlap_len:]
    return False


def _zip_has_word_document(source: Union[Path, bytes]) -> bool:
    """校验 PK 容器内是否包含核心部件 word/document.xml，避免误把 .xlsx/.pptx/.zip 判为 Word。"""
    target: Any = (
        io.BytesIO(source) if isinstance(source, (bytes, bytearray)) else source
    )
    try:
        with zipfile.ZipFile(target, "r") as zf:
            return "word/document.xml" in zf.namelist()
    except (zipfile.BadZipFile, OSError, RuntimeError, EOFError):
        return False


def detect_word_format(source: Union[Path, bytes]) -> WordContainerFormat:
    """基于文件魔数探测 Word 容器类型，前置识别加密 OLE2、旧版 `.doc` 与伪 Word 文本。"""
    if isinstance(source, (bytes, bytearray)):
        head_bytes = bytes(source[:8192])
        probe_encrypted = _ENCRYPTED_PACKAGE_MARKER in source
    else:
        with source.open("rb") as fh:
            head_bytes = fh.read(8192)
            probe_encrypted = (
                _file_contains_encrypted_marker(fh, head_bytes)
                if head_bytes[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
                else False
            )

    if head_bytes[:4] == b"PK\x03\x04":
        return "ooxml" if _zip_has_word_document(source) else "unknown"
    if head_bytes[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return "encrypted_ole2" if probe_encrypted else "ole2_doc"
    head_lower = head_bytes[:4096].lstrip().lower()
    pseudo_markers = (
        b"<html",
        b"<!doctype html",
        b"<?xml",
        b"mime-version:",
        b"<w:worddocument",
        b"xmlns:w=",
    )
    if head_lower.startswith(b"{\\rtf") or any(m in head_lower for m in pseudo_markers):
        return "pseudo_text_doc"
    return "unknown"


def check_ooxml_container_format(
    path: Path,
    *,
    job_id: str,
    op: str,
    executor: str = "cloud_sandbox",
    source_hashes: dict[str, str] | None = None,
    source_digests: list[SourceDigest] | None = None,
) -> WordJobResult | None:
    """在 ZIP 解压前校验文件魔数，对加密件、旧版 `.doc` 与伪 Word 给出精准阻断码。"""
    fmt = detect_word_format(path)
    if fmt == "ooxml":
        return None
    mapping = {
        "encrypted_ole2": (
            "WORD_FILE_ENCRYPTED",
            f"检测到已加密的 Word 文档，请先取消密码保护后重试: {path.name}",
        ),
        "ole2_doc": (
            "LEGACY_DOC_UNSUPPORTED",
            f"旧版二进制 .doc 格式暂不支持直接解析，请先另存为 .docx 后重试: {path.name}",
        ),
        "pseudo_text_doc": (
            "PSEUDO_WORD_FORMAT",
            f"检测到伪 Word 文档（实为 HTML/XML/RTF/MHT 文本），请先另存为标准 .docx 后重试: {path.name}",
        ),
        "unknown": (
            "ZIP_CORRUPT",
            f"文件不是有效的 OOXML/ZIP 容器: {path.name}",
        ),
    }
    code, msg = mapping[fmt]
    return make_blocked_result(
        job_id=job_id,
        op=op,
        executor=executor,
        source_hashes=source_hashes,
        source_digests=source_digests,
        error_code=code,
        error_message=msg,
    )


def atomic_write_bytes(target: Path, data: bytes) -> None:
    """在目标同目录写入临时文件后通过 `os.replace` 原子落盘，避免留下半成品文件。"""
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp_fd, tmp_name = tempfile.mkstemp(dir=target.parent, suffix=".tmp")
    try:
        with os.fdopen(tmp_fd, "wb") as f:
            f.write(data)
        os.replace(tmp_name, target)
    except Exception:
        if os.path.exists(tmp_name):
            os.unlink(tmp_name)
        raise


def md_inline_safe(text: str) -> str:
    """转义 Markdown 行内敏感字符，防止 `~` 触发删除线或 `<tag>` 被吞。"""
    return (
        (text or "")
        .replace("\n", " ")
        .replace("~", "\\~")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .strip()
    )


__all__ = [
    "WordContainerFormat",
    "atomic_write_bytes",
    "build_source_digests",
    "check_ooxml_container_format",
    "detect_word_format",
    "make_blocked_result",
    "md_inline_safe",
    "parse_xml_safe",
    "read_zip_member_bounded",
    "validate_input_file",
    "validate_zip_safety",
]
