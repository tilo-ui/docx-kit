"""docx_kit.docx_template_norm — `.dotx` 模板副本规范化与含宏模板拒绝工具。

职责：
  1. 校验 OOXML ZIP 结构并拦截含宏模板（`.dotm` 或包含 `word/vbaProject.bin`）；
  2. 将 `.dotx`（`template.main+xml`）在隔离内存/副本中规范化为 `document.main+xml`，绝不改写原文件。
"""

from __future__ import annotations

import hashlib
import io
import tempfile
import zipfile
from pathlib import Path
from typing import Union

MAX_WORD_FILE_BYTES = 50 * 1024 * 1024
MAX_ZIP_ENTRIES = 5000
MAX_ZIP_UNCOMPRESSED_BYTES = 300 * 1024 * 1024
MAX_SINGLE_XML_BYTES = 64 * 1024 * 1024

_TEMPLATE_MAIN_CT = (
    b"application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"
)
_DOCUMENT_MAIN_CT = (
    b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
)
_MACRO_MAIN_CT = b"application/vnd.ms-word.template.macroEnabledTemplate.main+xml"
_DOC_MACRO_MAIN_CT = b"application/vnd.ms-word.document.macroEnabled.main+xml"


class TemplateValidationError(ValueError):
    """模板格式或安全校验失败。"""

    def __init__(self, code: str, message: str) -> None:
        super().__init__(message)
        self.code = code
        self.message = message


def compute_bytes_sha256(data: bytes) -> str:
    """计算字节流 SHA-256 小写十六进制摘要。"""
    return hashlib.sha256(data).hexdigest()


def compute_file_sha256(path: Path | str) -> str:
    """流式计算文件 SHA-256 小写十六进制摘要。"""
    hasher = hashlib.sha256()
    with Path(path).open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            hasher.update(chunk)
    return hasher.hexdigest()


def normalize_template_bytes(raw: bytes, *, filename: str = "") -> tuple[bytes, bool]:
    """校验并规范化 `.docx` / `.dotx` 字节流（内存副本，不修改外部文件）。

    Returns:
        (normalized_bytes, was_dotx_normalized)
    """
    if not raw:
        raise TemplateValidationError("TEMPLATE_EMPTY", "模板文件为空")
    if len(raw) > MAX_WORD_FILE_BYTES:
        raise TemplateValidationError(
            "FILE_TOO_LARGE",
            f"模板文件超过 {MAX_WORD_FILE_BYTES // (1024 * 1024)} MiB 上限",
        )
    if filename.lower().endswith((".dotm", ".docm")):
        raise TemplateValidationError(
            "TEMPLATE_MACRO_FORBIDDEN", "禁止使用含宏的 Word 模板（.dotm/.docm）"
        )
    if not raw.startswith(b"PK\x03\x04"):
        raise TemplateValidationError(
            "TEMPLATE_NOT_OOXML", "文件不是有效的 OOXML（.docx/.dotx）压缩包"
        )

    from ._word_ops_common import read_zip_member_bounded

    try:
        with zipfile.ZipFile(io.BytesIO(raw), "r") as zin:
            infos = zin.infolist()
            if len(infos) > MAX_ZIP_ENTRIES:
                raise TemplateValidationError(
                    "ZIP_ENTRY_LIMIT", "模板压缩包条目数量超过安全上限"
                )
            names = {info.filename for info in infos}
            for info in infos:
                if info.compress_size > 0 and info.file_size / info.compress_size > 100:
                    raise TemplateValidationError(
                        "ZIP_BOMB_SUSPECTED", f"压缩比异常可疑: {info.filename}"
                    )

            for name in names:
                lower = name.lower()
                if "vbaproject.bin" in lower or lower.endswith(".vba"):
                    raise TemplateValidationError(
                        "TEMPLATE_MACRO_FORBIDDEN", "检测到 VBA 宏部件，已拒绝加载"
                    )
            if "[Content_Types].xml" not in names or "word/document.xml" not in names:
                raise TemplateValidationError(
                    "TEMPLATE_STRUCTURE_INVALID",
                    "缺少 [Content_Types].xml 或 word/document.xml",
                )

            member_bytes: dict[str, bytes] = {}
            total_actual = 0
            for info in infos:
                if info.is_dir():
                    continue
                is_xml = info.filename.lower().endswith(".xml")
                member_limit = (
                    MAX_SINGLE_XML_BYTES if is_xml else MAX_ZIP_UNCOMPRESSED_BYTES
                )
                remaining = MAX_ZIP_UNCOMPRESSED_BYTES - total_actual
                cap = min(member_limit, remaining)
                if cap < 0:
                    raise TemplateValidationError(
                        "ZIP_UNCOMPRESSED_LIMIT", "解压总量超出安全上限"
                    )
                try:
                    data = read_zip_member_bounded(zin, info, max_bytes=cap)
                except ValueError as exc:
                    code = "XML_PART_TOO_LARGE" if is_xml else "ZIP_UNCOMPRESSED_LIMIT"
                    raise TemplateValidationError(code, str(exc)) from exc
                total_actual += len(data)
                member_bytes[info.filename] = data

            content_types = member_bytes["[Content_Types].xml"]
            if _MACRO_MAIN_CT in content_types or _DOC_MACRO_MAIN_CT in content_types:
                raise TemplateValidationError(
                    "TEMPLATE_MACRO_FORBIDDEN", "检测到启用宏的内容类型，已拒绝加载"
                )

            if _TEMPLATE_MAIN_CT not in content_types:
                return raw, False

            patched_ct = content_types.replace(_TEMPLATE_MAIN_CT, _DOCUMENT_MAIN_CT)
            out_buf = io.BytesIO()
            with zipfile.ZipFile(
                out_buf, "w", compression=zipfile.ZIP_DEFLATED
            ) as zout:
                for info in infos:
                    if info.is_dir():
                        continue
                    data = (
                        patched_ct
                        if info.filename == "[Content_Types].xml"
                        else member_bytes[info.filename]
                    )
                    zout.writestr(info, data)
            return out_buf.getvalue(), True
    except TemplateValidationError:
        raise
    except (zipfile.BadZipFile, OSError, KeyError) as exc:
        raise TemplateValidationError(
            "TEMPLATE_CORRUPT", f"模板文件已损坏或无法解析: {exc}"
        ) from exc


def normalize_template_copy(
    source: Union[Path, str, bytes, bytearray],
    *,
    out_dir: Path | str | None = None,
    filename: str = "",
) -> tuple[Path, bool, str]:
    """在隔离目录生成规范化副本，返回 `(copy_path, was_dotx_normalized, source_sha256)`。"""
    if isinstance(source, (bytes, bytearray)):
        raw = bytes(source)
        name = filename or "template.docx"
    else:
        src_path = Path(source)
        if not src_path.is_file():
            raise FileNotFoundError(f"模板文件不存在: {src_path}")
        if src_path.stat().st_size > MAX_WORD_FILE_BYTES:
            raise TemplateValidationError(
                "FILE_TOO_LARGE",
                f"模板文件超过 {MAX_WORD_FILE_BYTES // (1024 * 1024)} MiB 上限",
            )
        raw = src_path.read_bytes()
        name = filename or src_path.name

    source_sha256 = compute_bytes_sha256(raw)
    normalized_bytes, was_normalized = normalize_template_bytes(raw, filename=name)
    target_dir = (
        Path(out_dir)
        if out_dir is not None
        else Path(tempfile.mkdtemp(prefix="tilo-tmpl-"))
    )
    target_dir.mkdir(parents=True, exist_ok=True)
    stem = Path(name).stem or "template"
    copy_path = target_dir / f"{stem}_normalized.docx"
    copy_path.write_bytes(normalized_bytes)
    return copy_path, was_normalized, source_sha256


__all__ = [
    "MAX_SINGLE_XML_BYTES",
    "MAX_WORD_FILE_BYTES",
    "MAX_ZIP_ENTRIES",
    "MAX_ZIP_UNCOMPRESSED_BYTES",
    "TemplateValidationError",
    "compute_bytes_sha256",
    "compute_file_sha256",
    "normalize_template_bytes",
    "normalize_template_copy",
]
