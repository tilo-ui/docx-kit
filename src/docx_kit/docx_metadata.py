"""
docx_kit.docx_metadata — Tilo 托管 `.docx` 版式快照元数据（customXml）

职责：把「文种 / 用户模板快照 / 快照版本」等非可见信息写入 `docProps/custom.xml`，
供后端协同导入与沙箱构件深链统一识别 `tilo_managed`，不污染正文。

实现约束：python-docx 无 custom properties API，这里以 zip 重写方式追加 OPC 部件，
保持正文与既有构件字节不变。
"""
from __future__ import annotations

import io
import json
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

_METADATA_PROPERTY_NAME = "tilo_metadata"
_CUSTOM_PART = "docProps/custom.xml"
_RELS_PART = "_rels/.rels"
_CONTENT_TYPES_PART = "[Content_Types].xml"
_CUSTOM_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
)

_CUSTOM_XML_TEMPLATE = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
    "<property fmtid=\"{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}\" pid=\"2\" "
    'name="{name}"><vt:lpwstr>{value}</vt:lpwstr></property></Properties>'
)


def _xml_escape(value: str) -> str:
    return (
        value.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def build_metadata(
    *,
    genre: str,
    settings_snapshot: dict[str, Any] | None = None,
    snapshot_version: str = "1.0",
    extra: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """构造标准化元数据字典（`tilo_managed` 恒为 True）。"""
    metadata: dict[str, Any] = {
        "tilo_managed": True,
        "tilo_genre": genre,
        "snapshot_version": snapshot_version,
        "template_snapshot": dict(settings_snapshot or {}),
        "created_at": datetime.now(timezone.utc).isoformat(),
    }
    if extra:
        metadata["extra"] = dict(extra)
    return metadata


def write_docx_metadata(
    docx_path: Path | str,
    metadata: dict[str, Any],
    *,
    settings_snapshot: dict[str, Any] | None = None,
) -> Path:
    """把元数据写入 `.docx` 的 `docProps/custom.xml`（幂等覆盖同名属性）。"""
    path = Path(docx_path)
    payload = dict(metadata)
    payload.setdefault("tilo_managed", True)
    if settings_snapshot is not None:
        payload["template_snapshot"] = dict(settings_snapshot)
    payload.setdefault("snapshot_version", "1.0")
    payload.setdefault("created_at", datetime.now(timezone.utc).isoformat())

    raw_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    custom_xml = _CUSTOM_XML_TEMPLATE.format(
        name=_METADATA_PROPERTY_NAME, value=_xml_escape(raw_json)
    )

    with zipfile.ZipFile(path) as source:
        entries = {name: source.read(name) for name in source.namelist()}

    entries[_CUSTOM_PART] = custom_xml.encode("utf-8")
    entries[_CONTENT_TYPES_PART] = _ensure_content_type_override(
        entries.get(_CONTENT_TYPES_PART, b"")
    )
    entries[_RELS_PART] = _ensure_custom_properties_relationship(
        entries.get(_RELS_PART, b"")
    )

    fd, temp_name = tempfile.mkstemp(suffix=".docx", dir=str(path.parent))
    Path(temp_name).unlink(missing_ok=True)
    try:
        with zipfile.ZipFile(temp_name, "w", zipfile.ZIP_DEFLATED) as target:
            for name, data in entries.items():
                target.writestr(name, data)
        Path(temp_name).replace(path)
    finally:
        Path(temp_name).unlink(missing_ok=True)
        import os

        try:
            os.close(fd)
        except OSError:
            pass
    return path


def _ensure_content_type_override(content_types: bytes) -> bytes:
    text = content_types.decode("utf-8") if content_types else (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'
    )
    if "/docProps/custom.xml" in text:
        return text.encode("utf-8")
    override = (
        '<Override PartName="/docProps/custom.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>'
    )
    return text.replace("</Types>", f"{override}</Types>").encode("utf-8")


def _ensure_custom_properties_relationship(rels: bytes) -> bytes:
    text = rels.decode("utf-8") if rels else (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
    )
    if _CUSTOM_REL_TYPE in text:
        return text.encode("utf-8")
    relationship = (
        f'<Relationship Id="rIdTiloCustomProps" Type="{_CUSTOM_REL_TYPE}" '
        'Target="docProps/custom.xml"/>'
    )
    return text.replace("</Relationships>", f"{relationship}</Relationships>").encode("utf-8")


def read_docx_metadata(source: Path | str | bytes | io.BytesIO) -> dict[str, Any] | None:
    """读取 `.docx` 中的 Tilo 元数据；非 Tilo 托管件返回 None。"""
    try:
        if isinstance(source, (bytes, bytearray)):
            handle: Any = io.BytesIO(source)
        elif isinstance(source, io.BytesIO):
            handle = source
        else:
            handle = Path(source)
        with zipfile.ZipFile(handle) as archive:
            if _CUSTOM_PART not in archive.namelist():
                return None
            raw = archive.read(_CUSTOM_PART).decode("utf-8")
    except (OSError, zipfile.BadZipFile, KeyError, UnicodeDecodeError):
        return None

    import re

    match = re.search(
        rf'name="{_METADATA_PROPERTY_NAME}"[^>]*>(.*?)</property>', raw, re.S
    )
    if not match:
        return None
    value = match.group(1)
    value = re.sub(r"^<vt:lpwstr>|</vt:lpwstr>$", "", value).strip()
    value = (
        value.replace("&quot;", '"').replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&")
    )
    try:
        payload = json.loads(value)
    except ValueError:
        return None
    return payload if isinstance(payload, dict) else None


__all__ = ["build_metadata", "read_docx_metadata", "write_docx_metadata"]
