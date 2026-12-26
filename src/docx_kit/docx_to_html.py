"""
docx_kit.docx_to_html — Tilo 托管 `.docx` → 可编辑 HTML（有损编辑视图）

职责：
  1. `docx_to_html`：把 `.docx`（路径/字节）反解析为权威 HTML，并输出纯文本、
     版式元数据（`tilo_genre` / `template_snapshot` / `snapshot_version`）与有损特征清单；
  2. 供后端协同导入（docx→HTML→Yjs）与沙箱质检统一调用，保证同一份 `.docx` 双端一致。

约束：这是编辑视图转换，不是 Word 排版保真渲染；不可逆元素（图片/文本框/域）记入
`lossy_features`，调用方需显式提示用户。
"""
from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from docx import Document
from docx.document import Document as DocxDocument

from .docx_metadata import read_docx_metadata
from .docx_to_html_blocks import detect_lossy_features, docx_to_html_blocks

_MAX_PLAIN_TEXT_CHARS = 12000
_TAG_STRIP_RE = re.compile(r"<[^>]+>")


@dataclass
class DocxHtmlConversionResult:
    """`.docx` 反解析结果（`is_tilo_managed` 标识是否为 Tilo 托管件）。"""

    html: str
    plain_text: str
    tilo_genre: str = ""
    template_snapshot: dict[str, Any] = field(default_factory=dict)
    snapshot_version: str = ""
    is_tilo_managed: bool = False
    lossy_features: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "html": self.html,
            "plain_text": self.plain_text,
            "tilo_genre": self.tilo_genre,
            "template_snapshot": self.template_snapshot,
            "snapshot_version": self.snapshot_version,
            "is_tilo_managed": self.is_tilo_managed,
            "lossy_features": self.lossy_features,
        }


def _load_document(source: Path | str | bytes | io.BytesIO) -> tuple[DocxDocument, bytes | None]:
    if isinstance(source, (bytes, bytearray)):
        return Document(io.BytesIO(bytes(source))), bytes(source)
    if isinstance(source, io.BytesIO):
        data = source.getvalue()
        return Document(io.BytesIO(data)), data
    path = Path(source)
    return Document(str(path)), path.read_bytes()


def extract_docx_plain_text(doc: DocxDocument) -> str:
    """提取正文纯文本（段落与表格单元格，供智能体增量注入，超长截断）。"""
    parts: list[str] = []
    for paragraph in doc.paragraphs:
        text = (paragraph.text or "").strip()
        if text:
            parts.append(text)
    for table in doc.tables:
        for row in table.rows:
            row_text = " | ".join((cell.text or "").strip() for cell in row.cells)
            if row_text.strip(" |"):
                parts.append(row_text)
    joined = "\n".join(parts)
    return joined[:_MAX_PLAIN_TEXT_CHARS]


def docx_to_html(
    source: Path | str | bytes | io.BytesIO,
    *,
    strict: bool = False,
) -> DocxHtmlConversionResult:
    """把 `.docx` 反解析为可编辑 HTML 与质检所需上下文。

    Args:
        source: `.docx` 路径或字节流。
        strict: 严格模式下遇到有损元素直接抛 `ValueError`（默认降级并登记）。
    """
    doc, raw_bytes = _load_document(source)
    metadata = read_docx_metadata(raw_bytes) if raw_bytes else None
    lossy = detect_lossy_features(doc)
    if strict and lossy:
        raise ValueError(f"docx 含不可逆元素，无法无损转换为 HTML: {lossy}")

    blocks = docx_to_html_blocks(doc)
    html = "".join(block["html"] for block in blocks)
    plain_text = extract_docx_plain_text(doc)

    return DocxHtmlConversionResult(
        html=html,
        plain_text=plain_text,
        tilo_genre=str((metadata or {}).get("tilo_genre") or ""),
        template_snapshot=dict((metadata or {}).get("template_snapshot") or {}),
        snapshot_version=str((metadata or {}).get("snapshot_version") or ""),
        is_tilo_managed=bool((metadata or {}).get("tilo_managed")),
        lossy_features=lossy,
    )


__all__ = [
    "DocxHtmlConversionResult",
    "docx_to_html",
    "extract_docx_plain_text",
]
