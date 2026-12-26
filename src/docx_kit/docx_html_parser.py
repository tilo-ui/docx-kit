"""docx_html_parser — 权威 HTML → Word 文档直转入口。

职责：
  1. 以内置纯标准库 `_html_parser.html_to_prosemirror_ast` 作为 HTML 语义解析器；
  2. 结合 `MARGIN_PRESETS` / `get_judicial_document_template()` 解析 `DeliverySpec` 几何与司法版式；
  3. 委托 `docx_tiptap_parser.parse_json_to_docx` 完成司法排版与合并单元格写入，
     不依赖内部私有包即可独立运行。
"""

from __future__ import annotations

from dataclasses import replace
import re
from typing import Any

from .docx_styles import resolve_effective_template, setup_judicial_styles, setup_styles
from .genre_profiles import JUDICIAL_GENRES, resolve_doc_genre
from .template_config import MARGIN_PRESETS, DocumentTemplateConfig


def _resolve_judicial_layout(
    *,
    doc_genre: str | None = None,
    spec: dict[str, Any] | None = None,
    tmpl: DocumentTemplateConfig | dict[str, Any] | None = None,
) -> bool:
    """按文种推导是否采用司法公文版式，不再依赖独立布尔开关。"""
    spec = spec if isinstance(spec, dict) else {}
    genre_hint = doc_genre or spec.get("doc_genre")
    if not genre_hint and tmpl is not None:
        genre_hint = getattr(tmpl, "genre_preset", None)
        if genre_hint is None and isinstance(tmpl, dict):
            genre_hint = tmpl.get("genre_preset")
    genre = resolve_doc_genre(
        doc_genre=genre_hint,
        doc_category=spec.get("doc_category"),
        title=spec.get("normalized_title"),
    )
    return genre in JUDICIAL_GENRES


def resolve_html_export_template(
    parent_doc: Any,
    tmpl: DocumentTemplateConfig | dict[str, Any] | None = None,
    *,
    doc_genre: str | None = None,
    margin_preset: str | None = None,
    delivery_spec: dict[str, Any] | None = None,
) -> tuple[DocumentTemplateConfig, bool]:
    """根据 `tmpl` 与 `DeliverySpec` 解析有效导出模板与司法版式标识。"""
    spec = delivery_spec if isinstance(delivery_spec, dict) else {}
    judicial_layout = _resolve_judicial_layout(
        doc_genre=doc_genre, spec=spec, tmpl=tmpl
    )
    preset = margin_preset or spec.get("margin_preset")

    cfg = resolve_effective_template(parent_doc, tmpl, judicial=judicial_layout)
    if (
        isinstance(preset, str)
        and preset in MARGIN_PRESETS
        and hasattr(cfg, "__dataclass_fields__")
    ):
        margins = MARGIN_PRESETS[preset]
        cfg = replace(
            cfg,
            margin_preset=preset,
            margin_top_mm=margins["margin_top_mm"],
            margin_bottom_mm=margins["margin_bottom_mm"],
            margin_left_mm=margins["margin_left_mm"],
            margin_right_mm=margins["margin_right_mm"],
        )
    return cfg, judicial_layout


_TABLE_TAG_RE = re.compile(r"<table[^>]*>", re.IGNORECASE)


def _borderless_table_flags(html: str) -> list[bool]:
    """按文档顺序识别 HTML 表格是否声明 `data-borderless`（用于无框签署表还原）。"""
    flags: list[bool] = []
    for match in _TABLE_TAG_RE.finditer(html or ""):
        tag = match.group(0).lower()
        flags.append("data-borderless" in tag or "borderless" in tag.split(">")[0])
    return flags


def parse_html_to_docx(
    parent_doc: Any,
    html: str,
    state: Any = None,
    tmpl: DocumentTemplateConfig | dict[str, Any] | None = None,
    *,
    doc_genre: str | None = None,
    margin_preset: str | None = None,
    delivery_spec: dict[str, Any] | None = None,
) -> None:
    """把 HTML 片段渲染到 python-docx 文档/单元格。

    Args:
        parent_doc: `Document`、`Paragraph` 或 `_Cell`。
        html: 权威 HTML（支持 heading/list/table/colspan/rowspan/align）。
        state: 解析状态收集器（批注、模板缓存）。
        tmpl: 可选 `DocumentTemplateConfig` 或 dict。
        doc_genre: 法律文种；司法版式由其是否属于 `JUDICIAL_GENRES` 推导。
        margin_preset: 页边距预设名（``standard`` / ``compact`` / ``official``）。
        delivery_spec: 可选 `DeliverySpec` 字典，优先从中读取 `doc_genre` 与 `margin_preset`。

    Raises:
        RuntimeError: 保留向后兼容签名，正常路径不依赖外部私有包。
    """
    from ._html_parser import html_to_prosemirror_ast

    if not html or not html.strip():
        return

    from .docx_tiptap_parser import parse_json_to_docx

    cfg, judicial_layout = resolve_html_export_template(
        parent_doc,
        tmpl,
        doc_genre=doc_genre,
        margin_preset=margin_preset,
        delivery_spec=delivery_spec,
    )
    if hasattr(parent_doc, "styles") and hasattr(parent_doc, "sections"):
        if judicial_layout:
            setup_judicial_styles(parent_doc, cfg)
        elif (
            margin_preset
            or (isinstance(delivery_spec, dict) and delivery_spec.get("margin_preset"))
            or tmpl is not None
        ):
            setup_styles(parent_doc, cfg)

    render_state = (
        state
        if isinstance(state, dict)
        else {
            "comments": [],
            "active_comment_text": None,
            "active_comment_runs": [],
        }
    )
    render_state["_tmpl"] = cfg
    if judicial_layout:
        render_state["judicial_layout"] = True

    from .docx_pagination import (
        apply_attachment_page_breaks,
        apply_signature_keep_with_next,
        insert_native_toc,
    )
    from .genre_profiles import genre_features

    spec = delivery_spec if isinstance(delivery_spec, dict) else {}
    explicit_genre = bool(spec.get("doc_genre") or doc_genre)
    resolved_genre = resolve_doc_genre(
        doc_genre=spec.get("doc_genre") or doc_genre,
        doc_category=spec.get("doc_category"),
        title=spec.get("normalized_title"),
    )
    features = genre_features(resolved_genre)

    include_toc = spec.get("include_toc")
    if isinstance(include_toc, str):
        include_toc = include_toc.strip().lower() in ("1", "true", "yes")
    if include_toc is None:
        include_toc = features["include_toc"] if explicit_genre else False

    root_doc = parent_doc if hasattr(parent_doc, "sections") else None
    if include_toc and root_doc is not None:
        insert_native_toc(root_doc, cfg=cfg)

    ast = html_to_prosemirror_ast(html)
    parse_json_to_docx(parent_doc, ast, state=render_state, tmpl=cfg)

    if root_doc is not None:
        flags = _borderless_table_flags(html)
        if any(flags):
            from .docx_table_styler import set_table_borderless

            tables = list(root_doc.tables)
            start = len(tables) - len(flags)
            for offset, flagged in enumerate(flags):
                if flagged and 0 <= start + offset < len(tables):
                    set_table_borderless(tables[start + offset])

    if root_doc is not None:
        if features["attachment_page_break"] and (explicit_genre or judicial_layout):
            apply_attachment_page_breaks(root_doc)
        apply_signature_keep_with_next(root_doc)
