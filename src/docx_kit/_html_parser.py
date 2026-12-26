"""docx_kit._html_parser — 内置纯标准库 HTML → ProseMirror AST 解析器。

职责：仅使用标准库 `html.parser` 将富文本 HTML 解析为 ProseMirror JSON AST，
保留表格 `colspan`/`rowspan`/`colwidth`/`textAlign` 与行内 marks，使
`parse_html_to_docx` 无需依赖任何内部私有包即可独立运行。
"""

from __future__ import annotations

import json
import re
from html.parser import HTMLParser
from typing import Any, Iterable, Optional

__all__ = ["html_to_prosemirror_ast"]

_VOID_TAGS = {"br", "hr", "img", "col", "meta", "link", "input"}
_TRANSPARENT_BLOCKS = {
    "div",
    "section",
    "article",
    "main",
    "header",
    "footer",
    "figure",
}
_TABLE_SECTIONS = {"thead", "tbody", "tfoot"}
_MARK_TAGS = {
    "strong": "bold",
    "b": "bold",
    "em": "italic",
    "i": "italic",
    "u": "underline",
    "s": "strike",
    "strike": "strike",
    "del": "strike",
    "code": "code",
}
_HEADING_RE = re.compile(r"^h([1-6])$")
_WS_RE = re.compile(r"[ \t\r\n]+")
_STYLE_ALIGN_RE = re.compile(r"(?:^|;)\s*text-align\s*:\s*([a-zA-Z-]+)", re.I)
_STYLE_COLOR_RE = re.compile(r"(?:^|;)\s*color\s*:\s*([^;]+)", re.I)
_STYLE_WIDTH_RE = re.compile(r"(?:^|;)\s*width\s*:\s*([\d.]+)px", re.I)


class _DomNode:
    """极简 DOM 节点（标签、属性、子节点）。"""

    __slots__ = ("tag", "attrs", "children")

    def __init__(self, tag: str, attrs: dict[str, str]) -> None:
        self.tag = tag
        self.attrs = attrs
        self.children: list[Any] = []


class _TreeBuilder(HTMLParser):
    """将 HTML 解析为 `_DomNode` 树；忽略注释与未知声明。"""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.root = _DomNode("#root", {})
        self._stack: list[_DomNode] = [self.root]

    def handle_starttag(self, tag: str, attrs: list[tuple[str, Optional[str]]]) -> None:
        node = _DomNode(tag.lower(), {k.lower(): (v or "") for k, v in attrs})
        self._stack[-1].children.append(node)
        if node.tag not in _VOID_TAGS:
            self._stack.append(node)

    def handle_startendtag(
        self, tag: str, attrs: list[tuple[str, Optional[str]]]
    ) -> None:
        node = _DomNode(tag.lower(), {k.lower(): (v or "") for k, v in attrs})
        self._stack[-1].children.append(node)

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        for idx in range(len(self._stack) - 1, 0, -1):
            if self._stack[idx].tag == tag:
                del self._stack[idx:]
                return

    def handle_data(self, data: str) -> None:
        if data:
            self._stack[-1].children.append(data)


def _parse_style(style: str) -> dict[str, str]:
    """提取需要保留的 CSS 声明（text-align / color）。"""
    result: dict[str, str] = {}
    align = _STYLE_ALIGN_RE.search(style or "")
    if align:
        result["textAlign"] = align.group(1).strip().lower()
    color = _STYLE_COLOR_RE.search(style or "")
    if color:
        result["color"] = color.group(1).strip()
    return result


def _parse_colwidth(value: str) -> Optional[list[int]]:
    """解析 `colwidth` 属性：支持 JSON 数组与逗号分隔。"""
    value = (value or "").strip()
    if not value:
        return None
    try:
        parsed = json.loads(value)
        if isinstance(parsed, list):
            widths = [int(w) for w in parsed if w is not None]
            return widths or None
    except (ValueError, TypeError):
        pass
    widths = []
    for part in value.split(","):
        part = part.strip()
        if not part:
            continue
        try:
            widths.append(int(float(part)))
        except ValueError:
            return None
    return widths or None


def _cell_attrs(node: _DomNode) -> dict[str, Any]:
    """提取单元格的 colspan / rowspan / colwidth / textAlign。"""
    attrs: dict[str, Any] = {}
    for key in ("colspan", "rowspan"):
        raw = node.attrs.get(key)
        if raw and raw.isdigit() and int(raw) > 1:
            attrs[key] = int(raw)
    widths = _parse_colwidth(node.attrs.get("colwidth", ""))
    if widths:
        attrs["colwidth"] = widths
    style = _parse_style(node.attrs.get("style", ""))
    if style.get("textAlign"):
        attrs["textAlign"] = style["textAlign"]
    return attrs


def _normalize_text(value: str) -> str:
    """HTML 空白折叠（`pre` 内不走此函数）。"""
    return _WS_RE.sub(" ", value)


def _inline_mark(tag: str, node: _DomNode) -> Optional[dict[str, Any]]:
    """将行内标签映射为 ProseMirror mark。"""
    if tag in _MARK_TAGS:
        return {"type": _MARK_TAGS[tag]}
    if tag == "a":
        return {"type": "link", "attrs": {"href": node.attrs.get("href", "")}}
    if tag == "span":
        color = _parse_style(node.attrs.get("style", "")).get("color")
        if color:
            return {"type": "textStyle", "attrs": {"color": color}}
    return None


def _parse_inline(
    children: Iterable[Any], marks: list[dict[str, Any]]
) -> list[dict[str, Any]]:
    """递归解析行内内容为 ProseMirror 行内节点列表。"""
    nodes: list[dict[str, Any]] = []
    for child in children:
        if isinstance(child, str):
            text = _normalize_text(child)
            if text:
                node: dict[str, Any] = {"type": "text", "text": text}
                if marks:
                    node["marks"] = [dict(m) for m in marks]
                nodes.append(node)
            continue
        tag = child.tag
        if tag == "br":
            nodes.append({"type": "hardBreak"})
            continue
        if tag == "img":
            nodes.append({
                "type": "image",
                "attrs": {
                    "src": child.attrs.get("src", ""),
                    "alt": child.attrs.get("alt", ""),
                },
            })
            continue
        mark = _inline_mark(tag, child)
        nodes.extend(_parse_inline(child.children, marks + [mark] if mark else marks))
    return nodes


def _merge_text(nodes: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """合并相邻同 marks 文本，并裁剪首尾空白。"""
    merged: list[dict[str, Any]] = []
    for node in nodes:
        if (
            node.get("type") == "text"
            and merged
            and merged[-1].get("type") == "text"
            and merged[-1].get("marks", []) == node.get("marks", [])
        ):
            merged[-1]["text"] += node.get("text", "")
        else:
            merged.append(node)
    if merged and merged[0].get("type") == "text":
        merged[0]["text"] = merged[0]["text"].lstrip()
    if merged and merged[-1].get("type") == "text":
        merged[-1]["text"] = merged[-1]["text"].rstrip()
    return [
        n for n in merged if not (n.get("type") == "text" and not n.get("text", ""))
    ]


def _inline_content(children: Iterable[Any]) -> list[dict[str, Any]]:
    """解析并规范化行内内容。"""
    return _merge_text(_parse_inline(children, []))


def _paragraph(
    children: Iterable[Any], attrs: Optional[dict[str, Any]] = None
) -> dict[str, Any]:
    """构造 paragraph 节点；纯空白内容返回空段落。"""
    node: dict[str, Any] = {"type": "paragraph"}
    content = _inline_content(children)
    if content:
        node["content"] = content
    if attrs:
        node["attrs"] = attrs
    return node


def _container_align(node: _DomNode) -> Optional[str]:
    """提取 div / center 等包装容器上的文本对齐属性。"""
    if node.tag == "center":
        return "center"
    style = _parse_style(node.attrs.get("style", ""))
    if style.get("textAlign"):
        return style["textAlign"]
    raw_align = (node.attrs.get("align") or "").strip().lower()
    if raw_align in ("left", "center", "right", "justify"):
        return raw_align
    return None


def _parse_blocks(
    children: Iterable[Any],
    inherited_align: Optional[str] = None,
) -> list[dict[str, Any]]:
    """解析块级内容；块级标签外的散落行内节点聚合为 paragraph。"""
    blocks: list[dict[str, Any]] = []
    buffer: list[Any] = []

    def flush() -> None:
        if buffer:
            paragraph = _paragraph(
                list(buffer),
                {"textAlign": inherited_align} if inherited_align else None,
            )
            if paragraph.get("content"):
                blocks.append(paragraph)
            buffer.clear()

    for child in children:
        if isinstance(child, str):
            if child.strip():
                buffer.append(child)
            continue
        tag = child.tag
        if tag in _TRANSPARENT_BLOCKS or tag == "center" or tag in _TABLE_SECTIONS:
            flush()
            child_align = _container_align(child) or inherited_align
            blocks.extend(_parse_blocks(child.children, inherited_align=child_align))
        elif tag in (
            "p",
            "h1",
            "h2",
            "h3",
            "h4",
            "h5",
            "h6",
            "ul",
            "ol",
            "blockquote",
            "pre",
            "hr",
            "table",
        ):
            flush()
            block = _parse_block(child, inherited_align=inherited_align)
            if block:
                blocks.append(block)
        else:
            buffer.append(child)
    flush()
    return blocks


def _parse_block(
    node: _DomNode,
    inherited_align: Optional[str] = None,
) -> Optional[dict[str, Any]]:
    """解析单个块级标签。"""
    tag = node.tag
    heading = _HEADING_RE.match(tag)
    if tag == "p":
        style = _parse_style(node.attrs.get("style", ""))
        align = style.get("textAlign") or _container_align(node) or inherited_align
        return _paragraph(node.children, {"textAlign": align} if align else None)
    if heading:
        style = _parse_style(node.attrs.get("style", ""))
        align = style.get("textAlign") or _container_align(node) or inherited_align
        attrs: dict[str, Any] = {"level": int(heading.group(1))}
        if align:
            attrs["textAlign"] = align
        result: dict[str, Any] = {"type": "heading", "attrs": attrs}
        content = _inline_content(node.children)
        if content:
            result["content"] = content
        return result
    if tag in ("ul", "ol"):
        ordered = tag == "ol"
        items: list[dict[str, Any]] = []
        for child in node.children:
            if isinstance(child, _DomNode) and child.tag == "li":
                items.append(_parse_list_item(child, ordered))
        list_type = "orderedList" if ordered else "bulletList"
        result = {"type": list_type}
        if ordered:
            start = node.attrs.get("start")
            if start and start.isdigit() and int(start) != 1:
                result["attrs"] = {"start": int(start)}
        if items:
            result["content"] = items
        return result
    if tag == "blockquote":
        result = {"type": "blockquote"}
        content = _parse_blocks(node.children)
        if content:
            result["content"] = content
        return result
    if tag == "pre":
        return _parse_code_block(node)
    if tag == "hr":
        return {"type": "horizontalRule"}
    if tag == "table":
        return _parse_table(node)
    return None


def _parse_list_item(node: _DomNode, ordered: bool) -> dict[str, Any]:
    """解析 listItem：首段为 paragraph，嵌套列表保留为子节点。"""
    content = _parse_blocks(node.children)
    if not content:
        content = [{"type": "paragraph"}]
    result: dict[str, Any] = {"type": "listItem", "content": content}
    if ordered and node.attrs.get("value", "").isdigit():
        result["attrs"] = {"value": int(node.attrs["value"])}
    return result


def _parse_code_block(node: _DomNode) -> dict[str, Any]:
    """解析 `<pre><code class="language-x">` 为 codeBlock。"""
    text_parts: list[str] = []
    language = ""
    for child in node.children:
        if isinstance(child, str):
            text_parts.append(child)
        elif child.tag == "code":
            cls = child.attrs.get("class", "")
            match = re.search(r"language-([\w+-]+)", cls)
            if match:
                language = match.group(1)
            for sub in child.children:
                if isinstance(sub, str):
                    text_parts.append(sub)
    attrs: dict[str, Any] = {}
    if language:
        attrs["language"] = language
    result: dict[str, Any] = {
        "type": "codeBlock",
        "content": [{"type": "text", "text": "".join(text_parts)}]
        if text_parts
        else [],
    }
    if attrs:
        result["attrs"] = attrs
    return result


def _collect_rows(node: _DomNode, rows: list[_DomNode]) -> None:
    """递归收集 tr（兼容 thead/tbody/tfoot 与直接子节点）。"""
    for child in node.children:
        if not isinstance(child, _DomNode):
            continue
        if child.tag == "tr":
            rows.append(child)
        elif child.tag in _TABLE_SECTIONS:
            _collect_rows(child, rows)


def _colgroup_widths(node: _DomNode) -> Optional[list[int]]:
    """读取 `<colgroup><col style="width: 100px">` 的列宽。"""
    widths: list[int] = []
    for child in node.children:
        if isinstance(child, _DomNode) and child.tag == "colgroup":
            for col in child.children:
                if isinstance(col, _DomNode) and col.tag == "col":
                    width = _STYLE_WIDTH_RE.search(col.attrs.get("style", ""))
                    widths.append(int(float(width.group(1))) if width else 0)
    return widths or None


def _parse_table(node: _DomNode) -> dict[str, Any]:
    """解析表格，保留行/列合并与列宽。"""
    rows_dom: list[_DomNode] = []
    _collect_rows(node, rows_dom)
    rows: list[dict[str, Any]] = []
    for row_dom in rows_dom:
        cells: list[dict[str, Any]] = []
        for cell in row_dom.children:
            if not isinstance(cell, _DomNode) or cell.tag not in ("td", "th"):
                continue
            content = _parse_blocks(cell.children)
            if not content:
                content = [{"type": "paragraph"}]
            cell_node: dict[str, Any] = {
                "type": "tableHeader" if cell.tag == "th" else "tableCell",
                "content": content,
            }
            attrs = _cell_attrs(cell)
            if attrs:
                cell_node["attrs"] = attrs
            cells.append(cell_node)
        if cells:
            rows.append({"type": "tableRow", "content": cells})
    result: dict[str, Any] = {"type": "table", "content": rows}
    table_attrs: dict[str, Any] = {}
    widths = _colgroup_widths(node)
    if widths:
        table_attrs["colwidth"] = widths
    flag = (node.attrs.get("data-borderless") or "").strip().lower()
    if flag in ("true", "1", "yes"):
        table_attrs["borderless"] = True
    if table_attrs:
        result["attrs"] = table_attrs
    return result


def html_to_prosemirror_ast(html: str) -> dict[str, Any]:
    """将 HTML 解析为 ProseMirror JSON AST。

    表格单元格内容固定为 block+；纯行内内容自动包 `paragraph`。

    Args:
        html: 待解析的 HTML 字符串。

    Returns:
        dict[str, Any]: ProseMirror 文档 AST（type=doc 与 content 节点数组）；空输入返回空 doc。
    """
    if not html or not html.strip():
        return {"type": "doc", "content": []}
    builder = _TreeBuilder()
    builder.feed(html)
    builder.close()
    return {"type": "doc", "content": _parse_blocks(builder.root.children)}
