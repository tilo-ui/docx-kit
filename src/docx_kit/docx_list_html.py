"""
docx_kit.docx_list_html — OOXML 多级编号 (`w:numPr`) 解析与 HTML 嵌套列表渲染
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from docx.oxml.ns import qn

_W_VAL = qn("w:val")


@dataclass(frozen=True)
class ParagraphListInfo:
    """单个列表段落解析结果。"""

    num_id: str
    ilvl: int
    tag: str  # "ul" | "ol"
    num_fmt: str
    lvl_text: str
    abstract_num_id: str | None
    has_start_override: bool


@dataclass(frozen=True)
class _LevelFormat:
    tag: str
    num_fmt: str
    lvl_text: str


@dataclass(frozen=True)
class NumberingCatalog:
    """文档 `word/numbering.xml` 解析索引。"""

    abstract_levels: dict[str, dict[int, _LevelFormat]]
    num_to_abstract: dict[str, str]
    num_overrides: dict[str, dict[int, _LevelFormat]]
    start_override_nums: set[str]

    @classmethod
    def from_doc(cls, doc: Any) -> "NumberingCatalog":
        abstract_levels: dict[str, dict[int, _LevelFormat]] = {}
        num_to_abstract: dict[str, str] = {}
        num_overrides: dict[str, dict[int, _LevelFormat]] = {}
        start_override_nums: set[str] = set()

        try:
            numbering_el = doc.part.numbering_part.numbering_definitions._numbering
        except Exception:  # noqa: BLE001 - 无 numbering 部件属常见情况
            return cls(abstract_levels, num_to_abstract, num_overrides, start_override_nums)

        if numbering_el is None:
            return cls(abstract_levels, num_to_abstract, num_overrides, start_override_nums)

        for abs_el in numbering_el.findall(qn("w:abstractNum")):
            abs_id = (abs_el.get(qn("w:abstractNumId")) or "").strip()
            if not abs_id:
                continue
            levels: dict[int, _LevelFormat] = {}
            for lvl_el in abs_el.findall(qn("w:lvl")):
                lvl_idx = _parse_int(lvl_el.get(qn("w:ilvl")), default=0)
                levels[lvl_idx] = _parse_level_format(lvl_el)
            abstract_levels[abs_id] = levels

        for num_el in numbering_el.findall(qn("w:num")):
            num_id = (num_el.get(qn("w:numId")) or "").strip()
            if not num_id:
                continue
            abs_ref = num_el.find(qn("w:abstractNumId"))
            if abs_ref is not None:
                abs_id = (abs_ref.get(_W_VAL) or "").strip()
                if abs_id:
                    num_to_abstract[num_id] = abs_id
            overrides: dict[int, _LevelFormat] = {}
            for ov_el in num_el.findall(qn("w:lvlOverride")):
                lvl_idx = _parse_int(ov_el.get(qn("w:ilvl")), default=0)
                if ov_el.find(qn("w:startOverride")) is not None:
                    start_override_nums.add(num_id)
                ov_lvl = ov_el.find(qn("w:lvl"))
                if ov_lvl is not None:
                    overrides[lvl_idx] = _parse_level_format(ov_lvl)
            if overrides:
                num_overrides[num_id] = overrides

        return cls(abstract_levels, num_to_abstract, num_overrides, start_override_nums)

    def resolve(self, num_id: str, ilvl: int) -> ParagraphListInfo:
        ov_levels = self.num_overrides.get(num_id, {})
        abs_id = self.num_to_abstract.get(num_id)
        abs_levels = self.abstract_levels.get(abs_id or "", {})

        fmt = (
            ov_levels.get(ilvl)
            or abs_levels.get(ilvl)
            or ov_levels.get(0)
            or abs_levels.get(0)
            or _LevelFormat(tag="ol", num_fmt="decimal", lvl_text="")
        )
        return ParagraphListInfo(
            num_id=num_id,
            ilvl=ilvl,
            tag=fmt.tag,
            num_fmt=fmt.num_fmt,
            lvl_text=fmt.lvl_text,
            abstract_num_id=abs_id,
            has_start_override=num_id in self.start_override_nums,
        )


def _parse_int(raw: Any, *, default: int = 0) -> int:
    try:
        return max(0, int(str(raw).strip()))
    except (TypeError, ValueError):
        return default


def _parse_level_format(lvl_el: Any) -> _LevelFormat:
    num_fmt_el = lvl_el.find(qn("w:numFmt"))
    num_fmt = (num_fmt_el.get(_W_VAL) or "decimal").strip() if num_fmt_el is not None else "decimal"
    lvl_text_el = lvl_el.find(qn("w:lvlText"))
    lvl_text = (lvl_text_el.get(_W_VAL) or "").strip() if lvl_text_el is not None else ""
    tag = "ul" if num_fmt == "bullet" else "ol"
    return _LevelFormat(tag=tag, num_fmt=num_fmt, lvl_text=lvl_text)


def extract_paragraph_list_info(
    p_element: Any,
    catalog: NumberingCatalog,
    *,
    is_heading: bool = False,
) -> ParagraphListInfo | None:
    """提取段落 `w:numPr` 列表属性；非列表段落（含标题与 `numId=0`）返回 None。"""
    if is_heading:
        return None
    p_pr = p_element.find(qn("w:pPr"))
    if p_pr is None:
        return None
    num_pr = p_pr.find(qn("w:numPr"))
    if num_pr is None:
        return None
    num_id_el = num_pr.find(qn("w:numId"))
    num_id = (num_id_el.get(_W_VAL) or "").strip() if num_id_el is not None else ""
    if not num_id or num_id == "0":
        return None
    ilvl_el = num_pr.find(qn("w:ilvl"))
    ilvl = _parse_int(ilvl_el.get(_W_VAL) if ilvl_el is not None else None, default=0)
    return catalog.resolve(num_id, ilvl)


def render_list_group_html(items: list[tuple[ParagraphListInfo, str]]) -> tuple[str, str]:
    """把连续列表项 `(info, inner_html)` 折叠为嵌套 `<ul>`/`<ol>` HTML。"""
    if not items:
        return "ul", ""

    root_tag = items[0][0].tag
    parts: list[str] = []
    # 栈帧存储 (ilvl, tag) 及对应层当前是否已开启尚未闭合的 <li>
    stack: list[tuple[int, str]] = []
    li_open: list[bool] = []

    def _pop_frame() -> None:
        if li_open[-1]:
            parts.append("</li>")
            li_open[-1] = False
        _lvl, tag = stack.pop()
        li_open.pop()
        parts.append(f"</{tag}>")

    for info, inner_html in items:
        level = info.ilvl
        tag = info.tag

        while stack and stack[-1][0] > level:
            _pop_frame()

        if stack and stack[-1][0] == level and stack[-1][1] != tag:
            _pop_frame()

        if not stack:
            parts.append(f"<{tag}>")
            stack.append((level, tag))
            li_open.append(False)
        else:
            while stack[-1][0] < level:
                if not li_open[-1]:
                    parts.append("<li>")
                    li_open[-1] = True
                next_lvl = stack[-1][0] + 1
                parts.append(f"<{tag}>")
                stack.append((next_lvl, tag))
                li_open.append(False)

        if li_open[-1]:
            parts.append("</li>")
        parts.append(f"<li>{inner_html}")
        li_open[-1] = True

    while stack:
        _pop_frame()

    return root_tag, "".join(parts)


def has_multilevel_numbering_continuation(
    doc: Any,
    catalog: NumberingCatalog,
    is_heading_fn: Any,
) -> bool:
    """判断文档是否存在 HTML/ProseMirror 会丢失的多级编号续编语义。"""
    body = getattr(doc.element, "body", None)
    if body is None:
        return False

    ordered_segments: dict[str, int] = {}
    abs_to_num_ids: dict[str, set[str]] = {}
    in_ordered_num: set[str] = set()

    for child in body:
        local = child.tag.rsplit("}", 1)[-1]
        if local != "p":
            in_ordered_num.clear()
            continue

        info = extract_paragraph_list_info(
            child,
            catalog,
            is_heading=bool(is_heading_fn(child)),
        )
        if info is None:
            in_ordered_num.clear()
            continue

        if info.has_start_override:
            return True

        if info.tag == "ol":
            if info.ilvl >= 1 and ("%" in info.lvl_text and info.lvl_text.count("%") >= 2):
                return True
            if info.abstract_num_id:
                num_ids = abs_to_num_ids.setdefault(info.abstract_num_id, set())
                num_ids.add(info.num_id)
                if len(num_ids) >= 2:
                    return True
            if info.num_id not in in_ordered_num:
                ordered_segments[info.num_id] = ordered_segments.get(info.num_id, 0) + 1
                if ordered_segments[info.num_id] >= 2:
                    return True
                in_ordered_num.clear()
                in_ordered_num.add(info.num_id)
        else:
            in_ordered_num.clear()

    return False


__all__ = [
    "NumberingCatalog",
    "ParagraphListInfo",
    "extract_paragraph_list_info",
    "has_multilevel_numbering_continuation",
    "render_list_group_html",
]
