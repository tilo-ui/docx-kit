"""docx_table_merge — Tiptap 表格合并单元格网格求解与 OOXML 合并。

职责：
  1. `build_table_grid`：按 `colspan` / `rowspan` 求解逻辑网格与占位矩阵；
  2. `merge_grid_cells`：对 python-docx 表格执行矩形合并（生成 `w:gridSpan` / `w:vMerge`）；
  3. `clear_cell_paragraphs`：合并后清除空段落，避免合并单元格残留空白行。

设计约束：
  - 不依赖 Markdown；输入为 Tiptap JSON table 节点；
  - 非法/越界跨格按 1 处理并裁剪到表体范围，保证导出不中断。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Sequence


@dataclass
class TablePlacement:
    """一个逻辑单元格在网格中的锚点与跨格尺寸。"""

    row: int
    col: int
    rowspan: int
    colspan: int
    node: dict[str, Any]


@dataclass
class TableGrid:
    """表格逻辑网格：宽度、锚点列表与占位矩阵。"""

    width: int
    placements: list[TablePlacement] = field(default_factory=list)
    occupied: dict[tuple[int, int], tuple[int, int]] = field(default_factory=dict)

    @property
    def has_spans(self) -> bool:
        return any(p.rowspan > 1 or p.colspan > 1 for p in self.placements)

    def text_matrix(self) -> list[list[str]]:
        """生成与逻辑网格对齐的文本矩阵（跨格位置留空）。"""
        matrix = [["" for _ in range(self.width)] for _ in range(self.height)]
        for p in self.placements:
            matrix[p.row][p.col] = _cell_text(p.node)
        return matrix

    @property
    def height(self) -> int:
        return max((p.row + p.rowspan for p in self.placements), default=0)


def _int_span(value: Any) -> int:
    try:
        span = int(value)
    except (TypeError, ValueError):
        return 1
    return max(1, span)


def _cell_text(node: dict[str, Any]) -> str:
    parts: list[str] = []
    for block in node.get("content") or []:
        if not isinstance(block, dict):
            continue
        for item in block.get("content") or []:
            if isinstance(item, dict) and item.get("text") is not None:
                parts.append(str(item.get("text")))
    return "".join(parts)


def build_table_grid(rows: Sequence[Any]) -> TableGrid:
    """按 Tiptap 行列与跨格属性求解逻辑网格。"""
    valid_rows = [row for row in rows if isinstance(row, dict)]
    grid = TableGrid(width=0)
    if not valid_rows:
        return grid

    for r_idx, row in enumerate(valid_rows):
        col = 0
        for cell in row.get("content") or []:
            if not isinstance(cell, dict):
                continue
            while (r_idx, col) in grid.occupied:
                col += 1
            attrs = cell.get("attrs") or {}
            colspan = _int_span(attrs.get("colspan"))
            rowspan = _int_span(attrs.get("rowspan"))
            rowspan = min(rowspan, len(valid_rows) - r_idx)
            placement = TablePlacement(
                row=r_idx,
                col=col,
                rowspan=max(1, rowspan),
                colspan=colspan,
                node=cell,
            )
            grid.placements.append(placement)
            for dr in range(placement.rowspan):
                for dc in range(placement.colspan):
                    grid.occupied[(r_idx + dr, col + dc)] = (r_idx, col)
            col += placement.colspan
            grid.width = max(grid.width, col)

    if grid.occupied:
        grid.width = max(grid.width, max(c for _, c in grid.occupied) + 1)
    return grid


def merge_grid_cells(table: Any, grid: TableGrid) -> None:
    """按网格锚点执行矩形合并；非法重叠合并跳过，避免导出中断。"""
    for placement in grid.placements:
        if placement.rowspan <= 1 and placement.colspan <= 1:
            continue
        try:
            start = table.cell(placement.row, placement.col)
            end = table.cell(
                placement.row + placement.rowspan - 1,
                placement.col + placement.colspan - 1,
            )
            start.merge(end)
        except Exception:  # noqa: BLE001 - 单格合并失败不应中断整表导出
            continue


def clear_cell_paragraphs(cell: Any) -> None:
    """合并后仅保留首个段落，删除合并产生的空段落。"""
    for paragraph in list(cell.paragraphs[1:]):
        element = paragraph._element
        parent = element.getparent()
        if parent is not None:
            parent.remove(element)
