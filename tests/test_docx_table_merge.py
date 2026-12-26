"""DOCX 合并单元格导出测试（222 T07）。

验证 Tiptap `colspan` / `rowspan` 能生成 OOXML `w:gridSpan` / `w:vMerge`，
且合并后单元格文本不丢失、不重复。
"""

from __future__ import annotations

from docx import Document
from docx.oxml.ns import qn

from docx_kit.docx_tiptap_parser import parse_json_to_docx


def _cell(text: str, **attrs) -> dict:
    return {
        "type": "tableCell",
        "attrs": attrs,
        "content": [
            {
                "type": "paragraph",
                "content": [{"type": "text", "text": text}],
            }
        ],
    }


def _table_node() -> dict:
    return {
        "type": "table",
        "content": [
            {
                "type": "tableRow",
                "content": [
                    _cell("合并表头", colspan=2),
                    _cell("列三"),
                    _cell("列四"),
                ],
            },
            {
                "type": "tableRow",
                "content": [
                    _cell("纵向合并", rowspan=2),
                    _cell("A"),
                    _cell("B"),
                    _cell("C"),
                ],
            },
            {
                "type": "tableRow",
                "content": [
                    _cell("A2"),
                    _cell("B2"),
                    _cell("C2"),
                ],
            },
        ],
    }


def test_docx_table_merge_generates_gridspan_and_vmerge():
    doc = Document()
    parse_json_to_docx(doc, _table_node())

    table = doc.tables[0]
    assert len(table.columns) == 4

    header = table.cell(0, 0)
    assert header.text == "合并表头"
    assert header._tc.grid_span == 2

    vertical_top = table.cell(1, 0)
    vertical_bottom = table.cell(2, 0)
    assert vertical_top.text == "纵向合并"
    assert vertical_bottom.text == "纵向合并"

    grid_spans = table._tbl.findall(f".//{qn('w:gridSpan')}")
    v_merges = table._tbl.findall(f".//{qn('w:vMerge')}")
    assert len(grid_spans) == 1
    assert grid_spans[0].get(qn("w:val")) == "2"
    assert len(v_merges) == 2
    assert v_merges[0].get(qn("w:val")) == "restart"
    assert v_merges[1].get(qn("w:val")) in (None, "continue")


def test_docx_table_merge_keeps_single_paragraph():
    """合并后不得残留在合并单元格中的空段落。"""
    doc = Document()
    parse_json_to_docx(doc, _table_node())

    merged = doc.tables[0].cell(1, 0)
    assert len(merged.paragraphs) == 1
    assert merged.paragraphs[0].text == "纵向合并"


def test_docx_table_merge_recalculates_widths_by_logical_columns():
    """合并后列宽必须按 gridSpan 汇总锚点宽度，且 tblGrid 保持逻辑列数。"""
    doc = Document()
    node = _table_node()
    node["attrs"] = {"colwidth": [120, 180, 200, 160]}
    parse_json_to_docx(doc, node)

    table = doc.tables[0]
    grid_cols = table._tbl.tblGrid.findall(qn("w:gridCol"))
    widths = [int(col.get(qn("w:w"))) for col in grid_cols]
    assert len(widths) == 4

    header_tc_w = table.cell(0, 0)._tc.tcPr.find(qn("w:tcW"))
    assert header_tc_w is not None
    assert int(header_tc_w.get(qn("w:w"))) == widths[0] + widths[1]

    first_col_tc_w = table.cell(1, 0)._tc.tcPr.find(qn("w:tcW"))
    assert first_col_tc_w is not None
    assert int(first_col_tc_w.get(qn("w:w"))) == widths[0]
