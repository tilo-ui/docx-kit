"""
Test table column width export in draftsman._parse_json_to_docx.

职责：验证 docx_kit/draftsman.py 在解析 Tiptap table 节点时，
能正确读取 attrs.colwidth 并结合版心边界保护算法设置 python-docx 表格列宽；
同时验证缺失/异常数据下的防御性行为。
"""

import pytest
from docx import Document
from docx_kit.draftsman import Draftsman


@pytest.fixture
def docx_doc():
    """Return a blank python-docx Document for each test."""
    return Document()


def _make_table_node(colwidth, num_cols=2, num_rows=1):
    """Helper to build a Tiptap table node with given colwidth."""
    rows = []
    for _ in range(num_rows):
        cells = []
        for c_idx in range(num_cols):
            cells.append({
                "type": "tableCell",
                "content": [
                    {
                        "type": "paragraph",
                        "content": [{"type": "text", "text": f"C{c_idx + 1}"}],
                    }
                ],
            })
        rows.append({"type": "tableRow", "content": cells})

    attrs = {}
    if colwidth is not None:
        attrs["colwidth"] = colwidth

    return {"type": "table", "attrs": attrs, "content": rows}


class TestTableColwidth:
    def test_colwidth_two_columns(self, docx_doc):
        """colwidth: [120, 240] should set two column widths with 1:2 ratio."""
        node = _make_table_node([120, 240], num_cols=2)
        Draftsman._parse_json_to_docx(docx_doc, node)

        table = docx_doc.tables[0]
        assert table.columns[0].width is not None
        assert table.columns[1].width is not None
        ratio = table.columns[1].width / table.columns[0].width
        assert round(ratio, 1) == 2.0

    def test_colwidth_null(self, docx_doc):
        """colwidth: null should not raise and use default layout."""
        node = _make_table_node(None, num_cols=2)
        Draftsman._parse_json_to_docx(docx_doc, node)

        table = docx_doc.tables[0]
        assert len(table.columns) == 2

    def test_colwidth_shorter_than_columns(self, docx_doc):
        """colwidth shorter than column count should only affect given columns."""
        node = _make_table_node([120], num_cols=3)
        Draftsman._parse_json_to_docx(docx_doc, node)

        table = docx_doc.tables[0]
        # 第一列指定了 120，后两列为默认权重 1.0，第一列宽度应远大于后两列
        assert table.columns[0].width > table.columns[1].width
        assert table.columns[1].width == table.columns[2].width

    def test_colwidth_longer_than_columns(self, docx_doc):
        """colwidth longer than column count should ignore extra values."""
        node = _make_table_node([120, 240, 360], num_cols=2)
        Draftsman._parse_json_to_docx(docx_doc, node)

        table = docx_doc.tables[0]
        # 仅取前两列，比例仍为 1:2
        assert table.columns[0].width is not None
        assert table.columns[1].width is not None
        ratio = table.columns[1].width / table.columns[0].width
        assert round(ratio, 1) == 2.0

    def test_colwidth_old_document_missing(self, docx_doc):
        """Old documents without colwidth should use default layout."""
        node = _make_table_node(None, num_cols=2)
        # Ensure attrs is present but empty (old docs may have attrs: {})
        assert node["attrs"] == {}
        Draftsman._parse_json_to_docx(docx_doc, node)

        table = docx_doc.tables[0]
        assert len(table.columns) == 2

    def test_colwidth_invalid_values(self, docx_doc):
        """Invalid width values (non-positive, non-number) should be skipped."""
        node = _make_table_node([120, -50, "bad", 0], num_cols=4)
        Draftsman._parse_json_to_docx(docx_doc, node)

        table = docx_doc.tables[0]
        # 第 1 列为有效值 120，其余 3 列降级为 1.0，第 1 列宽度应明显大于其余列
        assert table.columns[0].width > table.columns[1].width
        assert table.columns[1].width == table.columns[2].width == table.columns[3].width
