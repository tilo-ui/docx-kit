"""test_docx_table_styler — docx_table_styler 单元测试

职责：
  - 验证表格列宽安全设置
  - 验证表头与数据行文本及样式填充
  - 验证分组行合并与样式
  - 验证单元格内边距与边框 XML 注入
  - 验证图片预览等比缩放插入与异常降级
"""

import io

import pytest
from docx import Document
from docx.shared import Cm, Pt
from PIL import Image as PILImage
from docx_kit.docx_table_styler import (
    apply_table_header,
    insert_evidence_image_preview,
    merge_and_format_group_row,
    populate_row_cells,
    set_cell_border,
    set_cell_margins,
    set_table_col_widths,
)


@pytest.fixture
def blank_doc():
    return Document()


def test_set_table_col_widths(blank_doc):
    table = blank_doc.add_table(rows=2, cols=3)
    widths = [Cm(1.5), Cm(3.0), Cm(5.0)]
    set_table_col_widths(table, widths)

    # 验证列宽（允许 EMU/twips 整数舍入微小偏差）
    assert abs(table.columns[0].width - Cm(1.5)) < 1000
    assert abs(table.columns[1].width - Cm(3.0)) < 1000
    assert abs(table.columns[2].width - Cm(5.0)) < 1000

    # 验证每行单元格宽度
    for row in table.rows:
        assert abs(row.cells[0].width - Cm(1.5)) < 1000
        assert abs(row.cells[1].width - Cm(3.0)) < 1000
        assert abs(row.cells[2].width - Cm(5.0)) < 1000


def test_apply_table_header(blank_doc):
    table = blank_doc.add_table(rows=1, cols=3)
    headers = ["序号", "名称", "备注"]
    apply_table_header(table.rows[0], headers, font_size_pt=10.5, bold=True)

    row = table.rows[0]
    for idx, text in enumerate(headers):
        assert row.cells[idx].text == text
        p = row.cells[idx].paragraphs[0]
        assert p.runs[0].bold is True
        assert p.runs[0].font.size == Pt(10.5)


def test_populate_row_cells(blank_doc):
    table = blank_doc.add_table(rows=1, cols=3)
    row = table.rows[0]
    values = ["1", "原告身份证.pdf", "原件核对"]
    populate_row_cells(row, values, font_size_pt=9.0, bold=False, italic=True)

    for idx, text in enumerate(values):
        assert row.cells[idx].text == text
        p = row.cells[idx].paragraphs[0]
        assert p.runs[0].bold is False
        assert p.runs[0].italic is True
        assert p.runs[0].font.size == Pt(9.0)


def test_merge_and_format_group_row(blank_doc):
    table = blank_doc.add_table(rows=1, cols=4)
    row = table.rows[0]
    merge_and_format_group_row(row, "【书证类】", font_size_pt=10.0, bold=True)

    # 合并后 cells 仍包含引用但首个 cell 文本应为分组名
    assert "【书证类】" in row.cells[0].text
    p = row.cells[0].paragraphs[0]
    assert p.runs[0].bold is True
    assert p.runs[0].font.size == Pt(10.0)


def test_set_cell_margins(blank_doc):
    table = blank_doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    set_cell_margins(cell, top=120, bottom=120, left=200, right=200)

    xml_str = cell._tc.xml
    assert "w:tcMar" in xml_str
    assert 'w:top w:w="120"' in xml_str
    assert 'w:left w:w="200"' in xml_str


def test_set_cell_border(blank_doc):
    table = blank_doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    set_cell_border(
        cell,
        top={"sz": 6, "val": "single", "color": "000000"},
        bottom={"sz": 6, "val": "single", "color": "000000"},
    )

    xml_str = cell._tc.xml
    assert "w:tcBorders" in xml_str
    assert 'w:top w:val="single"' in xml_str
    assert 'w:bottom w:val="single"' in xml_str


def test_insert_evidence_image_preview_valid(blank_doc):
    # 创建内存中的测试图片
    img = PILImage.new("RGB", (200, 100), color="blue")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    img_bytes = buf.getvalue()

    success = insert_evidence_image_preview(
        blank_doc,
        image_bytes=img_bytes,
        caption="测试图注说明",
        max_width_cm=10.0,
    )
    assert success is True

    # 验证段落中已插入图片和图注
    full_text = "\n".join(p.text for p in blank_doc.paragraphs)
    assert "测试图注说明" in full_text


def test_insert_evidence_image_preview_invalid(blank_doc):
    # 空字节
    assert insert_evidence_image_preview(blank_doc, b"") is False

    # 损坏的伪图片字节
    assert insert_evidence_image_preview(blank_doc, b"not-a-valid-image") is False
