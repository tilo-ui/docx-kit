"""
test_draftsman_table — Draftsman._add_table_to_doc 表格导出单元测试

覆盖 commit 9a845d650 修复点：
  1. 标准 Markdown 表格 → 首行加粗、表头样式正确
  2. 列数不一致的 Markdown 表格 → 容错处理、不崩溃
  3. LLM 生成的非标准表格（对齐线缺失） → 仍能解析出正确列数

测试策略：使用真实 python-docx Document 对象，验证表格结构属性。
"""

from __future__ import annotations

from typing import Any

import pytest
from docx import Document
from docx.oxml.ns import qn
from docx_kit.draftsman import Draftsman


def _make_table_lines(*rows: str) -> list[str]:
    """构造 Markdown 表格行列表"""
    return list(rows)


def _extract_table(doc: Any) -> Any:
    """从 Document 中提取第一个表格"""
    tables = doc.tables
    assert len(tables) > 0, "Document 中未生成任何表格"
    return tables[0]


def _cell_text(cell: Any) -> str:
    """提取单元格文本（去掉首尾空白）"""
    return cell.text.strip()


class TestAddTableStandard:
    """T008: 标准 Markdown 表格 → 首行加粗、表头样式正确"""

    def test_standard_table_generates_table_object(self):
        """标准 Markdown 表格应生成 Word 表格对象"""
        doc = Document()
        table_lines = _make_table_lines(
            "| 序号 | 证据名称 | 证明目的 |",
            "| --- | --- | --- |",
            "| 1 | 合同原件 | 证明合同关系 |",
            "| 2 | 转账记录 | 证明付款事实 |",
        )
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        assert table is not None

    def test_standard_table_correct_row_count(self):
        """标准表格行数正确（表头 + 数据行，不含分隔线）"""
        doc = Document()
        table_lines = _make_table_lines(
            "| 序号 | 证据名称 |",
            "| --- | --- |",
            "| 1 | 合同原件 |",
            "| 2 | 转账记录 |",
        )
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        # 分隔线被跳过，应有 3 行（1 表头 + 2 数据）
        assert len(table.rows) == 3

    def test_standard_table_correct_col_count(self):
        """标准表格列数正确"""
        doc = Document()
        table_lines = _make_table_lines(
            "| 序号 | 证据名称 | 证明目的 |",
            "| --- | --- | --- |",
            "| 1 | 合同原件 | 证明合同关系 |",
        )
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        assert len(table.columns) == 3

    def test_header_row_cells_are_bold(self):
        """T011 验证：首行（表头）单元格内容应加粗"""
        doc = Document()
        table_lines = _make_table_lines(
            "| 序号 | 证据名称 |",
            "| --- | --- |",
            "| 1 | 合同原件 |",
        )
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        header_row = table.rows[0]
        for cell in header_row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    if run.text.strip():
                        assert run.bold is True, f"表头单元格 '{run.text}' 未加粗"

    def test_data_row_cells_not_bold(self):
        """数据行单元格不应强制加粗"""
        doc = Document()
        table_lines = _make_table_lines(
            "| 序号 | 证据名称 |",
            "| --- | --- |",
            "| 1 | 合同原件 |",
        )
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        data_row = table.rows[1]
        for cell in data_row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    if run.text.strip():
                        # 数据行不应被强制加粗（None 或 False 均可）
                        assert run.bold is not True, f"数据行单元格 '{run.text}' 不应加粗"

    def test_header_row_has_shading(self):
        """T013 验证：表头行应有浅蓝底色（E6F0FA）"""
        doc = Document()
        table_lines = _make_table_lines(
            "| 序号 | 证据名称 |",
            "| --- | --- |",
            "| 1 | 合同原件 |",
        )
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        header_row = table.rows[0]
        for cell in header_row.cells:
            tc_pr = cell._tc.get_or_add_tcPr()
            shading_elements = tc_pr.findall(qn("w:shd"))
            assert len(shading_elements) > 0, "表头单元格缺少底色阴影元素"
            fill_attr = shading_elements[0].get(qn("w:fill"))
            assert fill_attr == "E6F0FA", f"表头底色应为 E6F0FA，实际为 {fill_attr}"

    def test_table_content_preserved(self):
        """表格内容完整保留"""
        doc = Document()
        table_lines = _make_table_lines(
            "| 序号 | 证据名称 | 证明目的 |",
            "| --- | --- | --- |",
            "| 1 | 合同原件 | 证明合同关系 |",
            "| 2 | 转账记录 | 证明付款事实 |",
        )
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        # 表头
        assert _cell_text(table.rows[0].cells[0]) == "序号"
        assert _cell_text(table.rows[0].cells[1]) == "证据名称"
        assert _cell_text(table.rows[0].cells[2]) == "证明目的"
        # 数据行
        assert _cell_text(table.rows[1].cells[0]) == "1"
        assert _cell_text(table.rows[1].cells[1]) == "合同原件"
        assert _cell_text(table.rows[1].cells[2]) == "证明合同关系"


class TestAddTableInconsistentColumns:
    """T009: 列数不一致的 Markdown 表格 → 容错处理、不崩溃"""

    def test_ragged_rows_no_crash(self):
        """列数不一致的表格不应崩溃"""
        doc = Document()
        table_lines = _make_table_lines(
            "| 序号 | 证据名称 | 证明目的 |",
            "| --- | --- | --- |",
            "| 1 | 合同原件 |",  # 只有 2 列
            "| 2 | 转账记录 | 证明付款事实 | 额外列 |",  # 4 列
        )
        # 不应抛出异常
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        assert table is not None

    def test_ragged_rows_uses_max_col_count(self):
        """T012 验证：列数不一致时应取最大列数"""
        doc = Document()
        table_lines = _make_table_lines(
            "| 序号 | 证据名称 |",
            "| --- | --- |",
            "| 1 | 合同 | 证明目的 |",  # 3 列
        )
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        # 应取最大列数 3
        assert len(table.columns) == 3

    def test_short_row_cells_empty(self):
        """短行的缺失单元格应为空"""
        doc = Document()
        table_lines = _make_table_lines(
            "| A | B | C |",
            "| --- | --- | --- |",
            "| 1 | 2 |",  # 只有 2 列，第 3 列缺失
        )
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        data_row = table.rows[1]
        # 第 3 列应存在但为空
        assert len(data_row.cells) == 3
        assert _cell_text(data_row.cells[2]) == ""


class TestAddTableNonStandard:
    """T010: LLM 生成的非标准表格（对齐线缺失） → 仍能解析出正确列数"""

    def test_missing_separator_line(self):
        """缺少对齐分隔线的表格仍能解析"""
        doc = Document()
        # LLM 偶尔会生成缺少 |---| 分隔线的表格
        table_lines = _make_table_lines(
            "| 序号 | 证据名称 | 证明目的 |",
            "| 1 | 合同原件 | 证明合同关系 |",
            "| 2 | 转账记录 | 证明付款事实 |",
        )
        # _add_table_to_doc 接收的是已经识别为表格的行，分隔线缺失不影响 _add_table_to_doc
        # 因为 _parse_markdown_to_docx 在调用前已确保 len(table_lines) >= 2
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        # 所有行都被当作数据行（因为没有分隔线被跳过）
        assert len(table.rows) == 3

    def test_extra_spaces_in_cells(self):
        """单元格内含额外空格的表格"""
        doc = Document()
        table_lines = _make_table_lines(
            "|  序号  |  证据名称  |",
            "|  ---  |  ---  |",
            "|  1  |  合同原件  |",
        )
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        # 空格应被 strip 处理
        assert _cell_text(table.rows[0].cells[0]) == "序号"
        assert _cell_text(table.rows[1].cells[1]) == "合同原件"

    def test_empty_cells(self):
        """含空单元格的表格"""
        doc = Document()
        table_lines = _make_table_lines(
            "| 序号 | 备注 |",
            "| --- | --- |",
            "| 1 |  |",  # 空备注
        )
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        assert _cell_text(table.rows[1].cells[0]) == "1"
        assert _cell_text(table.rows[1].cells[1]) == ""

    def test_evidence_directory_8_columns_export(self):
        """spec.md 验收标准 1：证据目录 8 列表格完整导出"""
        doc = Document()
        table_lines = _make_table_lines(
            "| 序号 | 证据名称 | 证据来源 | 证据类型 | 证明目的 | 页码 | 原件/复印件 | 备注 |",
            "| --- | --- | --- | --- | --- | --- | --- | --- |",
            "| 1 | 劳动合同 | 用人单位 | 书证 | 证明劳动关系 | 1-5 | 原件 | 关键证据 |",
            "| 2 | 工资流水 | 银行 | 书证 | 证明工资标准 | 6-10 | 复印件 |  |",
        )
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        # 8 列完整
        assert len(table.columns) == 8
        # 3 行（1 表头 + 2 数据）
        assert len(table.rows) == 3
        # 表头内容完整
        headers = [_cell_text(table.rows[0].cells[i]) for i in range(8)]
        assert headers == ["序号", "证据名称", "证据来源", "证据类型", "证明目的", "页码", "原件/复印件", "备注"]
        # 数据行内容
        assert _cell_text(table.rows[1].cells[1]) == "劳动合同"
        assert _cell_text(table.rows[2].cells[1]) == "工资流水"


class TestAddTableNewEnhancements:
    """针对无边框表格及换行优化的测试"""

    def test_no_border_table_parsing(self):
        """测试不以 '|' 开头和结尾的无边框 Markdown 表格能否被正确识别并导出"""
        doc = Document()
        markdown_content = (
            "一些前导文本。\n\n"
            "序号 | 证据名称 | 证明目的\n"
            "---|---|---\n"
            "1 | 劳动合同 | 证明劳动关系\n"
            "2 | 工资流水 | 证明工资标准\n\n"
            "一些后续文本。"
        )
        Draftsman._parse_markdown_to_docx(doc, markdown_content)
        table = _extract_table(doc)
        assert table is not None
        assert len(table.columns) == 3
        assert len(table.rows) == 3
        assert _cell_text(table.rows[0].cells[1]) == "证据名称"
        assert _cell_text(table.rows[1].cells[1]) == "劳动合同"

    def test_br_conversion_to_newline(self):
        """测试单元格内含 <br> / <br/> / <br /> 的换行转换是否在 docx 中表现为换行"""
        doc = Document()
        table_lines = _make_table_lines(
            "| 序号 | 证明目的 |",
            "| --- | --- |",
            "| 1 | 证明劳动关系<br>证明工资标准<br />证明社会保险 |",
        )
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        cell_text = table.rows[1].cells[1].text
        assert "<br>" not in cell_text
        assert "<br />" not in cell_text
        assert "证明劳动关系\n证明工资标准\n证明社会保险" in cell_text


class TestHtmlToDocxTablePipeline:
    """端到端管道测试（回归 Bug #350）：HTML 表格 → 规范化 Markdown → Word docx

    验证完整管道：html_to_normalized_markdown（Bug #350 修复点）
    → Draftsman._parse_markdown_to_docx。
    确保含 thead/tbody 的 HTML 表格能完整导出为 Word 表格（表头 + 多行数据），
    docx 中存在 w:tbl 元素且行数完整。
    """

    def test_html_table_full_pipeline_generates_complete_docx_table(self):
        """HTML 表格完整管道导出 → docx 应含完整表格（表头 + 2 数据行）

        Given 含 thead/tbody 的 HTML 表格（1 表头 + 2 数据行）
        When 经 html_to_normalized_markdown → Draftsman._parse_markdown_to_docx 导出
        Then docx 中表格行数 = 3（表头 + 2 数据），单元格内容完整保留
        """
        html_to_normalized_markdown = pytest.importorskip(
            "tools.doc_ir.html_pipeline"
        ).html_to_normalized_markdown

        html = """<table>
<thead><tr><th>序号</th><th>证据名称</th><th>证明目的</th></tr></thead>
<tbody>
<tr><td>1</td><td>合同原件</td><td>证明合同关系</td></tr>
<tr><td>2</td><td>转账记录</td><td>证明付款事实</td></tr>
</tbody>
</table>"""
        normalized_md = html_to_normalized_markdown(html)
        doc = Document()
        Draftsman._parse_markdown_to_docx(doc, normalized_md)

        tables = doc.tables
        assert len(tables) == 1, f"应生成 1 个表格，实际: {len(tables)}"
        table = tables[0]
        # 分隔线被跳过，应有 3 行（1 表头 + 2 数据）
        assert len(table.rows) == 3, f"表格应有 3 行（1 表头 + 2 数据），实际: {len(table.rows)}"
        # 表头
        header_cells = table.rows[0].cells
        assert _cell_text(header_cells[0]) == "序号"
        assert _cell_text(header_cells[1]) == "证据名称"
        assert _cell_text(header_cells[2]) == "证明目的"
        # 数据行 1
        row1_cells = table.rows[1].cells
        assert _cell_text(row1_cells[0]) == "1"
        assert _cell_text(row1_cells[1]) == "合同原件"
        assert _cell_text(row1_cells[2]) == "证明合同关系"
        # 数据行 2
        row2_cells = table.rows[2].cells
        assert _cell_text(row2_cells[0]) == "2"
        assert _cell_text(row2_cells[1]) == "转账记录"
        assert _cell_text(row2_cells[2]) == "证明付款事实"

    def test_html_table_docx_contains_wtbl_xml_element(self):
        """HTML 表格导出的 docx 应含 w:tbl XML 元素（底层断言）

        Given 含表格的 HTML 内容
        When 经完整管道导出
        Then docx XML body 中应存在 w:tbl 元素，证明表格被渲染为 Word 表格结构
        """
        html_to_normalized_markdown = pytest.importorskip(
            "tools.doc_ir.html_pipeline"
        ).html_to_normalized_markdown

        html = """<table>
<thead><tr><th>序号</th><th>证据名称</th></tr></thead>
<tbody>
<tr><td>1</td><td>合同原件</td></tr>
<tr><td>2</td><td>转账记录</td></tr>
</tbody>
</table>"""
        normalized_md = html_to_normalized_markdown(html)
        doc = Document()
        Draftsman._parse_markdown_to_docx(doc, normalized_md)

        tbl_elements = doc.element.body.findall(qn("w:tbl"))
        assert len(tbl_elements) == 1, (
            f"docx XML 应含 1 个 w:tbl 元素，实际: {len(tbl_elements)}"
        )

    def test_html_table_with_surrounding_text_preserves_table(self):
        """HTML 表格被文本包围时，表格仍应完整导出

        Given 标题 + 表格 + 段落的混合 HTML 内容
        When 经完整管道导出
        Then docx 应含 1 个表格，表格行数完整（表头 + 2 数据行），数据行内容不丢失
        """
        html_to_normalized_markdown = pytest.importorskip(
            "tools.doc_ir.html_pipeline"
        ).html_to_normalized_markdown

        html = """<h2>证据清单</h2>
<p>以下是证据目录：</p>
<table>
<thead><tr><th>序号</th><th>证据名称</th></tr></thead>
<tbody>
<tr><td>1</td><td>合同原件</td></tr>
<tr><td>2</td><td>转账记录</td></tr>
</tbody>
</table>
<p>以上证据供法庭参考。</p>"""
        normalized_md = html_to_normalized_markdown(html)
        doc = Document()
        Draftsman._parse_markdown_to_docx(doc, normalized_md)

        tables = doc.tables
        assert len(tables) == 1, f"应生成 1 个表格，实际: {len(tables)}"
        table = tables[0]
        assert len(table.rows) == 3, f"表格应有 3 行（1 表头 + 2 数据），实际: {len(table.rows)}"
        assert _cell_text(table.rows[1].cells[1]) == "合同原件"
        assert _cell_text(table.rows[2].cells[1]) == "转账记录"

    def test_draftsman_add_table_applies_smart_column_widths(self):
        """验证 Draftsman._add_table_to_doc 生成的表格具备智能列宽与固定布局"""
        doc = Document()
        table_lines = _make_table_lines(
            "| 序号 | 证据名称 | 证明目的 |",
            "| --- | --- | --- |",
            "| 1 | 房屋租赁合同 | 证明承租人与出租人之间存在正式房屋租赁合同法律关系 |",
            "| 2 | 押金收据 | 证明承租人已按约向出租人支付押金事实 |",
        )
        Draftsman._add_table_to_doc(doc, table_lines)
        table = _extract_table(doc)
        widths = [c.width.inches for c in table.columns]
        assert len(widths) == 3
        # 序号列紧凑
        assert widths[0] < 1.0
        # 证明目的列占比最高
        assert widths[2] > widths[0] * 2
        # 表格固定布局
        tbl_pr = table._tbl.tblPr
        tbl_layout = tbl_pr.find(qn("w:tblLayout"))
        assert tbl_layout is not None
        assert tbl_layout.get(qn("w:type")) == "fixed"

