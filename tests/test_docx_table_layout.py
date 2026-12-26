"""
test_table_layout_algorithm — 表格布局算法单测（按内容密度比例分配列宽）

覆盖 ISSUE #196 要求：
  1. 分析每列平均字符数（密度）
  2. 高密度列分配更多横向空间
  3. 低密度列分配更少横向空间
  4. 最小列宽约束保证可读性
  5. 按相对内容密度做比例分配
  6. 总宽不超过页面边界（A4 可用宽度约 9.17in）
  7. 2~3 列时首列给予较小宽度（序号/字段名列）

边界情况：
  - 空列 / 仅表头
  - 极端长度差异列（超出中位数 N 倍）
  - 异常多列（12/20 列）
  - 固定列宽（Tiptap colwidth）保留
  - 空输入 / 非法 fixed 值
"""

from __future__ import annotations

from typing import Any

import pytest
from docx import Document
from docx.oxml.ns import qn
from docx_kit.docx_table_layout import (
    TABLE_LAYOUT_MAX_TOTAL_INCHES as _TABLE_LAYOUT_MAX_TOTAL_INCHES,
)
from docx_kit.docx_table_layout import (
    TABLE_LAYOUT_MIN_COL_INCHES as _TABLE_LAYOUT_MIN_COL_INCHES,
)
from docx_kit.docx_table_layout import (
    allocate_column_widths as _allocate_column_widths,
)
from docx_kit.docx_table_layout import (
    analyze_column_densities as _analyze_column_densities,
)
from docx_kit.docx_table_layout import (
    has_real_content as _has_real_content,
)
from docx_kit.docx_table_layout import (
    layout_table_widths as _layout_table_widths,
)
from docx_kit.docx_table_layout import (
    measure_cell_len as _measure_cell_len,
)
from docx_kit.docx_table_layout import (
    resolve_max_table_width_inches as _resolve_max_table_width_inches,
)
from docx_kit.docx_table_layout import (
    table_rows_from_markdown as _table_rows_from_markdown,
)

# ── 工具 ─────────────────────────────────────────────


def _rows(*rows: list[str]) -> list[list[str]]:
    return [list(r) for r in rows]


def _assert_within_page(widths: list[float]) -> None:
    assert sum(widths) <= _TABLE_LAYOUT_MAX_TOTAL_INCHES + 1e-6


def _assert_within_document_page(widths: list[float], doc: Any) -> None:
    """按文档 section 的实际版心宽度断言（默认模板常量只适用于无 doc 的纯分配场景）。"""
    sec = doc.sections[0]
    available = (
        int(sec.page_width) - int(sec.left_margin) - int(sec.right_margin)
    ) / 914400
    assert sum(widths) <= available + 1e-6


def _assert_positive(widths: list[float]) -> None:
    assert len(widths) > 0
    assert all(w > 0 for w in widths)


def _extract_table(doc: Any) -> Any:
    tables = doc.tables
    assert len(tables) > 0, "Document 中未生成任何表格"
    return tables[0]


# ── 1. 单元格字符权重度量 ─────────────────────────────


class TestMeasureCellLen:
    def test_cjk_double_width(self):
        """中文按双宽计：'合同原件' = 4 字 × 2 = 8"""
        assert _measure_cell_len("合同原件") == 8.0

    def test_ascii_single_width(self):
        """Latin/数字按单宽计"""
        assert _measure_cell_len("abc") == 3.0
        assert _measure_cell_len("123") == 3.0

    def test_markdown_markers_stripped(self):
        """行内 Markdown 标记不计入可见宽度"""
        assert _measure_cell_len("**合同**") == _measure_cell_len("合同")
        assert _measure_cell_len("`代码`") == _measure_cell_len("代码")

    def test_none_and_empty(self):
        """None/空串宽度为 0"""
        assert _measure_cell_len(None) == 0.0
        assert _measure_cell_len("") == 0.0

    def test_mixed_content(self):
        """中英混排：'序号No.1' = 2×2 + 4 = 8"""
        assert _measure_cell_len("序号No.1") == 8.0


# ── 2. 列密度分析 ────────────────────────────────────


class TestAnalyzeColumnDensities:
    def test_returns_per_column_average(self):
        """返回每列平均字符权重（密度）"""
        rows = _rows(
            ["序号", "证据名称", "证明目的"],
            ["1", "合同原件", "证明合同关系"],
            ["2", "转账记录", "证明付款事实"],
        )
        densities, num_cols = _analyze_column_densities(rows)
        assert num_cols == 3
        assert len(densities) == 3
        # 证明目的列（6 字×2=12）密度应显著高于序号列
        assert densities[2] > densities[0]

    def test_empty_input(self):
        """空输入返回空密度与 0 列"""
        densities, num_cols = _analyze_column_densities([])
        assert densities == []
        assert num_cols == 0

    def test_only_header(self):
        """仅表头行也可分析"""
        densities, num_cols = _analyze_column_densities([["序号", "证据名称"]])
        assert num_cols == 2
        assert len(densities) == 2

    def test_empty_columns_protected(self):
        """空列密度不低于 1.0（避免列宽为 0）"""
        rows = _rows(
            ["序号", "证据名称", "空列"],
            ["1", "合同原件", ""],
            ["2", "转账记录", ""],
        )
        densities, num_cols = _analyze_column_densities(rows)
        assert num_cols == 3
        assert densities[2] >= 1.0

    def test_extreme_values_filtered(self):
        """极端超长内容（超出中位数 20 倍）不参与密度统计"""
        rows = _rows(
            ["序号", "证据名称", "证明目的"],
            ["1", "合同原件", "x" * 500],  # 极端值
            ["2", "转账记录", "证明付款事实"],
            ["3", "聊天记录", "证明沟通内容"],
        )
        densities, num_cols = _analyze_column_densities(rows)
        assert num_cols == 3
        # 极端值被剔除后，第 3 列密度不应异常放大
        assert densities[2] < 100.0

    def test_ragged_rows_use_max_cols(self):
        """行宽不一致时按最大列数分析，缺失单元格按空处理"""
        rows = _rows(
            ["A", "B"],
            ["1", "2", "3"],  # 3 列
        )
        densities, num_cols = _analyze_column_densities(rows)
        assert num_cols == 3
        assert len(densities) == 3


# ── 3. 比例分配 ──────────────────────────────────────


class TestAllocateColumnWidths:
    def test_higher_density_gets_more_space(self):
        """高密度列获得更多横向空间"""
        rows = _rows(
            ["序号", "证明目的"],
            ["1", "证明劳动关系成立"],
            ["2", "证明工资标准及发放"],
            ["3", "证明社保缴纳情况"],
        )
        densities, num_cols = _analyze_column_densities(rows)
        widths = _allocate_column_widths(densities, num_cols)
        assert num_cols == 2
        # 证明目的列密度高，宽度应更大
        assert widths[1] > widths[0]
        _assert_within_page(widths)

    def test_lower_density_gets_less_space(self):
        """低密度列获得更少横向空间"""
        rows = _rows(
            ["序号", "内容"],
            ["1", "很长很长很长很长的内容"],
            ["2", "更多内容"],
            ["3", "内容"],
        )
        densities, num_cols = _analyze_column_densities(rows)
        widths = _allocate_column_widths(densities, num_cols)
        # 2 列时首列收敛到较小宽度
        assert widths[0] <= widths[1]
        _assert_within_page(widths)

    def test_two_three_cols_first_smaller(self):
        """2~3 列时首列给予较小宽度（序号/字段名列）"""
        # 2 列
        rows2 = _rows(
            ["序号", "内容"],
            ["1", "较长内容"],
            ["2", "较长内容"],
        )
        densities, nc = _analyze_column_densities(rows2)
        w2 = _allocate_column_widths(densities, nc)
        assert w2[0] <= w2[1], f"2 列首列应更小: {w2}"

        # 3 列
        rows3 = _rows(
            ["序号", "证据名称", "证明目的"],
            ["1", "合同原件", "证明合同关系"],
            ["2", "转账记录", "证明付款事实"],
        )
        densities, nc = _analyze_column_densities(rows3)
        w3 = _allocate_column_widths(densities, nc)
        assert w3[0] <= w3[1], f"3 列首列应更小: {w3}"

    def test_four_cols_no_first_bias(self):
        """4 列及以上不再特殊收缩首列，纯密度分配"""
        rows = _rows(
            ["序号", "证据名称", "证据类型", "证明目的"],
            ["1", "劳动合同", "书证", "证明劳动关系"],
            ["2", "工资流水", "书证", "证明工资标准"],
        )
        densities, nc = _analyze_column_densities(rows)
        widths = _allocate_column_widths(densities, nc)
        assert nc == 4
        _assert_within_page(widths)
        _assert_positive(widths)

    def test_min_width_enforced(self):
        """每列不低于最小宽度"""
        rows = _rows(
            [
                "序号",
                "证据名称",
                "证据来源",
                "证据类型",
                "证明目的",
                "页码",
                "原件/复印件",
                "备注",
            ],
            [
                "1",
                "劳动合同",
                "用人单位",
                "书证",
                "证明劳动关系",
                "1-5",
                "原件",
                "关键证据",
            ],
            ["2", "工资流水", "银行", "书证", "证明工资标准", "6-10", "复印件", ""],
        )
        densities, nc = _analyze_column_densities(rows)
        widths = _allocate_column_widths(densities, nc)
        assert nc == 8
        for w in widths:
            assert w >= _TABLE_LAYOUT_MIN_COL_INCHES - 1e-6
        _assert_within_page(widths)

    def test_many_columns_fit_page(self):
        """异常多列（12/20 列）不超出页面边界"""
        rows12 = [["c%d" % i for i in range(12)]] + [
            ["v%d-%d" % (j, i) for i in range(12)] for j in range(4)
        ]
        densities, nc = _analyze_column_densities(rows12)
        w12 = _allocate_column_widths(densities, nc)
        assert len(w12) == 12
        _assert_within_page(w12)
        _assert_positive(w12)

        rows20 = [["c%d" % i for i in range(20)]] + [
            ["v%d-%d" % (j, i) for i in range(20)] for j in range(3)
        ]
        densities, nc = _analyze_column_densities(rows20)
        w20 = _allocate_column_widths(densities, nc)
        assert len(w20) == 20
        _assert_within_page(w20)
        _assert_positive(w20)

    def test_empty_densities(self):
        """空密度返回空列表"""
        assert _allocate_column_widths([], 0) == []

    def test_all_zero_density(self):
        """密度全为 0 时均分（保护性分支）"""
        widths = _allocate_column_widths([0.0, 0.0, 0.0], 3)
        assert len(widths) == 3
        assert abs(sum(widths) - _TABLE_LAYOUT_MAX_TOTAL_INCHES) < 1e-6

    def test_fixed_widths_preserved(self):
        """固定列宽（colwidth）优先保留"""
        rows = _rows(
            ["序号", "证据名称", "证明目的"],
            ["1", "合同原件", "证明合同关系"],
            ["2", "转账记录", "证明付款事实"],
        )
        densities, nc = _analyze_column_densities(rows)
        widths = _allocate_column_widths(densities, nc, fixed_widths={0: 0.8})
        assert abs(widths[0] - 0.8) < 1e-6
        _assert_within_page(widths)

    def test_fixed_widths_exceed_page_compressed(self):
        """固定列总宽超出页面时等比压缩且保留自由列最小宽度"""
        rows = _rows(
            ["序号", "证据名称", "证明目的"],
            ["1", "合同原件", "证明合同关系"],
        )
        densities, nc = _analyze_column_densities(rows)
        widths = _allocate_column_widths(densities, nc, fixed_widths={0: 6.0, 1: 6.0})
        _assert_within_page(widths)
        assert widths[0] > 0 and widths[1] > 0
        assert widths[2] >= _TABLE_LAYOUT_MIN_COL_INCHES - 1e-6

    def test_invalid_fixed_widths_skipped(self):
        """非法固定宽（负数/字符串/越界索引/bool）被跳过"""
        rows = _rows(
            ["序号", "证据名称", "证明目的"],
            ["1", "合同原件", "证明合同关系"],
        )
        densities, nc = _analyze_column_densities(rows)
        widths = _allocate_column_widths(
            densities, nc, fixed_widths={0: -5, 5: 3.0, 1: "bad", 2: True}
        )
        _assert_within_page(widths)
        _assert_positive(widths)


# ── 4. Markdown 行解析 ───────────────────────────────


class TestTableRowsFromMarkdown:
    def test_parses_cells_and_skips_separator(self):
        """解析单元格并跳过对齐分隔行"""
        rows = _table_rows_from_markdown([
            "| 序号 | 证据名称 |",
            "| --- | --- |",
            "| 1 | 合同原件 |",
        ])
        assert rows == [["序号", "证据名称"], ["1", "合同原件"]]

    def test_trailing_pipe_handled(self):
        """首尾竖线被正确去除"""
        rows = _table_rows_from_markdown(["| A | B | C |", "| --- | --- | --- |"])
        assert rows == [["A", "B", "C"]]


# ── 5. docx 应用 ─────────────────────────────────────


class TestResolveMaxTableWidth:
    def test_reads_table_part_document_section_width(self):
        """Table._parent 为 _Body 时仍能从 part.document 读到真实版心。"""
        from docx.shared import Cm

        doc = Document()
        table = doc.add_table(rows=1, cols=6)
        sec = doc.sections[0]
        sec.page_width = Cm(21.0)
        sec.left_margin = Cm(1.2)
        sec.right_margin = Cm(1.2)

        assert _resolve_max_table_width_inches(table) == pytest.approx(
            18.6 / 2.54, abs=1e-3
        )


class TestApplyToDocx:
    def test_applies_widths_to_table(self):
        """列宽被写入 docx 表格且总宽不超页面"""
        doc = Document()
        table = doc.add_table(rows=3, cols=3)
        table.style = "Table Grid"
        rows = _rows(
            ["序号", "证据名称", "证明目的"],
            ["1", "合同原件", "证明合同关系"],
            ["2", "转账记录", "证明付款事实"],
        )
        _layout_table_widths(rows, table)

        widths = [c.width.inches for c in table.columns]
        assert all(w > 0 for w in widths)
        _assert_within_document_page(widths, doc)
        # 表格固定布局
        tblPr = table._tbl.tblPr
        layout = tblPr.find(qn("w:tblLayout"))
        assert layout is not None and layout.get(qn("w:type")) == "fixed"
        # 表格总宽
        tblW = tblPr.find(qn("w:tblW"))
        assert tblW is not None
        assert int(tblW.get(qn("w:w"))) > 0

    def test_roundtrip_preserves_widths(self):
        """保存后再加载，列宽仍保留（数据完整性）"""
        import io

        doc = Document()
        table = doc.add_table(rows=3, cols=3)
        table.style = "Table Grid"
        rows = _rows(
            ["序号", "证据名称", "证明目的"],
            ["1", "合同原件", "证明合同关系"],
            ["2", "转账记录", "证明付款事实"],
        )
        _layout_table_widths(rows, table)

        buffer = io.BytesIO()
        doc.save(buffer)
        reloaded = Document(io.BytesIO(buffer.getvalue()))
        t2 = reloaded.tables[0]
        widths = [c.width.inches for c in t2.columns]
        assert all(w > 0 for w in widths)
        _assert_within_document_page(widths, reloaded)

    def test_empty_rows_noop(self):
        """空表格不应用布局，不抛错"""
        doc = Document()
        table = doc.add_table(rows=2, cols=2)
        _layout_table_widths([], table)
        _layout_table_widths([["", ""], ["", ""]], table)  # 纯空内容

    def test_has_real_content(self):
        """内容检测：纯空表/仅空白不视为有效内容"""
        assert _has_real_content([]) is False
        assert _has_real_content([["", ""], ["", ""]]) is False
        assert _has_real_content([["序号", ""], ["1", "合同"]]) is True

    def test_service_apply_table_layout_preserves_explicit_widths(self):
        """端到端：已显式设置列宽的表格（如 Tiptap colwidth）保留原列宽。"""
        import asyncio
        import io

        from docx.shared import Inches
        MaterializationService = pytest.importorskip(
            "services.case.document.materialization"
        ).MaterializationService

        async def run() -> None:
            svc = MaterializationService.__new__(MaterializationService)  # type: ignore[call-arg]
            docx_bytes, _filename, _size = await svc._generate_docx_bytes(
                workflow_node_key="test_node",
                output_key="test_output",
                title="测试报告",
                content="# 标题\n\n普通段落，不含表格。\n",
            )
            # 手工向 doc 插入一个带固定列宽的表格，再应用布局
            doc = Document(io.BytesIO(docx_bytes))
            table = doc.add_table(rows=2, cols=2)
            table.style = "Table Grid"
            table.cell(0, 0).text = "序号"
            table.cell(0, 1).text = "证据名称"
            table.cell(1, 0).text = "1"
            table.cell(1, 1).text = "合同原件"
            table.columns[0].width = Inches(1.5)
            table.columns[1].width = Inches(3.5)
            svc._apply_table_layout(doc)
            # 已显式设置且未超版心的列宽应保留（固定列优先），未被密度算法覆盖
            assert abs(table.columns[0].width.inches - 1.5) < 0.05
            assert abs(table.columns[1].width.inches - 3.5) < 0.05

        asyncio.run(run())

    def test_service_apply_table_layout_e2e(self):
        """端到端：_generate_docx_bytes 生成文档内含布局后的表格"""
        import asyncio
        import io

        MaterializationService = pytest.importorskip(
            "services.case.document.materialization"
        ).MaterializationService

        md_content = (
            "# 测试报告\n\n"
            "| 序号 | 证据名称 | 证明目的 |\n"
            "| --- | --- | --- |\n"
            "| 1 | 劳动合同 | 证明劳动关系 |\n"
            "| 2 | 工资流水 | 证明工资标准 |\n\n"
            "| 列A | 内容 |\n"
            "| --- | --- |\n"
            "| 甲 | 非常非常非常非常非常非常非常长的内容 |\n"
        )

        async def run() -> None:
            svc = MaterializationService.__new__(MaterializationService)  # type: ignore[call-arg]
            docx_bytes, _filename, _size = await svc._generate_docx_bytes(
                workflow_node_key="test_node",
                output_key="test_output",
                title="测试报告",
                content=md_content,
            )
            doc = Document(io.BytesIO(docx_bytes))
            assert len(doc.tables) == 2
            for table in doc.tables:
                widths = [c.width.inches for c in table.columns]
                assert all(w > 0 for w in widths)
                _assert_within_document_page(widths, doc)

        asyncio.run(run())


# ── 7. 智能表头语义识别与第一行加权测试 ─────────────────


class TestSmartHeaderTableLayout:
    """验证智能表头识别（序号紧凑化）、第一行加权与最小安全宽度保底"""

    def test_index_column_gets_compact_width_and_preserves_remaining_space(self):
        """规则验证：列名是'序号'时分配紧凑宽度（~0.50in），保证'序号'不换行，其余空间让渡给主体列"""
        from docx_kit.docx_table_layout import (
            TABLE_LAYOUT_INDEX_COL_INCHES,
            analyze_column_details,
        )

        rows = _rows(
            ["序号", "证据名称", "证明目的"],
            ["1", "房屋买卖合同原件", "证明双方存在房屋买卖合同关系及付款约定事实"],
            [
                "2",
                "银行转账凭证电子回单",
                "证明买受人已按照合同约定向出卖人足额支付首期购房款",
            ],
        )
        densities, num_cols, min_widths, col_types = analyze_column_details(rows)
        assert col_types[0] == "index"
        assert col_types[1] == "long"
        assert col_types[2] == "long"

        widths = _allocate_column_widths(
            densities,
            num_cols,
            min_widths=min_widths,
            col_types=col_types,
        )
        _assert_positive(widths)
        _assert_within_page(widths)

        # 序号列宽度应紧凑（约 0.50 in），远小于证明目的列
        assert abs(widths[0] - TABLE_LAYOUT_INDEX_COL_INCHES) < 0.15
        assert widths[0] < 0.8
        assert widths[2] > widths[0] * 3

    def test_header_longer_than_data_heavily_weighted(self):
        """规则验证：第一行内容长度比其它行大时要重点参考，而非简单平均"""
        analyze_column_details = pytest.importorskip(
            "services.case.document.materialization.utils"
        ).analyze_column_details

        # 第 0 列表头 11 字（权重 22），数据仅 1 字（权重 2）；第 1 列为状态列
        rows = _rows(
            ["违约责任及赔偿标准约定", "状态"],
            ["有", "正常"],
            ["无", "正常"],
            ["有", "正常"],
        )
        densities, num_cols, min_widths, col_types = analyze_column_details(rows)
        # 第一列有效密度应重点参考表头长度（> 20），而非简单求平均 (22+2+2+2)/4 = 7
        assert densities[0] >= 22.0
        # 第一列最小安全宽度应足以容纳表头（> 0.8 in）
        assert min_widths[0] > 0.80

        widths = _allocate_column_widths(
            densities,
            num_cols,
            min_widths=min_widths,
            col_types=col_types,
        )
        _assert_positive(widths)
        _assert_within_page(widths)
        # 第一列因表头很长应获得显著大于第二列的宽度
        assert widths[0] > widths[1] * 2

    def test_evidence_directory_8_columns_smart_layout(self):
        """规则验证：8 列证据目录各列层次分明（序号/页码紧凑，证明目的/证据名称高占比）"""
        rows = _rows(
            [
                "序号",
                "证据名称",
                "证据来源",
                "证据类型",
                "证明目的",
                "页码",
                "原件/复印件",
                "备注",
            ],
            [
                "1",
                "劳动合同书",
                "用人单位",
                "书证",
                "证明劳动者与用人单位之间自2020年起存在合法有效的劳动合同关系",
                "1-5",
                "原件",
                "双方签字盖章完整",
            ],
            [
                "2",
                "银行工资流水",
                "招商银行",
                "书证",
                "证明用人单位每月实发工资金额及奖金发放明细事实",
                "6-12",
                "复印件",
                "加盖银行电子印章",
            ],
        )
        doc = Document()
        table = doc.add_table(rows=len(rows), cols=8)
        _layout_table_widths(rows, table)

        col_widths = [c.width.inches for c in table.columns]
        _assert_within_document_page(col_widths, doc)

        # 序号列 (0)、页码列 (5) 紧凑
        assert col_widths[0] < 1.0
        # 证明目的列 (4) 占比最高
        assert col_widths[4] == max(col_widths)
        assert col_widths[4] > col_widths[0] * 2
