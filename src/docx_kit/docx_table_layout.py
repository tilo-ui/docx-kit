"""docx_kit.docx_table_layout — Word 表格按内容密度动态布局列宽算法库

职责：
  - 动态解析可用版心宽度（从文档页面配置、模板单例或参数）
  - 单元格可见字符宽度估算（CJK 双宽 / Latin 单宽）
  - Markdown / Tiptap JSON 表格转换为二维单元格数据
  - 识别表头类型（序号类/紧凑类/长文本类/标准类）与列密度权重分析
  - 计算每列最小安全宽度（防折行）与单列占比上限约束（防挤压）
  - 分配列宽并将计算结果应用到 python-docx 表格（固定布局 + tblGrid + tcW）
"""

from __future__ import annotations

import logging
import re
from typing import Any, Dict, List, Optional, Sequence, Tuple

logger = logging.getLogger(__name__)


def get_printable_page_width_inches(
    template_config: Optional[Any] = None,
    page_width_mm: Optional[float] = None,
    margin_left_mm: Optional[float] = None,
    margin_right_mm: Optional[float] = None,
) -> float:
    """动态计算当前文档模板或指定页面尺寸下的可用版心总宽度（英寸）。
    动态计算规则：
      1. 优先从传入的 template_config 实例中读取 printable_width_inches
      2. 传入的 page_width_mm / margin_left_mm / margin_right_mm 动态换算
      3. 从 docx_kit.template_config.DOCUMENT_TEMPLATE_CONFIG 全局单例动态读取
      4. 兜底默认 A4 尺寸 (210mm - 31.8mm*2 = 146.4mm = 5.7638 in)
    """
    try:
        if template_config is not None and hasattr(template_config, "printable_width_inches"):
            return float(template_config.printable_width_inches)
        if page_width_mm is not None or margin_left_mm is not None or margin_right_mm is not None:
            p_width = page_width_mm if page_width_mm is not None else 210.0
            m_left = margin_left_mm if margin_left_mm is not None else 31.8
            m_right = margin_right_mm if margin_right_mm is not None else 31.8
            return round(max(p_width - m_left - m_right, 50.0) / 25.4, 4)
        from .template_config import DOCUMENT_TEMPLATE_CONFIG
        return float(DOCUMENT_TEMPLATE_CONFIG.printable_width_inches)
    except Exception:
        return round(146.4 / 25.4, 4)


# ── 表格布局常量（Table Layout Algorithm）───────────────────────────────
# 动态计算基准版心宽度（默认基于当前模板配置，支持动态调整）
TABLE_LAYOUT_MAX_TOTAL_INCHES = get_printable_page_width_inches()

# 单列基础最小宽度：容纳常规中文短词 + 两侧内边距（docx 默认 0.08in×2）
TABLE_LAYOUT_MIN_COL_INCHES = 0.50
# 序号列目标固定宽度：紧凑包裹“序号/No.”，严格保证不被强制换行且极大释放空间
TABLE_LAYOUT_INDEX_COL_INCHES = 0.50
# 序号列最小与最大约束
TABLE_LAYOUT_INDEX_MIN_INCHES = 0.42
TABLE_LAYOUT_INDEX_MAX_INCHES = 0.65
# 紧凑型元数据列（日期/金额/类型等）参考宽度
TABLE_LAYOUT_COMPACT_COL_INCHES = 0.80
# 首列在仅 2~3 列且非纯序号时的倾向宽度（字段名等短内容列）
TABLE_LAYOUT_FIRST_COL_INCHES = 1.10
# 首列倾向宽度适用的最大列数（仅 2~3 列生效）
TABLE_LAYOUT_FIRST_COL_MAX_COLS = 3
# 表头长于数据行时的密度加权系数（重点参考第一行）
TABLE_LAYOUT_HEADER_WEIGHT_BOOST = 1.15
# 单字符宽度折算系数（英寸/字符权重，用于根据表头长度推导最小安全宽度）
TABLE_LAYOUT_CHAR_WIDTH_INCHES = 0.032
# 单元格边距预留（英寸）
TABLE_LAYOUT_PADDING_INCHES = 0.15
# 参与密度统计的采样上限（行数），避免超大表格拖慢物化
TABLE_LAYOUT_MAX_SAMPLE_ROWS = 200
# 单列极端内容长度阈值（与中位数的比值）：超过即视为异常，截断采样
TABLE_LAYOUT_EXTREME_RATIO = 20.0
# 极端长度列的最大宽度比例（避免个别超长列挤压其余列）
TABLE_LAYOUT_MAX_COL_RATIO = 0.55

# 正则缓存：inline Markdown 标记（用于估算单元格可见字符数）
TABLE_CELL_STRIP_RE = re.compile(r"\*\*|__|`|~~|\[\[|\]\]")

# ── 表头语义识别正则（Header Semantic Matching）────────────────────────
# 序号/编号类列：分配紧凑宽度，保证“序号”二字不被换行
TABLE_INDEX_HEADER_RE = re.compile(
    r"^(\s*#\s*|序号|序|编号|NO\.?|No\.?|ID|id|项号|顺序|标记|勾选|选择|行号)$",
    re.IGNORECASE,
)
# 紧凑元数据类列：适度紧凑
TABLE_COMPACT_HEADER_RE = re.compile(
    r"^(日期|时间|年份|月份|类型|种类|类别|形式|页码|页数|原件|复印件|原/复件|原件/复印件|金额|币种|状态|级别|签章|盖章|份数|数量|单位|电话|联系电话|邮编|角色|身份)$"
)
# 长文本主干类列：优先获得弹性空间
TABLE_LONG_HEADER_RE = re.compile(
    r"^(证明目的|证据名称|事实描述|主要内容|争议焦点|法律分析|案情摘要|诉讼请求|裁判要点|分析意见|答辩意见|事实与理由|条款内容|备注|说明|补充意见|证据内容|核心事实).*$"
)


def measure_cell_len(text: Any) -> float:
    """估算单元格的可见字符宽度权重（CJK 双宽，Latin/数字单宽）。"""
    if text is None:
        return 0.0
    plain = TABLE_CELL_STRIP_RE.sub("", str(text))
    width = 0.0
    for ch in plain:
        if ch == "\n":
            continue
        # CJK / 全角字符按双宽计，其余按单宽计
        if ord(ch) > 0x2E7F:
            width += 2.0
        else:
            width += 1.0
    return width


def table_rows_from_markdown(table_lines: Sequence[str]) -> List[List[str]]:
    """解析 Markdown 表格行为单元格二维数组，跳过对齐分隔行。"""
    rows: List[List[str]] = []
    for line in table_lines:
        stripped = str(line).strip()
        if re.match(r"^[|\s\-:]+$", stripped) and "-" in stripped:
            continue
        cells = [c.strip() for c in stripped.split("|")]
        if cells and cells[0] == "":
            cells = cells[1:]
        if cells and cells[-1] == "":
            cells = cells[:-1]
        rows.append(cells)
    return rows


def table_rows_from_json(rows: Sequence[Any], num_cols: int) -> List[List[str]]:
    """从 Tiptap table 节点提取 (row_idx, col_idx) → 单元格文本。"""
    result: List[List[str]] = []
    for row_node in rows:
        row_cells = row_node.get("content") or [] if isinstance(row_node, dict) else []
        texts: List[str] = []
        for cell_node in row_cells[:num_cols]:
            if not isinstance(cell_node, dict):
                texts.append("")
                continue
            parts: List[str] = []
            for cell_child in cell_node.get("content") or []:
                if not isinstance(cell_child, dict):
                    continue
                for item in cell_child.get("content") or []:
                    if isinstance(item, dict) and item.get("text") is not None:
                        parts.append(str(item.get("text")))
            texts.append("".join(parts))
        result.append(texts)
    return result


def analyze_column_details(
    rows: Sequence[Sequence[str]],
) -> Tuple[List[float], int, dict[int, float], dict[int, str]]:
    """深度分析每列的表头特征、数据密度及防折行最小安全宽度。
    规则与特性：
      1. 智能识别表头类型（序号类/紧凑元数据类/长文本类/标准类）。
      2. 重点参考第一行（表头）：当第一行内容长度大于后续数据行时，
         赋予高密度权重，而非直接被数据行求平均稀释。
      3. 计算每列最小安全宽度（min_widths），确保表头文本不会被强制单字折行。
    Returns:
        (densities, num_cols, min_widths, col_types)
    """
    if not rows:
        return [], 0, {}, {}
    num_cols = max(len(r) for r in rows)
    if num_cols == 0:
        return [], 0, {}, {}
    sample_rows = rows[:TABLE_LAYOUT_MAX_SAMPLE_ROWS]
    header_row = sample_rows[0] if sample_rows else []
    # 1. 表头语义与最小宽度识别
    col_types: dict[int, str] = {}
    min_widths: dict[int, float] = {}
    for c in range(num_cols):
        h_text = str(header_row[c]).strip() if c < len(header_row) else ""
        h_len = measure_cell_len(h_text)
        if TABLE_INDEX_HEADER_RE.match(h_text):
            col_types[c] = "index"
            min_widths[c] = TABLE_LAYOUT_INDEX_MIN_INCHES
        elif TABLE_COMPACT_HEADER_RE.match(h_text):
            col_types[c] = "compact"
            min_widths[c] = max(
                TABLE_LAYOUT_MIN_COL_INCHES,
                (h_len * TABLE_LAYOUT_CHAR_WIDTH_INCHES) + TABLE_LAYOUT_PADDING_INCHES,
            )
        elif TABLE_LONG_HEADER_RE.match(h_text):
            col_types[c] = "long"
            min_widths[c] = max(
                TABLE_LAYOUT_MIN_COL_INCHES,
                (h_len * TABLE_LAYOUT_CHAR_WIDTH_INCHES) + TABLE_LAYOUT_PADDING_INCHES,
            )
        else:
            col_types[c] = "standard"
            min_widths[c] = max(
                TABLE_LAYOUT_MIN_COL_INCHES,
                (h_len * TABLE_LAYOUT_CHAR_WIDTH_INCHES) + TABLE_LAYOUT_PADDING_INCHES,
            )
    # 2. 列密度分析（第一行权重放大）
    col_lengths: List[List[float]] = [[] for _ in range(num_cols)]
    for r_idx, row in enumerate(sample_rows):
        for c in range(num_cols):
            val = row[c] if c < len(row) else ""
            c_len = measure_cell_len(val)
            col_lengths[c].append(c_len)
    densities: List[float] = []
    for c in range(num_cols):
        lengths = col_lengths[c]
        if not lengths:
            densities.append(1.0)
            continue

        h_val = lengths[0] if len(lengths) > 0 else 0.0
        data_vals = lengths[1:] if len(lengths) > 1 else []

        if data_vals:
            sorted_data = sorted(data_vals)
            med = sorted_data[len(sorted_data) // 2]
            threshold = max(med * TABLE_LAYOUT_EXTREME_RATIO, 20.0)
            filtered_data = [min(v, threshold) for v in data_vals]
            data_avg = sum(filtered_data) / len(filtered_data)
        else:
            data_avg = 0.0

        if h_val > data_avg and data_avg > 0:
            effective_density = (h_val * TABLE_LAYOUT_HEADER_WEIGHT_BOOST + data_avg) / 2.0
        elif data_avg > 0:
            effective_density = data_avg
        else:
            effective_density = h_val if h_val > 0 else 1.0

        densities.append(max(effective_density, 1.0))

    return densities, num_cols, min_widths, col_types


def analyze_column_densities(rows: Sequence[Sequence[str]]) -> Tuple[List[float], int]:
    """计算每列的平均字符权重（密度），用于比例分配列宽（向后兼容接口）。"""
    densities, num_cols, _, _ = analyze_column_details(rows)
    return densities, num_cols


def resolve_max_table_width_inches(
    table: Any = None,
    max_total_inches: Optional[float] = None,
) -> float:
    """动态解析表格排版所需的最大版心宽度（英寸）。

    解析优先级：
      1. 调用方显式传入的 max_total_inches
      2. 从 table 绑定的 python-docx Document sections 中动态读取可用版心宽度 (page_width - left_margin - right_margin)
      3. 从 docx_kit.template_config 中的 DOCUMENT_TEMPLATE_CONFIG 动态计算
      4. 兜底常量 TABLE_LAYOUT_MAX_TOTAL_INCHES
    """
    if max_total_inches is not None and max_total_inches > 0:
        return max_total_inches

    if table is not None:
        try:
            # python-docx 的 Table._parent 通常是 _Body，而不是 Document；
            # _Body 没有 sections，但 part.document 可以回到顶层 Document。
            # 必须沿 owner / part.document 双路径查找，否则会错误回退到
            # DOCUMENT_TEMPLATE_CONFIG 的默认 31.8mm 版心，导致表格只占页面一部分。
            current = table
            seen: set[int] = set()
            while current is not None and id(current) not in seen:
                seen.add(id(current))
                doc = current if hasattr(current, "sections") else None
                part = getattr(current, "part", None)
                if doc is None and part is not None:
                    doc = getattr(part, "document", None)
                if doc is not None and hasattr(doc, "sections"):
                    sections = doc.sections
                    if len(sections) > 0:
                        sec = sections[0]
                        if hasattr(sec, "page_width") and hasattr(sec, "left_margin") and hasattr(sec, "right_margin"):
                            # python-docx 的 Length 是 int 子类，长度相减后返回普通 int，
                            # 不能再调用 .inches，需重新包装为 Emu 后再换算。
                            from docx.shared import Emu

                            total_emu = (
                                int(sec.page_width)
                                - int(sec.left_margin)
                                - int(sec.right_margin)
                            )
                            w = Emu(max(total_emu, 0)).inches
                            if w > 0:
                                return float(round(w, 4))
                current = getattr(current, "_parent", None)
        except Exception:
            pass

    return get_printable_page_width_inches()


def allocate_column_widths(
    densities: Sequence[float],
    num_cols: int,
    fixed_widths: Optional[Dict[int, float]] = None,
    min_widths: Optional[Dict[int, float]] = None,
    col_types: Optional[Dict[int, str]] = None,
    max_total_inches: Optional[float] = None,
) -> List[float]:
    """按内容密度比例分配列宽（单位：英寸）。

    Args:
        densities: 每列的平均字符权重（长度 ≥ num_cols）
        num_cols: 列数
        fixed_widths: 需保留的固定列宽 {col_idx: inches}（如 Tiptap colwidth）
        min_widths: 每列最小安全宽度 {col_idx: inches}（防表头折行）
        col_types: 每列类型 {col_idx: 'index'|'compact'|'long'|'standard'}
        max_total_inches: 可用最大版心宽度（英寸，不传则动态获取）

    规则：
      - 固定列（colwidth）优先保留原始宽度，其余列在剩余空间内按密度分配
      - 智能识别序号列（'index'）：自动分配紧凑固定宽度（~0.50 in），严格保证“序号”二字不被换行，并将空间让渡给主体列
      - 2~3 列时若首列非纯序号，给予较小宽度（字段名等短内容列）
      - 每列不低于其防折行最小安全宽度 `min_widths`（默认 `TABLE_LAYOUT_MIN_COL_INCHES`）
      - 单列占比不超过 `TABLE_LAYOUT_MAX_COL_RATIO`，防止极端超长列挤压其余列
      - 总宽不超过动态计算的版心可用宽度
    """
    if num_cols == 0 or not densities:
        return []

    clean_fixed: Dict[int, float] = {
        idx: float(w)
        for idx, w in (fixed_widths or {}).items()
        if isinstance(w, (int, float))
        and not isinstance(w, bool)
        and 0 <= idx < num_cols
        and float(w) > 0
    }

    # 智能序号列识别：如果某列被判定为序号列且未显式指定 fixed_widths，
    # 且总列数 >= 2 时，自动锁定为紧凑序号列宽（0.50 in），确保“序号”不换行同时释放大量空间
    if col_types and num_cols >= 2:
        for idx, c_type in col_types.items():
            if c_type == "index" and idx not in clean_fixed and 0 <= idx < num_cols:
                clean_fixed[idx] = TABLE_LAYOUT_INDEX_COL_INCHES

    max_total = resolve_max_table_width_inches(None, max_total_inches)
    fixed_total = sum(clean_fixed.values())

    # 若固定列已超出页面宽度：先为自由列保留最小宽度，固定列等比压缩到剩余空间
    if fixed_total >= max_total:
        free_count = num_cols - len(clean_fixed)
        reserve = free_count * TABLE_LAYOUT_MIN_COL_INCHES
        available_for_fixed = max_total - reserve
        if available_for_fixed > 0 and fixed_total > 0:
            scale = min(1.0, available_for_fixed / fixed_total)
            widths_out: List[float] = [0.0] * num_cols
            for idx, w in clean_fixed.items():
                widths_out[idx] = w * scale
            for idx in range(num_cols):
                if idx not in clean_fixed:
                    widths_out[idx] = TABLE_LAYOUT_MIN_COL_INCHES
            return widths_out
        scale = max_total / fixed_total if fixed_total > 0 else 1.0
        widths_out = [0.0] * num_cols
        for idx, w in clean_fixed.items():
            widths_out[idx] = w * scale
        return widths_out

    free_idx = [i for i in range(num_cols) if i not in clean_fixed]
    free_budget = max_total - fixed_total

    # 密度归一化（仅自由列参与比例分配）
    free_dens = [float(densities[i]) for i in free_idx] if free_idx else []
    total_density = sum(free_dens)
    if total_density <= 0:
        ratios = [1.0 / len(free_idx)] * len(free_idx) if free_idx else []
    else:
        ratios = [d / total_density for d in free_dens]

    widths: List[float] = [0.0] * num_cols
    for i in range(num_cols):
        widths[i] = clean_fixed.get(i, 0.0)
    for idx, ratio in zip(free_idx, ratios):
        widths[idx] = ratio * free_budget

    # 准备每列的最小安全宽度
    col_min_bounds: Dict[int, float] = {}
    for i in range(num_cols):
        if min_widths and i in min_widths:
            col_min_bounds[i] = min_widths[i]
        else:
            col_min_bounds[i] = TABLE_LAYOUT_MIN_COL_INCHES

    total_min_required = sum(col_min_bounds[i] for i in free_idx)
    # 若自由列总数无法满足每列最小安全宽度（列数过多或预算过小），等比分摊可用空间
    if total_min_required > free_budget and free_idx:
        per_col = free_budget / len(free_idx)
        for idx in free_idx:
            widths[idx] = per_col
    else:
        # 最小值约束：不足最小安全宽度的列补齐，超出部分从富余列回收
        for i in free_idx:
            target_min = col_min_bounds[i]
            if widths[i] < target_min:
                deficit = target_min - widths[i]
                widths[i] = target_min
                surplus_idx = [
                    j for j in free_idx
                    if j != i and widths[j] > col_min_bounds[j]
                ]
                if not surplus_idx:
                    break
                surplus_total = sum(widths[j] - col_min_bounds[j] for j in surplus_idx)
                take = min(deficit, surplus_total)
                for j in surplus_idx:
                    avail = widths[j] - col_min_bounds[j]
                    widths[j] -= take * (avail / surplus_total) if surplus_total > 0 else 0

        # 单列占比上限约束（防极端长列挤压，固定列不受限）
        if num_cols > 2:
            cap = max_total * TABLE_LAYOUT_MAX_COL_RATIO
            for i in free_idx:
                if widths[i] <= cap:
                    continue
                excess = widths[i] - cap
                widths[i] = cap
                surplus_idx = [
                    j for j in free_idx
                    if j != i and widths[j] < cap
                ]
                if not surplus_idx:
                    break
                surplus_total = sum(cap - widths[j] for j in surplus_idx)
                for j in surplus_idx:
                    widths[j] += excess * ((cap - widths[j]) / surplus_total) if surplus_total > 0 else 0

        # 首列小宽度倾向（仅 2~3 列且首列不是固定列）：仅当首列为短标签/属性名列（密度不大于后续列）时收敛到合理宽度
        if 2 <= num_cols <= TABLE_LAYOUT_FIRST_COL_MAX_COLS and 0 in free_idx:
            first_col_type = (col_types or {}).get(0, "standard")
            rest_dens_avg = sum(densities[j] for j in free_idx if j != 0) / max(len(free_idx) - 1, 1)
            is_short_label = densities[0] <= rest_dens_avg or first_col_type in ["index", "compact"]
            if is_short_label and first_col_type != "long" and widths[0] > TABLE_LAYOUT_FIRST_COL_INCHES:
                excess = widths[0] - TABLE_LAYOUT_FIRST_COL_INCHES
                widths[0] = TABLE_LAYOUT_FIRST_COL_INCHES
                rest_free = [j for j in free_idx if j != 0]
                rest_total = sum(widths[j] for j in rest_free)
                if rest_total > 0:
                    for j in rest_free:
                        widths[j] += excess * (widths[j] / rest_total)

    # 最后归一化到页面边界内（避免浮点累积误差）
    total_w = sum(widths)
    if total_w > max_total and total_w > 0:
        scale = max_total / total_w
        widths = [w * scale for w in widths]

    return widths


def apply_table_widths(
    table: Any,
    widths_inches: Sequence[float],
    max_total_inches: Optional[float] = None,
) -> None:
    """将计算出的列宽应用到 python-docx 表格（单元格 tcW + tblGrid + 列宽 + 固定布局 + 总宽）。"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Emu

    if not widths_inches:
        return
    num_cols = len(table.columns)
    if num_cols == 0:
        return

    # 1. 计算各列 dxa 宽度并做严格总量钳制（动态根据页面/模板版心计算）
    resolved_max = resolve_max_table_width_inches(table, max_total_inches)
    max_total_dxa = int(resolved_max * 1440)  # floor，确保不超页面
    dxa_widths = [int(round(float(w) * 1440)) for w in widths_inches[:num_cols]]
    total_dxa = sum(dxa_widths)
    if total_dxa > max_total_dxa and dxa_widths:
        excess_dxa = total_dxa - max_total_dxa
        widest_idx = max(range(len(dxa_widths)), key=lambda i: dxa_widths[i])
        dxa_widths[widest_idx] = max(dxa_widths[widest_idx] - excess_dxa, 1)
        total_dxa = sum(dxa_widths)

    # 2. 列对象设置宽度
    for i, dxa in enumerate(dxa_widths):
        if i < len(table.columns):
            table.columns[i].width = Emu(int(dxa * 635))

    try:
        tbl = table._tbl
        tblPr = tbl.tblPr

        # 3. 表格级：固定布局 + 总宽度 (tblLayout=fixed, tblW=total_dxa)
        layout = tblPr.find(qn("w:tblLayout"))
        if layout is None:
            layout = OxmlElement("w:tblLayout")
            tblPr.append(layout)
        layout.set(qn("w:type"), "fixed")

        tblW = tblPr.find(qn("w:tblW"))
        if tblW is None:
            tblW = OxmlElement("w:tblW")
            tblPr.append(tblW)
        tblW.set(qn("w:w"), str(max(total_dxa, 0)))
        tblW.set(qn("w:type"), "dxa")

        # 4. 表格级：重建 w:tblGrid (<w:gridCol w:w="..."/>)
        # Word 打开文档时核心依赖 tblGrid 确定每列的基础绝对宽度
        tblGrid = tbl.find(qn("w:tblGrid"))
        if tblGrid is not None:
            tbl.remove(tblGrid)
        tblGrid = OxmlElement("w:tblGrid")
        for dxa in dxa_widths:
            gridCol = OxmlElement("w:gridCol")
            gridCol.set(qn("w:w"), str(dxa))
            tblGrid.append(gridCol)
        tblPr.addnext(tblGrid)

        # 5. 单元格级：设置每一行中每个单元格的 w:tcW 属性，强制 Word 遵守单元格宽度。
        # 合并单元格在 row.cells 中会按逻辑列重复出现，必须按 gridSpan 汇总锚点宽度，
        # 否则同一个 tc 会被后续列宽覆盖，跨列单元格最终只拿到最后一列宽度。
        for row in table.rows:
            handled: set[int] = set()
            for col_idx, cell in enumerate(row.cells):
                if col_idx >= len(dxa_widths):
                    break
                tc = cell._tc
                tc_key = id(tc)
                if tc_key in handled:
                    continue
                handled.add(tc_key)
                grid_span = max(1, int(getattr(cell, "grid_span", 1) or 1))
                span_widths = dxa_widths[col_idx : col_idx + grid_span]
                cell_dxa = sum(span_widths) if span_widths else dxa_widths[col_idx]
                cell.width = Emu(int(cell_dxa * 635))
                tcPr = tc.get_or_add_tcPr()
                tcW = tcPr.find(qn("w:tcW"))
                if tcW is None:
                    tcW = OxmlElement("w:tcW")
                    tcPr.append(tcW)
                tcW.set(qn("w:w"), str(cell_dxa))
                tcW.set(qn("w:type"), "dxa")

    except Exception as width_err:
        logger.warning(f"[DocxTableLayout] 表格总宽/固定布局设置失败，仅保留列宽: {width_err}")


def layout_table_widths(
    rows: Sequence[Sequence[str]],
    table: Any,
    fixed_widths: Optional[Dict[int, float]] = None,
    max_total_inches: Optional[float] = None,
) -> None:
    """表格布局算法入口：分析列密度 → 分配列宽 → 应用到 docx 表格。

    任何异常均不影响表格主体内容的生成（仅记录 warning），保证物化链路稳定。

    Args:
        rows: 单元格二维数组（行 × 列）
        table: python-docx Table 对象
        fixed_widths: 需保留的固定列宽 {col_idx: inches}（如 Tiptap colwidth)
        max_total_inches: 可用最大版心宽度（英寸，不传则动态获取）
    """
    try:
        densities, num_cols, min_widths, col_types = analyze_column_details(rows)
        if num_cols == 0:
            return
        resolved_max = resolve_max_table_width_inches(table, max_total_inches)
        widths = allocate_column_widths(
            densities,
            num_cols,
            fixed_widths=fixed_widths,
            min_widths=min_widths,
            col_types=col_types,
            max_total_inches=resolved_max,
        )
        apply_table_widths(table, widths, max_total_inches=resolved_max)
    except Exception as layout_err:
        logger.warning(f"[DocxTableLayout] 表格布局算法执行失败，回退默认布局: {layout_err}")


def has_real_content(rows: Sequence[Sequence[str]]) -> bool:
    """判断表格是否包含任何非空单元格（纯表头/纯空表格无需应用布局）。"""
    return any(any(str(cell).strip() for cell in row) for row in rows)


__all__ = [
    "TABLE_CELL_STRIP_RE",
    "TABLE_COMPACT_HEADER_RE",
    "TABLE_INDEX_HEADER_RE",
    "TABLE_LAYOUT_CHAR_WIDTH_INCHES",
    "TABLE_LAYOUT_COMPACT_COL_INCHES",
    "TABLE_LAYOUT_EXTREME_RATIO",
    "TABLE_LAYOUT_FIRST_COL_INCHES",
    "TABLE_LAYOUT_FIRST_COL_MAX_COLS",
    "TABLE_LAYOUT_HEADER_WEIGHT_BOOST",
    "TABLE_LAYOUT_INDEX_COL_INCHES",
    "TABLE_LAYOUT_INDEX_MAX_INCHES",
    "TABLE_LAYOUT_INDEX_MIN_INCHES",
    "TABLE_LAYOUT_MAX_COL_RATIO",
    "TABLE_LAYOUT_MAX_SAMPLE_ROWS",
    "TABLE_LAYOUT_MAX_TOTAL_INCHES",
    "TABLE_LAYOUT_MIN_COL_INCHES",
    "TABLE_LAYOUT_PADDING_INCHES",
    "TABLE_LONG_HEADER_RE",
    "allocate_column_widths",
    "analyze_column_densities",
    "analyze_column_details",
    "apply_table_widths",
    "get_printable_page_width_inches",
    "has_real_content",
    "layout_table_widths",
    "measure_cell_len",
    "resolve_max_table_width_inches",
    "table_rows_from_json",
    "table_rows_from_markdown",
]
