"""
docx_kit.template_config — Word 导出与前端 A4 显示共享的文档模板配置（SSOT）

职责：定义 Word 导出与前端页面显示时所需的文档模板配置（页眉、页脚、正文字号、水印等）。
      作为前后端一致的唯一事实源，前端通过 API 获取，后端导出流水线直接读取。

设计说明：
  - 所有页眉/页脚/字号/水印文案在此处统一维护
  - 前端 A4Page 组件通过 GET /api/v1/document-template 接口获取此配置
  - 后端 DocxBuilder / Draftsman 直接 import 本模块，保证前后端渲染一致
"""

from __future__ import annotations

import math
from dataclasses import asdict, dataclass, replace
from typing import Any

# ─── 默认合规文案常量（当用户未自定义或为空时默认兜底） ───────────────
DEFAULT_HEADER_RIGHT = "田螺法律 · 智能法律研判"
DEFAULT_FOOTER_LEFT = "机密办案底稿 · 仅供内部参考"
DEFAULT_FOOTER_FULL = "机密办案底稿 · 仅供内部参考"
DEFAULT_WATERMARK_TEXT = "机密资料 · 严禁外传"
DEFAULT_WATERMARK_WORD_TEXT = "机密资料 · 严禁外传"

# 证据目录表格边框宽度（pt）统一取值契约：默认 0.5pt 窄边框，允许 0.25~3.0pt
DEFAULT_EVIDENCE_BORDER_PT = 0.5
MIN_EVIDENCE_BORDER_PT = 0.25
MAX_EVIDENCE_BORDER_PT = 3.0


@dataclass(frozen=True)
class DocumentTemplateConfig:
    """文档模板配置（SSOT）"""

    # ─── 页眉 ─────────────────────────────────────────────
    # 前端 A4Page 右侧页眉文案（Word 导出 setup_header 保持一致）
    # 优先采用用户配置，未配置时兜底系统默认合规文案
    header_right: str = DEFAULT_HEADER_RIGHT
    # 前端 A4Page 左侧页眉（由调用方传入 nodeTitle / 报告标题，此处为默认值）

    # ─── 页脚 ─────────────────────────────────────────────
    # 前端 A4Page 左下角页脚文案（Word 导出 setup_footer 保持一致）
    footer_left: str = DEFAULT_FOOTER_LEFT
    # Word 导出页脚右侧完整文案（前端分页时用于页脚显示）
    footer_full: str = DEFAULT_FOOTER_FULL

    # ─── 正文字号（pt） ───────────────────────────────────
    # 前端 Tiptap 编辑器 body 字号（四号 14pt，px 换算：px = pt * 4/3）
    body_font_size_pt: float = 14.0
    body_font_size_px: float = 18.67

    # 一级标题字号（二号 22pt）
    h1_font_size_pt: float = 22.0
    h1_font_size_px: float = 29.33

    # 二级标题字号（三号 16pt）
    h2_font_size_pt: float = 16.0
    h2_font_size_px: float = 21.33

    # 三级标题字号（四号 14pt 加粗）
    h3_font_size_pt: float = 14.0
    h3_font_size_px: float = 18.67

    # ─── 表格字号（pt） ──────────────────────────────────
    # 前端表格内容字号，Word 导出表格内容字号
    table_font_size_pt: float = 10.0
    table_font_size_px: float = 13.33

    # 表头字号（pt）
    table_header_font_size_pt: float = 10.0
    table_header_font_size_px: float = 13.33

    # ─── 字体 ────────────────────────────────────────────
    # 正文/标题/表格统一字体（前端与 Word 导出一致）
    font_family: str = "宋体"

    # ─── 水印 ────────────────────────────────────────────
    # 前端 PaginationPlus 水印文案（CSS SVG data-uri 中）
    watermark_text: str = DEFAULT_WATERMARK_TEXT
    # Word 导出水印文案（setup_header 中 PowerPlusWaterMarkObject string）
    watermark_word_text: str = DEFAULT_WATERMARK_WORD_TEXT
    watermark_opacity: float = 0.03  # 前端 SVG fill-opacity
    watermark_word_opacity: float = 0.25  # Word VML fill opacity

    # ─── 页面尺寸与边距（mm） ─────────────────────────────
    # A4 纸张物理尺寸：210mm × 297mm
    page_width_mm: float = 210.0
    page_height_mm: float = 297.0
    # A4 页边距：前端 A4Page 的 px-[31.8mm] py-[25.4mm] 与 Word section 边距保持一致
    margin_top_mm: float = 25.4
    margin_bottom_mm: float = 25.4
    margin_left_mm: float = 31.8
    margin_right_mm: float = 31.8

    # ─── 扩展版面与页码、Logo ─────────────────────────────
    # 页边距预设（standard / compact / official / custom）
    margin_preset: str = "standard"
    # 页码格式（chinese_full: "第 X 页 共 Y 页", simple_slash: "X / Y", number_only: "X"）
    page_number_format: str = "chinese_full"
    # 首页是否显示页码
    show_page_number_on_first_page: bool = True
    # 律所 Logo 图片 URL 或相对静态地址
    logo_url: str = ""
    # 段落行间距倍数（统一默认 1.5 倍）
    line_spacing: float = 1.5
    # 专用标题字体，为空时跟随 font_family
    heading_font_family: str = ""
    # 可选西文字体（为空时全篇统一 font_family，保持 #545 单字体基线）
    latin_font_family: str = ""
    # 文种版式预设标识（为空表示未启用文种预设，导出与 #545 基线等价）
    genre_preset: str = ""
    # 证据目录表格边框宽度（pt）：默认 0.5pt 窄边框（外框与内线统一线宽）
    evidence_border_pt: float = DEFAULT_EVIDENCE_BORDER_PT

    @property
    def printable_width_mm(self) -> float:
        """实际可用版心宽度（mm），动态计算：纸张总宽 - 左边距 - 右边距"""
        return max(self.page_width_mm - self.margin_left_mm - self.margin_right_mm, 50.0)

    @property
    def printable_width_inches(self) -> float:
        """实际可用版心宽度（英寸），精确折算：1 inch = 25.4 mm"""
        return round(self.printable_width_mm / 25.4, 4)

    @property
    def printable_width_px(self) -> int:
        """实际可用版心宽度（96 DPI 屏幕像素）"""
        return round((self.printable_width_mm / 25.4) * 96)

    # ─── 元数据 ──────────────────────────────────────────
    meta_prefix: str = "文件编号："
    meta_date_format: str = "%Y年%m月%d日"

    def to_dict(self) -> dict[str, Any]:
        """转换为可序列化字典，供 API 返回。"""
        res = asdict(self)
        res["printable_width_mm"] = self.printable_width_mm
        res["printable_width_inches"] = self.printable_width_inches
        res["printable_width_px"] = self.printable_width_px
        return res


# 全局单例：文档模板配置
DOCUMENT_TEMPLATE_CONFIG = DocumentTemplateConfig()

# ─── 司法文书统一排版与版心基准常量 (#545) ───────────────────────
JUDICIAL_BODY_FONT_SIZE_PT = 14.0  # 四号 (14pt)
JUDICIAL_TITLE_FONT_SIZE_PT = 22.0  # 二号 (22pt)
JUDICIAL_HEADING_FONT_SIZE_PT = 16.0  # 三号 (16pt)
JUDICIAL_SUBHEADING_FONT_SIZE_PT = 14.0  # 四号 (14pt)
JUDICIAL_BODY_FONT_CN = "宋体"  # 统一跨平台文书字体
JUDICIAL_TITLE_FONT_CN = "宋体"
JUDICIAL_HEADING_FONT_CN = "宋体"
JUDICIAL_SUBHEADING_FONT_CN = "宋体"
JUDICIAL_LINE_SPACING = 1.5  # 统一 1.5 倍行距
JUDICIAL_MARGIN_TOP_MM = 25.4  # 上边距 2.54cm
JUDICIAL_MARGIN_BOTTOM_MM = 25.4  # 下边距 2.54cm
JUDICIAL_MARGIN_LEFT_MM = 31.8  # 左边距 3.18cm
JUDICIAL_MARGIN_RIGHT_MM = 31.8  # 右边距 3.18cm

# 预设页边距定义（mm）
MARGIN_PRESETS: dict[str, dict[str, float]] = {
    "standard": {
        "margin_top_mm": 25.4,
        "margin_bottom_mm": 25.4,
        "margin_left_mm": 31.8,
        "margin_right_mm": 31.8,
    },
    "compact": {
        "margin_top_mm": 15.0,
        "margin_bottom_mm": 15.0,
        "margin_left_mm": 15.0,
        "margin_right_mm": 15.0,
    },
    "official": {
        "margin_top_mm": 37.0,
        "margin_bottom_mm": 35.0,
        "margin_left_mm": 28.0,
        "margin_right_mm": 26.0,
    },
}

# 允许的中文字体方案白名单
ALLOWED_FONTS: tuple[str, ...] = (
    "微软雅黑",
    "仿宋",
    "仿宋_GB2312",
    "宋体",
    "思源宋体",
    "思源黑体",
    "楷体",
    "黑体",
    "方正小标宋简体",
    "方正小标宋",
    "标宋",
    "Arial",
    "Times New Roman",
)

# 允许的页码格式白名单
ALLOWED_PAGE_NUMBER_FORMATS: tuple[str, ...] = (
    "chinese_full",
    "simple_slash",
    "number_only",
)

# 个人中心「文档模板设置」可配置的文案字段白名单（空字符串 = 不渲染该元素）
USER_CONFIGURABLE_TEXT_FIELDS: tuple[str, ...] = (
    "header_right",
    "footer_left",
    "footer_full",
    "watermark_text",
    "watermark_word_text",
    "logo_url",
)

# 前端 camelCase 与后端 snake_case 键双向容错映射
KEY_ALIAS_MAP: dict[str, str] = {
    "headerRight": "header_right",
    "footerLeft": "footer_left",
    "footerFull": "footer_full",
    "watermarkText": "watermark_text",
    "watermarkWordText": "watermark_word_text",
    "marginPreset": "margin_preset",
    "marginTopMm": "margin_top_mm",
    "marginBottomMm": "margin_bottom_mm",
    "marginLeftMm": "margin_left_mm",
    "marginRightMm": "margin_right_mm",
    "bodyFontSizePt": "body_font_size_pt",
    "fontFamily": "font_family",
    "logoUrl": "logo_url",
    "pageNumberFormat": "page_number_format",
    "showPageNumberOnFirstPage": "show_page_number_on_first_page",
    "lineSpacing": "line_spacing",
    "headingFontFamily": "heading_font_family",
    "latinFontFamily": "latin_font_family",
    "genrePreset": "genre_preset",
    "evidenceBorderPt": "evidence_border_pt",
}

# 文案字段长度上限（与 schemas.system.user 中 DocumentTemplateSettingsUpdate 保持一致）
USER_TEXT_FIELD_MAX_LENGTH = 60


def _flatten_settings(user_settings: dict[str, Any] | None) -> dict[str, Any]:
    """把用户配置字典中的分组子字典（page/margins/typography 等）拍平为单层键值。"""
    if not user_settings or not isinstance(user_settings, dict):
        return {}
    flat_settings: dict[str, Any] = dict(user_settings)
    for sub_k in ("page", "margins", "margin", "typography", "styles"):
        sub_dict = user_settings.get(sub_k)
        if isinstance(sub_dict, dict):
            flat_settings.update(sub_dict)
    return flat_settings


def _normalize_evidence_border_pt(raw_value: Any) -> float | None:
    """把单个边框宽度原始值归一化为合法 pt；拒绝 bool/NaN/Inf/越界，非法返回 None。"""
    if raw_value is None or isinstance(raw_value, bool):
        return None
    try:
        border_pt = float(raw_value)
    except (TypeError, ValueError, OverflowError):
        return None
    if not math.isfinite(border_pt):
        return None
    if border_pt < MIN_EVIDENCE_BORDER_PT or border_pt > MAX_EVIDENCE_BORDER_PT:
        return None
    return round(border_pt, 2)


def _get_evidence_border_raw(user_settings: Any) -> Any:
    """按 KEY_ALIAS_MAP 统一读取 snake_case / camelCase 边框宽度配置。"""
    if not isinstance(user_settings, dict):
        return user_settings
    flat = _flatten_settings(user_settings)
    raw = flat.get("evidence_border_pt")
    if raw is not None:
        return raw
    for alias, canonical in KEY_ALIAS_MAP.items():
        if canonical == "evidence_border_pt" and flat.get(alias) is not None:
            return flat.get(alias)
    return None


def resolve_evidence_border_pt(user_settings: Any = None) -> float:
    """解析证据目录表格边框宽度（pt）。

    支持传入用户设置字典或原始值；缺省、越界、bool、NaN/Inf 等非法值
    统一回退默认 0.5pt 窄边框。
    """
    normalized = _normalize_evidence_border_pt(_get_evidence_border_raw(user_settings))
    return normalized if normalized is not None else DEFAULT_EVIDENCE_BORDER_PT


def _extract_cleaned_overrides(user_settings: dict[str, Any] | None) -> dict[str, Any]:
    """从外部传入的用户偏好字典中提取并清洗可配置字段。

    支持 camelCase 与 snake_case 双向容错，并在空值时执行语义回退：
      - watermark_word_text 为空且 watermark_text 有值时，自动使用 watermark_text
      - footer_full 为空且 footer_left 有值时，自动使用 footer_left
    """
    if not user_settings or not isinstance(user_settings, dict):
        return {}

    flat_settings = _flatten_settings(user_settings)

    overrides: dict[str, Any] = {}

    # 1. 先读取并校验 margin_preset
    raw_preset = flat_settings.get("marginPreset") or flat_settings.get("margin_preset")
    if isinstance(raw_preset, str) and raw_preset.strip() in MARGIN_PRESETS:
        preset_key = raw_preset.strip()
        overrides["margin_preset"] = preset_key
        # 将预设的四边默认数值先载入
        overrides.update(MARGIN_PRESETS[preset_key])
    elif isinstance(raw_preset, str) and raw_preset.strip() == "custom":
        overrides["margin_preset"] = "custom"

    # 2. 遍历并解析各字段
    for raw_k, raw_v in flat_settings.items():
        canonical_k = KEY_ALIAS_MAP.get(raw_k, raw_k)

        # 文本字段
        if canonical_k in USER_CONFIGURABLE_TEXT_FIELDS:
            if isinstance(raw_v, str):
                cleaned = raw_v.strip()
                max_len = 500 if canonical_k == "logo_url" else USER_TEXT_FIELD_MAX_LENGTH
                if len(cleaned) <= max_len:
                    overrides[canonical_k] = cleaned

        # 边距数值字段 (10.0mm ~ 50.0mm)
        elif canonical_k in ("margin_top_mm", "margin_bottom_mm", "margin_left_mm", "margin_right_mm"):
            try:
                val = float(raw_v)
                if 10.0 <= val <= 50.0:
                    overrides[canonical_k] = round(val, 1)
            except (TypeError, ValueError):
                pass

        # 正文字号 (9.0pt ~ 22.0pt)
        elif canonical_k == "body_font_size_pt":
            try:
                pt_val = float(raw_v)
                if 9.0 <= pt_val <= 22.0:
                    overrides["body_font_size_pt"] = round(pt_val, 1)
                    overrides["body_font_size_px"] = round(pt_val * 4 / 3, 2)
            except (TypeError, ValueError):
                pass

        # 行间距倍数 (1.0 ~ 2.5)
        elif canonical_k == "line_spacing":
            try:
                ls_val = float(raw_v)
                if 1.0 <= ls_val <= 2.5:
                    overrides["line_spacing"] = round(ls_val, 2)
            except (TypeError, ValueError):
                pass

        # 字体方案
        elif canonical_k == "font_family":
            if isinstance(raw_v, str) and raw_v.strip():
                font_name = raw_v.strip()
                if font_name in ALLOWED_FONTS:
                    overrides["font_family"] = font_name

        # 专用标题字体
        elif canonical_k == "heading_font_family":
            if isinstance(raw_v, str) and raw_v.strip():
                h_font_name = raw_v.strip()
                if h_font_name in ALLOWED_FONTS:
                    overrides["heading_font_family"] = h_font_name

        # 可选西文字体（空串表示回归单字体基线）
        elif canonical_k == "latin_font_family":
            if isinstance(raw_v, str):
                latin_name = raw_v.strip()
                if not latin_name or latin_name in ALLOWED_FONTS:
                    overrides["latin_font_family"] = latin_name

        # 文种预设标识
        elif canonical_k == "genre_preset":
            if isinstance(raw_v, str) and raw_v.strip():
                overrides["genre_preset"] = raw_v.strip().lower()

        # 证据目录边框宽度 (0.25pt ~ 3.0pt)
        elif canonical_k == "evidence_border_pt":
            border_pt = _normalize_evidence_border_pt(raw_v)
            if border_pt is not None:
                overrides["evidence_border_pt"] = border_pt

        # 页码格式
        elif canonical_k == "page_number_format":
            if isinstance(raw_v, str) and raw_v.strip() in ALLOWED_PAGE_NUMBER_FORMATS:
                overrides["page_number_format"] = raw_v.strip()

        # 首页显示页码
        elif canonical_k == "show_page_number_on_first_page":
            if isinstance(raw_v, bool):
                overrides["show_page_number_on_first_page"] = raw_v
            elif isinstance(raw_v, (int, str)):
                overrides["show_page_number_on_first_page"] = str(raw_v).lower() in ("true", "1")

    # 智能语义回退：如果专有 Word 字段未设置（甚至包括空字符串显式清空），回退通用字段
    if "watermark_word_text" not in overrides and "watermark_text" in overrides:
        overrides["watermark_word_text"] = overrides["watermark_text"]
    elif not overrides.get("watermark_word_text") and overrides.get("watermark_text"):
        overrides["watermark_word_text"] = overrides["watermark_text"]

    if "footer_full" not in overrides and "footer_left" in overrides:
        overrides["footer_full"] = overrides["footer_left"]
    elif not overrides.get("footer_full") and overrides.get("footer_left"):
        overrides["footer_full"] = overrides["footer_left"]

    return overrides


def get_document_template_instance(
    user_settings: dict[str, Any] | DocumentTemplateConfig | None = None,
) -> DocumentTemplateConfig:
    """获取应用了用户模板偏好的 DocumentTemplateConfig 实例。

    Args:
        user_settings: 用户级文档模板设置字典、或已就绪的 DocumentTemplateConfig。
    """
    if isinstance(user_settings, DocumentTemplateConfig):
        return user_settings

    overrides = _extract_cleaned_overrides(user_settings)
    if not overrides:
        return DOCUMENT_TEMPLATE_CONFIG

    return replace(DOCUMENT_TEMPLATE_CONFIG, **overrides)  # type: ignore[arg-type]


def get_judicial_document_template(
    user_settings: dict[str, Any] | DocumentTemplateConfig | None = None,
) -> DocumentTemplateConfig:
    """获取官方民事诉讼文书导出模板配置（遵循用户自定义绝对优先与最高法司法规范兜底）。

    优先级规约：
    1. 用户自定义绝对优先：系统优先加载用户/律所在系统设置中自定义的 Word 样式配置
       （包含自定义红头/Logo、企业/律所字体、字阶字号、行间距、页边距及页眉页脚页码格式）；
    2. 默认官方 A4 司法规范兜底：当用户未显式配置自定义样式时，自动平滑回退至最高法标准公文版心：
       - A4 版心规范：上下边距 2.54cm，左右边距 3.18cm；
       - 标题层级与字体：居中小二号（18pt）标宋加粗，正文三号（16pt）仿宋_GB2312；
       - 行距：1.35 倍（1.25~1.5 倍区间）。

    Args:
        user_settings: 用户/律所自定义的文档模板偏好字典或已存在的配置实例。

    Returns:
        应用了用户覆盖与官方公文兜底的 DocumentTemplateConfig 实例。
    """
    if isinstance(user_settings, DocumentTemplateConfig):
        return user_settings

    overrides = _extract_cleaned_overrides(user_settings)

    # 统一文书 A4 版心与排版基座 (#545：宋体二号标题 / 四号正文 / 1.5 倍行距，标题跟随正文字体)
    judicial_defaults: dict[str, Any] = {
        "font_family": JUDICIAL_BODY_FONT_CN,
        "heading_font_family": "",
        "body_font_size_pt": JUDICIAL_BODY_FONT_SIZE_PT,
        "body_font_size_px": round(JUDICIAL_BODY_FONT_SIZE_PT * 4 / 3, 2),
        "h1_font_size_pt": JUDICIAL_TITLE_FONT_SIZE_PT,
        "h1_font_size_px": round(JUDICIAL_TITLE_FONT_SIZE_PT * 4 / 3, 2),
        "h2_font_size_pt": JUDICIAL_HEADING_FONT_SIZE_PT,
        "h2_font_size_px": round(JUDICIAL_HEADING_FONT_SIZE_PT * 4 / 3, 2),
        "h3_font_size_pt": JUDICIAL_SUBHEADING_FONT_SIZE_PT,
        "h3_font_size_px": round(JUDICIAL_SUBHEADING_FONT_SIZE_PT * 4 / 3, 2),
        "margin_top_mm": JUDICIAL_MARGIN_TOP_MM,
        "margin_bottom_mm": JUDICIAL_MARGIN_BOTTOM_MM,
        "margin_left_mm": JUDICIAL_MARGIN_LEFT_MM,
        "margin_right_mm": JUDICIAL_MARGIN_RIGHT_MM,
        "line_spacing": JUDICIAL_LINE_SPACING,
        "margin_preset": "standard",
    }

    # 用户显式自定义参数具有最高优先级，覆盖司法基座
    judicial_defaults.update(overrides)

    return replace(DOCUMENT_TEMPLATE_CONFIG, **judicial_defaults)  # type: ignore[arg-type]


def get_document_template_config(user_settings: dict[str, Any] | None = None) -> dict[str, Any]:
    """获取文档模板配置（字典形式，供 API 与前端使用）。

    Args:
        user_settings: 用户级「文档模板设置」覆盖（users.doc_template_settings JSON）。
            非法/超长/非规范值将被过滤，安全回退 SSOT 默认值。
    """
    instance = get_document_template_instance(user_settings)
    return instance.to_dict()


_FIELD_NAMES: frozenset[str] = frozenset(DocumentTemplateConfig.__dataclass_fields__)


def _extract_explicit_user_overrides(
    user_settings: dict[str, Any] | None,
) -> tuple[dict[str, Any], set[str]]:
    """分离「用户显式写入的键」与其清洗后的取值。

    三层优先级需要区分「用户显式配置」与「系统兜底值」：只有显式键才有权覆盖文种预设，
    派生字段（如 `body_font_size_px`）随主键联动，但不计入显式键集合。

    Returns:
        (清洗后的覆盖字典, 显式键名集合)
    """
    flat_settings = _flatten_settings(user_settings)
    if not flat_settings:
        return {}, set()

    overrides = _extract_cleaned_overrides(user_settings)
    explicit_keys: set[str] = set()
    for raw_key in flat_settings:
        canonical_key = KEY_ALIAS_MAP.get(raw_key, raw_key)
        if canonical_key in overrides and canonical_key in _FIELD_NAMES:
            explicit_keys.add(canonical_key)
    return overrides, explicit_keys


def resolve_genre_template(
    genre: Any,
    user_settings: dict[str, Any] | DocumentTemplateConfig | None = None,
) -> DocumentTemplateConfig:
    """按「用户显式配置 > 文种版式预设 > #545 默认基线」解析文种模板。

    Args:
        genre: `DocGenre` 枚举值或文种字符串（未识别时回落 `general`）。
        user_settings: 用户显式模板配置（字典或已就绪实例）。

    Returns:
        应用了文种预设与用户覆盖的 `DocumentTemplateConfig` 实例（`genre_preset` 标明文种）。
    """
    from .genre_profiles import GENRE_PRESETS, JUDICIAL_GENRES, DocGenre, coerce_doc_genre

    if isinstance(user_settings, DocumentTemplateConfig):
        resolved = user_settings
        genre_value = (coerce_doc_genre(genre) or DocGenre.GENERAL).value
        return replace(resolved, genre_preset=genre_value)

    normalized = coerce_doc_genre(genre) or DocGenre.GENERAL
    judicial = normalized in JUDICIAL_GENRES
    base = (
        get_judicial_document_template(None)
        if judicial
        else get_document_template_instance(None)
    )

    preset = dict(GENRE_PRESETS.get(normalized.value, {}))
    cfg = replace(base, **preset) if preset else base

    overrides = _extract_cleaned_overrides(user_settings)
    if overrides:
        cfg = replace(cfg, **overrides)

    # 保持 *_font_size_px 与 *_font_size_pt 始终同源（避免文种预设仅改 pt 后 px 仍沿用基线值）
    px_sync: dict[str, float] = {}
    for size_prefix in ("body", "h1", "h2", "h3", "table", "table_header"):
        pt_attr = f"{size_prefix}_font_size_pt"
        px_attr = f"{size_prefix}_font_size_px"
        pt_val = getattr(cfg, pt_attr, None)
        if isinstance(pt_val, (int, float)):
            expected_px = round(float(pt_val) * 4 / 3, 2)
            if getattr(cfg, px_attr, None) != expected_px:
                px_sync[px_attr] = expected_px
    if px_sync:
        cfg = replace(cfg, **px_sync)  # type: ignore[arg-type]

    return replace(cfg, genre_preset=normalized.value)


