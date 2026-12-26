"""
docx_kit.genre_profiles — 法律文种枚举与版式预设唯一事实源 (SSOT)

职责：
  1. 登记 10 类法律文种枚举，供 `tilo-export` 与核心引擎
     `tilo-core-engine` 的 `DeliverySpec.doc_genre` 镜像引用；
  2. 承载各文种的版式预设（字体字号、页边距、行距）与行为开关（目录、签署区、附件分页）；
  3. 提供 `doc_genre` > `title` > `doc_category` 的文种映射。

约束：预设只在显式传入文种时生效（未传 `doc_genre` 的默认导出路径与 #545 基线逐字节一致）。
"""
from enum import Enum
from typing import Any


class DocGenre(str, Enum):
    """10 类法律文种（全仓唯一枚举出处）。"""

    COMPLAINT = "complaint"
    APPEAL = "appeal"
    DEFENSE = "defense"
    PROCEDURAL = "procedural"
    CONTRACT = "contract"
    LEGAL_OPINION = "legal_opinion"
    LETTER = "letter"
    REVIEW_OPINION = "review_opinion"
    EVIDENCE_CATALOG = "evidence_catalog"
    GENERAL = "general"


DOC_GENRE_VALUES: tuple[str, ...] = tuple(genre.value for genre in DocGenre)

# 司法诉讼类文种（走诉讼文书版式与官方页边距）
JUDICIAL_GENRES: tuple[DocGenre, ...] = (
    DocGenre.COMPLAINT,
    DocGenre.APPEAL,
    DocGenre.DEFENSE,
    DocGenre.PROCEDURAL,
)

# 文种版式预设：键与 `DocumentTemplateConfig` 字段同名，仅承载可直接 replace 的配置项。
# `general` 不覆盖任何键，等价于 #545 默认基线。
GENRE_PRESETS: dict[str, dict[str, Any]] = {
    "complaint": {
        "font_family": "宋体",
        "body_font_size_pt": 14.0,
        "body_font_size_px": 18.67,
        "h1_font_size_pt": 22.0,
        "h2_font_size_pt": 16.0,
        "h3_font_size_pt": 14.0,
        "margin_top_mm": 25.4,
        "margin_bottom_mm": 25.4,
        "margin_left_mm": 31.8,
        "margin_right_mm": 31.8,
        "line_spacing": 1.5,
    },
    "appeal": {
        "font_family": "宋体",
        "body_font_size_pt": 14.0,
        "body_font_size_px": 18.67,
        "h1_font_size_pt": 22.0,
        "h2_font_size_pt": 16.0,
        "h3_font_size_pt": 14.0,
        "margin_top_mm": 25.4,
        "margin_bottom_mm": 25.4,
        "margin_left_mm": 31.8,
        "margin_right_mm": 31.8,
        "line_spacing": 1.5,
    },
    "defense": {
        "font_family": "宋体",
        "body_font_size_pt": 14.0,
        "body_font_size_px": 18.67,
        "h1_font_size_pt": 22.0,
        "h2_font_size_pt": 16.0,
        "h3_font_size_pt": 14.0,
        "margin_top_mm": 25.4,
        "margin_bottom_mm": 25.4,
        "margin_left_mm": 31.8,
        "margin_right_mm": 31.8,
        "line_spacing": 1.5,
    },
    "procedural": {
        "font_family": "宋体",
        "body_font_size_pt": 14.0,
        "body_font_size_px": 18.67,
        "h1_font_size_pt": 22.0,
        "h2_font_size_pt": 16.0,
        "h3_font_size_pt": 14.0,
        "margin_top_mm": 37.0,
        "margin_bottom_mm": 35.0,
        "margin_left_mm": 28.0,
        "margin_right_mm": 26.0,
        "line_spacing": 1.5,
    },
    "contract": {
        "font_family": "宋体",
        "body_font_size_pt": 12.0,
        "body_font_size_px": 16.0,
        "h1_font_size_pt": 18.0,
        "h2_font_size_pt": 14.0,
        "h3_font_size_pt": 12.0,
        "margin_top_mm": 25.4,
        "margin_bottom_mm": 25.4,
        "margin_left_mm": 25.4,
        "margin_right_mm": 25.4,
        "line_spacing": 1.4,
    },
    "legal_opinion": {
        "font_family": "宋体",
        "body_font_size_pt": 12.0,
        "body_font_size_px": 16.0,
        "h1_font_size_pt": 18.0,
        "h2_font_size_pt": 14.0,
        "h3_font_size_pt": 12.0,
        "margin_top_mm": 25.4,
        "margin_bottom_mm": 25.4,
        "margin_left_mm": 31.8,
        "margin_right_mm": 31.8,
        "line_spacing": 1.4,
    },
    "letter": {
        "font_family": "宋体",
        "body_font_size_pt": 12.0,
        "body_font_size_px": 16.0,
        "h1_font_size_pt": 16.0,
        "h2_font_size_pt": 14.0,
        "h3_font_size_pt": 12.0,
        "margin_top_mm": 25.4,
        "margin_bottom_mm": 25.4,
        "margin_left_mm": 25.4,
        "margin_right_mm": 25.4,
        "line_spacing": 1.4,
    },
    "review_opinion": {
        "font_family": "宋体",
        "body_font_size_pt": 12.0,
        "body_font_size_px": 16.0,
        "h1_font_size_pt": 18.0,
        "h2_font_size_pt": 14.0,
        "h3_font_size_pt": 12.0,
        "margin_top_mm": 25.4,
        "margin_bottom_mm": 25.4,
        "margin_left_mm": 28.0,
        "margin_right_mm": 28.0,
        "line_spacing": 1.4,
    },
    "evidence_catalog": {
        "font_family": "宋体",
        "body_font_size_pt": 10.5,
        "body_font_size_px": 14.0,
        "h1_font_size_pt": 16.0,
        "h2_font_size_pt": 14.0,
        "h3_font_size_pt": 10.5,
        "margin_top_mm": 25.4,
        "margin_bottom_mm": 25.4,
        "margin_left_mm": 25.4,
        "margin_right_mm": 25.4,
        "line_spacing": 1.15,
    },
    "general": {},
}

# 文种行为开关：目录默认、无框签署区、附件独立分页
GENRE_FEATURES: dict[str, dict[str, bool]] = {
    "complaint": {"include_toc": False, "borderless_signature": False, "attachment_page_break": True},
    "appeal": {"include_toc": False, "borderless_signature": False, "attachment_page_break": True},
    "defense": {"include_toc": False, "borderless_signature": False, "attachment_page_break": True},
    "procedural": {"include_toc": True, "borderless_signature": False, "attachment_page_break": True},
    "contract": {"include_toc": True, "borderless_signature": True, "attachment_page_break": False},
    "legal_opinion": {"include_toc": True, "borderless_signature": True, "attachment_page_break": True},
    "letter": {"include_toc": False, "borderless_signature": True, "attachment_page_break": False},
    "review_opinion": {"include_toc": True, "borderless_signature": True, "attachment_page_break": True},
    "evidence_catalog": {"include_toc": False, "borderless_signature": False, "attachment_page_break": True},
    "general": {"include_toc": False, "borderless_signature": False, "attachment_page_break": True},
}

# `doc_category` 关键词 → 文种（顺序敏感：先匹配更具体的文种）
CATEGORY_KEYWORD_GENRES: tuple[tuple[tuple[str, ...], DocGenre], ...] = (
    (("起诉", "反诉"), DocGenre.COMPLAINT),
    (("上诉",), DocGenre.APPEAL),
    (("答辩",), DocGenre.DEFENSE),
    (("保全", "调查令", "管辖异议", "申请书"), DocGenre.PROCEDURAL),
    (("合同", "协议"), DocGenre.CONTRACT),
    (("法律意见", "代理词", "代理意见", "辩护意见"), DocGenre.LEGAL_OPINION),
    (("律师函", "催告函", "授权书"), DocGenre.LETTER),
    (("审查意见",), DocGenre.REVIEW_OPINION),
    (("证据目录", "证据清单", "质证"), DocGenre.EVIDENCE_CATALOG),
)


def coerce_doc_genre(value: object) -> DocGenre | None:
    """把外部传入的文种标识规整为 `DocGenre`，未识别或空值返回 None（不抛错）。"""
    if isinstance(value, DocGenre):
        return value
    if not isinstance(value, str):
        return None
    normalized = value.strip().lower()
    if not normalized:
        return None
    try:
        return DocGenre(normalized)
    except ValueError:
        return None


def resolve_doc_genre(
    doc_genre: object = None,
    doc_category: object = None,
    title: object = None,
) -> DocGenre:
    """按 `doc_genre` > `title` 关键词 > `doc_category` 关键词解析文种。

    `title` 比 `doc_category` 更具体（"民事上诉状" 应判 APPEAL 而非按类别笼统归入起诉），
    因此优先于类别关键词；无法识别时回落 `general`。
    """
    explicit = coerce_doc_genre(doc_genre)
    if explicit is not None:
        return explicit

    if isinstance(title, str) and title.strip():
        text = title.strip()
        for keywords, genre in CATEGORY_KEYWORD_GENRES:
            if any(keyword in text for keyword in keywords):
                return genre

    if isinstance(doc_category, str) and doc_category.strip():
        text = doc_category.strip()
        for keywords, genre in CATEGORY_KEYWORD_GENRES:
            if any(keyword in text for keyword in keywords):
                return genre

    return DocGenre.GENERAL


def genre_features(genre: object) -> dict[str, bool]:
    """返回指定文种的行为开关，未识别时回落 `general`。"""
    normalized = coerce_doc_genre(genre)
    key = normalized.value if normalized else DocGenre.GENERAL.value
    return dict(GENRE_FEATURES.get(key, GENRE_FEATURES[DocGenre.GENERAL.value]))


__all__ = [
    "CATEGORY_KEYWORD_GENRES",
    "DOC_GENRE_VALUES",
    "DocGenre",
    "GENRE_FEATURES",
    "GENRE_PRESETS",
    "JUDICIAL_GENRES",
    "coerce_doc_genre",
    "genre_features",
    "resolve_doc_genre",
]
