"""document_style_profile.py — 文书模板设置 → 前端规则档（T022 跨语言 SSOT）

背景：
  - 后端导出侧的事实源是 `docx_kit.template_config.DOCUMENT_TEMPLATE_CONFIG`
    与用户 `doc_template_settings`（`resolve_user_settings` 按案件创建人反查）；
  - 前端渲染侧的事实源是 `@tilo-ui/content-kit/theme` 的 `DocumentStyleProfile`。

两边读的是**同一份** `DocumentTemplateSettingsResponse`，但字段名一个是 snake_case
（DB JSON）、一个是 camelCase（CamelCaseBaseModel 序列化），单位也不同（mm / pt vs CSS）。
本模块把这份配置归一化为与前端同构的 profile dict，使"屏幕所见"与"Word 导出所得"
可以从同一个输入推导，避免两边各自硬编码字号/页边距。

与前端 `src/theme/document-template.ts` 逐字段对齐，任何一侧改动都必须同步
`tests/fixtures/document_style_profile.golden.json` 并跑两侧测试。
"""

from __future__ import annotations

import re
from typing import Any, Dict, Optional

DEFAULT_PROFILE_ID = "doc-template"
DEFAULT_VERSION = 1

# 与前端 THEME_TOKENS 的 fontFamily 校验等价（允许中文、空格、引号、连字符）
_FONT_FAMILY_RE = re.compile(r"^[\w\s,'\"\-\u4e00-\u9fa5]+$")


def _pick(settings: Dict[str, Any], snake: str, camel: str) -> Any:
    """同时兼容 DB JSON(snake_case) 与 API 响应(camelCase)。"""
    if snake in settings and settings[snake] is not None:
        return settings[snake]
    return settings.get(camel)


def _as_float(value: Any) -> Optional[float]:
    if isinstance(value, bool):
        return None
    try:
        num = float(value)
    except (TypeError, ValueError):
        return None
    if num != num or num in (float("inf"), float("-inf")) or num <= 0:
        return None
    return num


def profile_from_template_settings(
    settings: Optional[Dict[str, Any]],
    *,
    profile_id: str = DEFAULT_PROFILE_ID,
    version: int = DEFAULT_VERSION,
) -> Dict[str, Any]:
    """把文书模板设置转换为前端可消费的规则档。

    Args:
        settings: `DocumentTemplateSettingsResponse` 或其 DB JSON，可为 None。
        profile_id: 规则档标识，默认 `doc-template`。
        version: 后端当前无显式版本号，默认 1；缓存正确性由前端
            `profileFingerprint()` 基于内容保证。后端新增 version 字段后直接透传即可。

    Returns:
        与 `DocumentStyleProfile` 同构的 dict：`profile_id` / `version` /
        `tokens` / `modifiers`。缺字段或格式非法的项直接省略，不填臆造默认值。
    """
    profile: Dict[str, Any] = {
        "profile_id": profile_id,
        "version": version,
        "tokens": {},
        "modifiers": [],
    }
    if not isinstance(settings, dict):
        return profile

    tokens: Dict[str, str] = profile["tokens"]

    family = _pick(settings, "font_family", "fontFamily")
    if isinstance(family, str):
        cleaned = family.strip()
        if cleaned and _FONT_FAMILY_RE.match(cleaned):
            tokens["font-family-body"] = cleaned
            tokens["font-family-heading"] = cleaned

    body_pt = _as_float(_pick(settings, "body_font_size_pt", "bodyFontSizePt"))
    if body_pt is not None:
        tokens["font-size-body"] = f"{body_pt:g}pt"

    margin_left = _as_float(_pick(settings, "margin_left_mm", "marginLeftMm"))
    if margin_left is not None:
        # 前端版心左右对称，取左边距；后端若左右不等，导出仍各自按配置设置。
        tokens["page-padding-x"] = f"{margin_left:g}mm"

    margin_top = _as_float(_pick(settings, "margin_top_mm", "marginTopMm"))
    if margin_top is not None:
        tokens["page-padding-y"] = f"{margin_top:g}mm"

    return profile
