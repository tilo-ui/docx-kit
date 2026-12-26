"""T022：文书模板设置 → 前端规则档的跨语言同构校验。

基准样例来自 tests/fixtures/document_style_profile.golden.json，
TS 侧由 `sdks/tilo-content-kit/tests/theme-document-template.spec.ts` 读取同一份文件；
两侧实现必须产出完全相同的 profile，否则屏幕排版与 Word 导出会各自漂移。
"""

from __future__ import annotations

import json
from pathlib import Path

from docx_kit.document_style_profile import profile_from_template_settings

FIXTURE = Path(__file__).parent / "fixtures" / "document_style_profile.golden.json"


def _load_cases():
    return json.loads(FIXTURE.read_text(encoding="utf-8"))["cases"]


def test_golden_cases():
    for case in _load_cases():
        opts = case.get("options") or {}
        actual = profile_from_template_settings(
            case["settings"],
            profile_id=opts.get("profile_id", "doc-template"),
            version=opts.get("version", 1),
        )
        assert actual == case["expected"], f"{case['name']}: {actual} != {case['expected']}"


def test_injected_font_family_is_dropped():
    """含分号/花括号的字体名会被丢弃，绝不进入 CSS 变量。"""
    profile = profile_from_template_settings(
        {"font_family": "微软雅黑; background:url(javascript:alert(1))"}
    )
    assert "font-family-body" not in profile["tokens"]
    assert "font-family-heading" not in profile["tokens"]


def test_snake_case_wins_when_both_namings_present():
    profile = profile_from_template_settings(
        {
            "body_font_size_pt": 12,
            "bodyFontSizePt": 16,
            "margin_left_mm": 20,
            "marginLeftMm": 30,
        }
    )
    assert profile["tokens"]["font-size-body"] == "12pt"
    assert profile["tokens"]["page-padding-x"] == "20mm"


def test_non_dict_settings_yield_empty_profile():
    assert profile_from_template_settings(["not", "a", "dict"]) == {
        "profile_id": "doc-template",
        "version": 1,
        "tokens": {},
        "modifiers": [],
    }
