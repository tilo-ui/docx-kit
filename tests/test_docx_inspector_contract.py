"""test_docx_inspector_contract — 封闭缺陷码表、评估 JSON 契约与 PDF 降级边界测试（228）。"""
from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement

from docx_kit.docx_inspector import (
    DEFECT_CODES,
    MAX_PAE_REFINE_ROUNDS,
    Defect,
    DocxEvaluationReport,
    evaluate_docx,
    run_pae_refine_cycle,
)
from docx_kit.docx_pagination import apply_different_first_page, inject_page_number_fields
from docx_kit.docx_styles import setup_styles


def _make_clean_doc(path: Path) -> Path:
    doc = Document()
    setup_styles(doc, {"genrePreset": "general"})
    title = doc.add_paragraph("测试法律意见书")
    title.style = doc.styles["Title"]
    title.paragraph_format.keep_with_next = True
    h1 = doc.add_paragraph("一、基本事实")
    h1.style = doc.styles["Heading 1"]
    h1.paragraph_format.keep_with_next = True
    doc.add_paragraph("正文内容完整，无占位符或内部路径。")
    doc.add_paragraph("此致")
    doc.add_paragraph("具状人：张三")

    footer_p = doc.sections[0].footer.add_paragraph()
    inject_page_number_fields(footer_p, {"pageNumberFormat": "chinese_full"})
    doc.save(str(path))
    return path


def test_defect_codes_closed_14_and_report_json_schema():
    expected_codes = (
        "PLACEHOLDER_LEAK",
        "PATH_LEAK",
        "TITLE_TRAILING_PERIOD",
        "TITLE_STYLE_MISSING",
        "HEADING_KEEP_WITH_NEXT_MISSING",
        "SIGNATURE_BLOCK_MISSING",
        "TABLE_SPLIT_UNGUARDED",
        "TABLE_HEADER_NOT_REPEATED",
        "FONT_INCONSISTENT",
        "PAGE_FIELD_MISSING",
        "FIRST_PAGE_NUMBER_VISIBLE",
        "ORPHAN_HEADING",
        "TABLE_OVERFLOW",
        "PDF_RENDER_UNAVAILABLE",
    )
    assert DEFECT_CODES == expected_codes
    assert len(DEFECT_CODES) == 14
    assert MAX_PAE_REFINE_ROUNDS == 4

    report = DocxEvaluationReport(
        passed=False,
        genre="legal_opinion",
        page_stats={"pages": None, "render": "disabled"},
        blocking=[Defect(code="PLACEHOLDER_LEAK", target="para#1", hint="清理占位符")],
        warnings=[Defect(code="PDF_RENDER_UNAVAILABLE", severity="warning", hint="降级")],
    )
    parsed = json.loads(report.to_json())
    assert set(parsed.keys()) == {"passed", "genre", "page_stats", "blocking", "warnings"}
    assert parsed["blocking"] == [{"code": "PLACEHOLDER_LEAK", "page": None, "target": "para#1", "hint": "清理占位符"}]
    assert parsed["warnings"] == [{"code": "PDF_RENDER_UNAVAILABLE", "page": None, "target": "", "hint": "降级"}]


def test_evaluate_docx_detects_blocking_defects(tmp_path: Path):
    doc = Document()
    p_title = doc.add_paragraph("民事起诉状。")
    p_title.style = doc.styles["Title"]
    doc.add_paragraph("待核实金额：{{amount}}，路径：/home/user/work/a.txt")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "栏位"
    table.cell(1, 0).text = "数值"
    path = tmp_path / "defective.docx"
    doc.save(str(path))

    report = evaluate_docx(path, genre="complaint", render_pdf=False)
    codes = {d.code for d in report.blocking}
    assert report.passed is False
    assert "PLACEHOLDER_LEAK" in codes
    assert "PATH_LEAK" in codes
    assert "TITLE_TRAILING_PERIOD" in codes
    assert "PAGE_FIELD_MISSING" in codes
    assert "TABLE_HEADER_NOT_REPEATED" in codes
    assert "TABLE_SPLIT_UNGUARDED" in codes
    assert codes <= set(DEFECT_CODES)


def test_evaluate_docx_detects_first_page_number_visible(tmp_path: Path):
    path = _make_clean_doc(tmp_path / "first_page_visible.docx")
    report = evaluate_docx(
        path,
        genre="legal_opinion",
        user_settings={"show_page_number_on_first_page": False},
        render_pdf=False,
    )
    assert report.passed is False
    assert any(d.code == "FIRST_PAGE_NUMBER_VISIBLE" for d in report.blocking)

    doc = Document(str(path))
    apply_different_first_page(doc, {"show_page_number_on_first_page": False})
    doc.save(str(path))
    fixed = evaluate_docx(
        path,
        genre="legal_opinion",
        user_settings={"show_page_number_on_first_page": False},
        render_pdf=False,
    )
    assert fixed.passed is True


def test_evaluate_docx_render_pdf_unavailable_emits_warning_without_blocking(tmp_path: Path, monkeypatch):
    path = _make_clean_doc(tmp_path / "clean.docx")
    monkeypatch.setattr("docx_kit.docx_inspector._render_pdf_pages", lambda _: None)

    thoughts: list[str] = []
    report = evaluate_docx(
        path,
        genre="legal_opinion",
        render_pdf=True,
        on_thought_delta=thoughts.append,
    )
    assert report.passed is True
    assert report.page_stats == {"pages": None, "render": "skipped"}
    assert [w.code for w in report.warnings] == ["PDF_RENDER_UNAVAILABLE"]
    assert any("静态质检完成" in t for t in thoughts)


def test_evaluate_docx_render_pdf_collects_layout_warnings(tmp_path: Path, monkeypatch):
    path = _make_clean_doc(tmp_path / "clean_rendered.docx")
    monkeypatch.setattr(
        "docx_kit.docx_inspector._render_pdf_pages",
        lambda _: {"pages": 3, "orphan_headings": [{"page": 2, "text": "一、事实"}], "split_tables": [2]},
    )
    report = evaluate_docx(path, genre="legal_opinion", render_pdf=True)
    assert report.passed is True
    assert report.page_stats == {"pages": 3, "render": "libreoffice"}
    warning_codes = [w.code for w in report.warnings]
    assert "ORPHAN_HEADING" in warning_codes
    assert "TABLE_OVERFLOW" in warning_codes


def test_run_pae_refine_cycle_max_rounds_and_async_thought_callback(tmp_path: Path):
    out_path = tmp_path / "nested" / "bad.docx"

    def _build_bad(target: Path) -> None:
        d = Document()
        d.add_paragraph("未填 {{placeholder}}")
        d.save(str(target))

    thoughts: list[str] = []

    async def _async_cb(msg: str) -> None:
        thoughts.append(msg)

    report = run_pae_refine_cycle(
        _build_bad,
        out_path,
        genre="general",
        render_pdf=False,
        on_thought_delta=_async_cb,
    )
    assert report.passed is False
    marker = out_path.parent / f".refine_round_{out_path.stem}"
    assert marker.exists() and marker.read_text(encoding="utf-8") == "4"
    assert len(thoughts) >= 4

    def _build_good(target: Path) -> None:
        _make_clean_doc(target)

    ok_report = run_pae_refine_cycle(_build_good, out_path, genre="general", render_pdf=False)
    assert ok_report.passed is True
    assert not marker.exists()


def test_clean_doc_with_properly_guarded_table_passes(tmp_path: Path):
    path = _make_clean_doc(tmp_path / "with_table.docx")
    doc = Document(str(path))
    table = doc.add_table(rows=2, cols=2)
    for idx, row in enumerate(table.rows):
        tr_pr = row._tr.get_or_add_trPr()
        if idx == 0:
            tr_pr.append(OxmlElement("w:tblHeader"))
        tr_pr.append(OxmlElement("w:cantSplit"))
    doc.save(str(path))

    report = evaluate_docx(path, genre="general", render_pdf=False)
    assert report.passed is True
    assert report.blocking == []
