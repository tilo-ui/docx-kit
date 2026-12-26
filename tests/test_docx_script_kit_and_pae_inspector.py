"""test_docx_script_kit_and_pae_inspector — 沙箱构建器与确定性质检器（T03 Red）

覆盖 tasks.md T03：
  1. `LegalDocxBuilder` 声明式构建（标题/正文/当事人/表格/签署/附件/TOC/图片/保存）；
  2. `evaluate_docx` 封闭缺陷码表与 `InspectReport` 结构；
  3. `run_pae_refine_cycle` 最多 4 轮收敛、`.refine_round` 落盘与同步/异步 `on_thought_delta`。
"""

import json
import os

import pytest
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from docx_kit.docx_script_kit import LegalDocxBuilder
from docx_kit.docx_inspector import (
    DEFECT_CODES,
    MAX_PAE_REFINE_ROUNDS,
    DocxEvaluationReport,
    evaluate_docx,
    read_refine_round,
    run_pae_refine_cycle,
)


def _build_complaint(path, *, leak: str = ""):
    builder = LegalDocxBuilder.from_sandbox(genre="complaint")
    builder.add_title("民事起诉状")
    builder.add_party_block(
        [
            "原告：张三，男，1980 年 1 月 1 日出生，汉族，住南京市鼓楼区。",
            "被告：李四，男，1982 年 2 月 2 日出生，汉族，住南京市玄武区。",
        ]
    )
    builder.add_heading("诉讼请求", level=1)
    builder.add_body("1. 判令被告偿还原告借款本金 500000 元。")
    builder.add_heading("事实与理由", level=1)
    builder.add_body("2024 年 3 月，被告向原告借款 50 万元。" + leak)
    builder.add_table(
        [["序号", "证据名称"], ["1", "借条"], ["2", "转账凭证"]],
        header_row=True,
    )
    builder.add_signature_block(["此致", "南京市鼓楼区人民法院", "具状人：张三"])
    builder.add_attachment_section("附件一：证据清单", ["1. 借条复印件", "2. 转账凭证"])
    return builder.save(path)


# ─── 1. LegalDocxBuilder ────────────────────────────────────────────
def test_builder_from_sandbox_reads_user_settings(tmp_path):
    settings = tmp_path / "user_template_settings.json"
    settings.write_text(json.dumps({"bodyFontSizePt": 15, "fontFamily": "仿宋"}), encoding="utf-8")

    builder = LegalDocxBuilder.from_sandbox(genre="complaint", settings_path=settings)
    assert builder.config.body_font_size_pt == 15.0
    assert builder.config.font_family == "仿宋"
    assert builder.genre.value == "complaint"


def _make_base_template(path):
    """构造带自定义页眉页脚、页边距与正文样式的参考底稿。"""
    doc = Document()
    section = doc.sections[0]
    section.header.paragraphs[0].text = "模板页眉"
    section.footer.paragraphs[0].text = "模板页脚"
    section.left_margin = Cm(3)
    doc.styles["Normal"].font.name = "仿宋"
    doc.styles["Normal"].font.size = Pt(12)
    doc.add_paragraph("旧模板正文")
    doc.save(path)
    return path


def test_builder_base_docx_preserves_styles_and_headers(tmp_path):
    template = _make_base_template(tmp_path / "template.docx")
    original = template.read_bytes()

    builder = LegalDocxBuilder.from_sandbox(
        genre="complaint",
        base_docx=template,
        clear_body=True,
    )
    builder.add_title("民事起诉状")
    builder.add_body("新正文")
    builder.add_signature_block(["此致", "南京市鼓楼区人民法院", "具状人：张三"])
    output = builder.save(tmp_path / "base_out.docx")

    saved = Document(str(output))
    assert saved.sections[0].header.paragraphs[0].text == "模板页眉"
    assert saved.sections[0].footer.paragraphs[0].text == "模板页脚"
    assert saved.sections[0].left_margin.cm == pytest.approx(3.0, abs=0.01)
    assert saved.styles["Normal"].font.name == "仿宋"
    assert saved.styles["Normal"].font.size == Pt(12)
    texts = [p.text for p in saved.paragraphs]
    assert "旧模板正文" not in texts
    assert texts == ["民事起诉状", "新正文", "此致", "南京市鼓楼区人民法院", "具状人：张三"]
    assert saved.paragraphs[0].style.name == "Title"
    assert all(p.style.name == "Normal" for p in saved.paragraphs[1:])
    assert template.read_bytes() == original


def test_builder_base_docx_applies_explicit_page_frame(tmp_path):
    """底稿模式显式配置页眉/页脚/水印时，必须真正装配进成品且保留底稿页边距。"""
    template = _make_base_template(tmp_path / "template.docx")

    builder = LegalDocxBuilder.from_sandbox(
        genre="complaint",
        base_docx=template,
        clear_body=True,
        template_settings={
            "headerRight": "自定义页眉",
            "footerFull": "自定义页脚",
            "watermarkText": "自定义水印",
        },
    )
    builder.add_title("民事起诉状")
    builder.add_body("新正文")
    output = builder.save(tmp_path / "base_explicit_out.docx")

    saved = Document(str(output))
    assert saved.sections[0].header.paragraphs[0].text == "自定义页眉"
    assert saved.sections[0].footer.paragraphs[0].text == "自定义页脚"
    assert "自定义水印" in saved.sections[0].header._element.xml
    # 底稿页边距不被模板默认值覆盖
    assert saved.sections[0].left_margin.cm == pytest.approx(3.0, abs=0.01)
    assert "模板页眉" not in saved.sections[0].header._element.xml
    assert "模板页脚" not in saved.sections[0].footer._element.xml


def test_builder_base_docx_missing_raises(tmp_path):
    with pytest.raises(FileNotFoundError):
        LegalDocxBuilder.from_sandbox(
            genre="complaint",
            base_docx=tmp_path / "missing.docx",
        )


def test_builder_full_flow(tmp_path):
    path = _build_complaint(tmp_path / "complaint.docx")
    assert path.exists()

    doc = Document(str(path))
    texts = [p.text for p in doc.paragraphs]
    assert "民事起诉状" in texts
    title = [p for p in doc.paragraphs if p.text == "民事起诉状"][0]
    assert title.style.name == "Title"

    attachment = [p for p in doc.paragraphs if p.text.startswith("附件一")][0]
    assert attachment.paragraph_format.page_break_before is True

    table = doc.tables[0]
    assert table.rows[0]._tr.get_or_add_trPr().find(qn("w:tblHeader")) is not None
    for cell in table.rows[0].cells:
        assert cell._tc.get_or_add_tcPr().find(qn("w:shd")).get(qn("w:fill")) == "F2F2F2"

    signature = [p for p in doc.paragraphs if p.text.startswith("具状人")][0]
    assert signature.paragraph_format.keep_with_next is True


def test_builder_add_toc_and_markdown(tmp_path):
    builder = LegalDocxBuilder.from_sandbox(genre="legal_opinion")
    builder.add_toc()
    builder.add_heading("一、事实认定", level=1)
    builder.add_markdown("正文 **加粗** 内容。")
    path = builder.save(tmp_path / "opinion.docx")

    doc = Document(str(path))
    instructions = [node.text or "" for node in doc.element.iter(qn("w:instrText"))]
    assert any("TOC" in text for text in instructions)


# ─── 2. evaluate_docx ───────────────────────────────────────────────
def test_defect_code_table_is_closed():
    assert len(DEFECT_CODES) == 14
    assert "PDF_RENDER_UNAVAILABLE" in DEFECT_CODES
    assert len(set(DEFECT_CODES)) == 14


def test_evaluate_docx_passes_clean_sample(tmp_path):
    path = _build_complaint(tmp_path / "ok.docx")
    report = evaluate_docx(path, genre="complaint")
    assert isinstance(report, DocxEvaluationReport)
    payload = json.loads(report.to_json())
    assert set(payload) == {"passed", "genre", "page_stats", "blocking", "warnings"}
    assert set(payload["page_stats"]) == {"pages", "render"}
    assert payload["passed"] is True, [item["code"] for item in payload["blocking"]]


def test_evaluate_docx_detects_placeholder_and_path_leak(tmp_path):
    path = _build_complaint(tmp_path / "leak.docx", leak="{{姓名}} 见 /home/user/work/scratch")
    report = evaluate_docx(path, genre="complaint")
    codes = {item.code for item in report.blocking}
    assert "PLACEHOLDER_LEAK" in codes
    assert "PATH_LEAK" in codes
    assert report.passed is False


def test_evaluate_docx_detects_unguarded_table(tmp_path):
    doc = Document()
    doc.add_heading("民事起诉状", level=0)
    doc.add_paragraph("正文")
    doc.add_table(rows=2, cols=2)
    path = tmp_path / "unguarded.docx"
    doc.save(path)

    report = evaluate_docx(path, genre="complaint")
    codes = {item.code for item in report.blocking}
    assert "TABLE_HEADER_NOT_REPEATED" in codes
    assert "TABLE_SPLIT_UNGUARDED" in codes


def test_evaluate_docx_render_layer_unavailable(tmp_path, monkeypatch):
    import docx_kit.docx_inspector as inspector

    path = _build_complaint(tmp_path / "render.docx")
    monkeypatch.setattr(inspector, "_render_pdf_pages", lambda *a, **k: None)
    report = evaluate_docx(path, genre="complaint", render_pdf=True)
    assert report.page_stats["render"] == "skipped"
    codes = {item.code for item in report.warnings}
    assert "PDF_RENDER_UNAVAILABLE" in codes


# ─── 3. run_pae_refine_cycle ────────────────────────────────────────
def test_pae_cycle_stops_when_passed(tmp_path):
    out = tmp_path / "cycle.docx"
    calls = []

    def build_fn(path):
        calls.append(path)
        return _build_complaint(path)

    def on_thought(msg):
        calls.append(("thought", msg))

    report = run_pae_refine_cycle(build_fn, out, max_rounds=MAX_PAE_REFINE_ROUNDS, on_thought_delta=on_thought)
    assert report.passed is True
    assert not (tmp_path / f".refine_round_{out.stem}").exists()


def test_pae_cycle_respects_hard_limit_and_writes_round(tmp_path):
    out = tmp_path / "bad.docx"

    def build_fn(path):
        return _build_complaint(path, leak="{{姓名}}")

    report = run_pae_refine_cycle(build_fn, out, max_rounds=MAX_PAE_REFINE_ROUNDS)
    assert report.passed is False
    round_file = tmp_path / f".refine_round_{out.stem}"
    assert round_file.exists()
    assert round_file.read_text(encoding="utf-8").strip() == str(MAX_PAE_REFINE_ROUNDS)


def test_pae_cycle_round_markers_isolated_per_output(tmp_path):
    """229 T23：同目录两份产物的轮次标记互不覆盖，且通过的产物不删对方标记。"""
    bad = tmp_path / "bad.docx"
    good = tmp_path / "good.docx"

    run_pae_refine_cycle(
        lambda path: _build_complaint(path, leak="{{姓名}}"), bad, max_rounds=MAX_PAE_REFINE_ROUNDS
    )
    good_report = run_pae_refine_cycle(_build_complaint, good, max_rounds=MAX_PAE_REFINE_ROUNDS)

    assert good_report.passed is True
    assert read_refine_round(bad) == str(MAX_PAE_REFINE_ROUNDS)
    assert read_refine_round(good) is None
    assert not (tmp_path / ".refine_round").exists()


def test_read_refine_round_legacy_marker_compat(tmp_path):
    """旧版共享 `.refine_round`：不早于产物时采信；早于产物（他人残留）时不误认。"""
    out = tmp_path / "legacy.docx"
    _build_complaint(out)
    legacy = tmp_path / ".refine_round"

    legacy.write_text("4", encoding="utf-8")
    assert read_refine_round(out) == "4"

    old_ts = out.stat().st_mtime - 60
    os.utime(legacy, (old_ts, old_ts))
    assert read_refine_round(out) is None


def test_pae_cycle_supports_async_callback(tmp_path):
    out = tmp_path / "async.docx"
    thoughts = []

    async def on_thought(msg):
        thoughts.append(msg)

    def build_fn(path):
        return _build_complaint(path)

    report = run_pae_refine_cycle(build_fn, out, on_thought_delta=on_thought)
    assert report.passed is True
    assert thoughts, "异步回调必须被 await 并收到至少一条思考增量"


def test_pae_cycle_isolates_callback_errors(tmp_path):
    out = tmp_path / "isolated.docx"

    def boom(msg):
        raise RuntimeError("callback failure")

    report = run_pae_refine_cycle(lambda p: _build_complaint(p), out, on_thought_delta=boom)
    assert report.passed is True


def test_pae_cycle_requires_positive_rounds(tmp_path):
    with pytest.raises(ValueError):
        run_pae_refine_cycle(lambda p: _build_complaint(p), tmp_path / "x.docx", max_rounds=0)


def test_refine_round_marker_isolated_per_output_and_legacy_compatible(tmp_path):
    """同目录两份输出各自落标记，互不覆盖；读取端兼容旧共享 `.refine_round`。"""
    out_a = tmp_path / "a.docx"
    out_b = tmp_path / "b.docx"

    def build_bad(path):
        return _build_complaint(path, leak="{{姓名}}")

    run_pae_refine_cycle(build_bad, out_a, max_rounds=2)
    run_pae_refine_cycle(build_bad, out_b, max_rounds=3)

    assert read_refine_round(out_a) == "2"
    assert read_refine_round(out_b) == "3"
    assert (tmp_path / ".refine_round_a").read_text(encoding="utf-8") == "2"
    assert (tmp_path / ".refine_round_b").read_text(encoding="utf-8") == "3"

    legacy_out = tmp_path / "legacy.docx"
    (tmp_path / ".refine_round").write_text("4", encoding="utf-8")
    assert read_refine_round(legacy_out) == "4"
