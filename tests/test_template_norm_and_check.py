""".dotx 副本规范化、宏拒绝、只读输出隔离、路径泄露正则与 template-check CLI 测试。"""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path

import pytest
from docx import Document

from docx_kit.docx_inspector import build_path_leak_regex, inspect_template_docx
from docx_kit.docx_script_kit import LegalDocxBuilder
from docx_kit.docx_template_norm import (
    TemplateValidationError,
    compute_bytes_sha256,
    normalize_template_copy,
)
from docx_kit.sandbox_cli import main as cli_main
from docx_kit.sandbox_postprocess import postprocess_docx


def _make_docx_bytes(title: str = "测试标题", footer: str = "") -> bytes:
    doc = Document()
    doc.add_paragraph(title)
    if footer:
        doc.sections[0].footer.paragraphs[0].text = footer
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _make_dotx_bytes() -> bytes:
    raw = _make_docx_bytes("模板标题")
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "[Content_Types].xml":
                data = data.replace(
                    b"wordprocessingml.document.main+xml",
                    b"wordprocessingml.template.main+xml",
                )
            zout.writestr(info, data)
    return out.getvalue()


def _make_macro_docx_bytes() -> bytes:
    raw = _make_docx_bytes("宏文档")
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            zout.writestr(info, zin.read(info.filename))
        zout.writestr("word/vbaProject.bin", b"fake-vba")
    return out.getvalue()


def test_dotx_normalized_copy_preserves_source(tmp_path: Path) -> None:
    dotx_path = tmp_path / "sample.dotx"
    raw = _make_dotx_bytes()
    dotx_path.write_bytes(raw)
    orig_hash = compute_bytes_sha256(raw)

    copy_path, was_norm, src_hash = normalize_template_copy(dotx_path, out_dir=tmp_path / "out")
    assert was_norm is True
    assert src_hash == orig_hash
    assert compute_bytes_sha256(dotx_path.read_bytes()) == orig_hash
    assert copy_path.exists()
    with zipfile.ZipFile(copy_path, "r") as zf:
        ct = zf.read("[Content_Types].xml")
        assert b"document.main+xml" in ct
        assert b"template.main+xml" not in ct

    builder = LegalDocxBuilder.from_sandbox("general", base_docx=dotx_path)
    out_docx = tmp_path / "rendered.docx"
    builder.add_markdown("新正文内容")
    builder.save(out_docx)
    assert out_docx.exists()


def test_macro_template_rejected() -> None:
    with pytest.raises(TemplateValidationError) as exc_info:
        normalize_template_copy(_make_macro_docx_bytes(), filename="evil.docx")
    assert exc_info.value.code == "TEMPLATE_MACRO_FORBIDDEN"

    res = inspect_template_docx(_make_macro_docx_bytes(), filename="evil.dotm")
    assert res.status == "blocked"
    assert res.error_code == "TEMPLATE_MACRO_FORBIDDEN"
    assert res.summary["template_passed"] is False


def test_template_check_degraded_without_render_layer(tmp_path: Path) -> None:
    dotx_path = tmp_path / "t.dotx"
    dotx_path.write_bytes(_make_dotx_bytes())
    res = inspect_template_docx(dotx_path, render_pdf=False, out_dir=tmp_path / "out")
    assert res.status == "ok"
    assert res.degraded is True
    assert res.executed_layers == ["structure", "font_static"]
    assert res.summary["was_dotx_normalized"] is True
    assert res.summary["static_passed"] is True
    assert res.summary["template_passed"] is False
    codes = {f.code for f in res.findings}
    assert "TITLE_STYLE_MISSING" in codes
    assert "PAGE_FIELD_MISSING" in codes


def test_postprocess_out_dir_leaves_input_untouched(tmp_path: Path) -> None:
    in_dir = tmp_path / "readonly_in"
    in_dir.mkdir()
    src = in_dir / "doc.docx"
    src.write_bytes(_make_docx_bytes("正文"))
    before = compute_bytes_sha256(src.read_bytes())

    out_dir = tmp_path / "out"
    res = postprocess_docx(src, render_pdf=False, out_dir=out_dir)
    assert compute_bytes_sha256(src.read_bytes()) == before
    assert Path(str(res["output_path"])).parent == out_dir
    assert list(in_dir.iterdir()) == [src]


def test_path_leak_regex_covers_desktop_and_inputs() -> None:
    pat = build_path_leak_regex(["/custom/secret"])
    assert pat.search("/home/user/work/.inputs/templates/abc.docx")
    assert pat.search("/Users/alice/Documents/case.docx")
    assert pat.search(r"C:\Users\bob\Desktop\file.docx")
    assert pat.search("/custom/secret/x.docx")


def test_cli_template_check_and_uncaught_envelope(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    dotx_path = tmp_path / "t.dotx"
    dotx_path.write_bytes(_make_dotx_bytes())
    rc = cli_main(["template-check", str(dotx_path), "--json", "--envelope", "--job-id", "j1", "--out-dir", str(tmp_path / "out")])
    assert rc == 0
    payload = json.loads(capsys.readouterr().out.strip())
    assert payload["job_id"] == "j1"
    assert payload["op"] == "template_check"
    assert payload["status"] == "ok"

    rc2 = cli_main(["inspect", str(tmp_path / "missing.docx"), "--envelope", "--job-id", "j2"])
    assert rc2 == 1
    payload2 = json.loads(capsys.readouterr().out.strip())
    assert payload2["error_code"] == "CLI_UNCAUGHT"
    assert payload2["status"] == "error"


def test_evaluate_docx_corrupt_returns_blocking_defect(tmp_path: Path) -> None:
    """#31: 损坏文件传 evaluate_docx 返回 blocking 质检结论，不抛未捕获异常。"""
    from docx_kit.docx_inspector import evaluate_docx

    bad = tmp_path / "not_a_docx.docx"
    bad.write_bytes(b"corrupt random bytes")
    rep = evaluate_docx(bad)
    assert rep.passed is False
    assert any(d.code == "DOCX_CORRUPT_OR_UNREADABLE" for d in rep.blocking)


def test_word_ops_strict_cross_case_validation() -> None:
    word_ops = pytest.importorskip("tilo_common.schema.word_ops")
    ResolvedWordJob = word_ops.ResolvedWordJob
    WordJobRequest = word_ops.WordJobRequest
    with pytest.raises(ValueError, match="跨案"):
        WordJobRequest(
            job_id="j1",
            op="template_check",
            case_id="case-a",
            inputs=[{"ref_kind": "cloud_file", "ref_id": "f-1", "case_id": "case-b", "display_name": "x.docx"}],
        )
    with pytest.raises(ValueError, match="跨案"):
        ResolvedWordJob(
            job_id="j1",
            op="render",
            case_id="case-a",
            template_ref={"ref_kind": "cloud_file", "ref_id": "f-2", "case_id": "case-b", "display_name": "t.docx"},
        )
    with pytest.raises(ValueError):
        ResolvedWordJob(job_id="j1", op="render", unknown_field="nope")  # type: ignore[call-arg]


def test_normalize_template_enforces_streaming_member_limit(monkeypatch: pytest.MonkeyPatch) -> None:
    """#3: normalize_template_bytes 复用 read_zip_member_bounded，不轻信 ZIP header file_size。"""
    from docx_kit import docx_template_norm

    raw = _make_dotx_bytes()
    monkeypatch.setattr(docx_template_norm, "MAX_SINGLE_XML_BYTES", 16)
    with pytest.raises(TemplateValidationError) as exc_info:
        docx_template_norm.normalize_template_bytes(raw, filename="big.dotx")
    assert exc_info.value.code == "XML_PART_TOO_LARGE"
