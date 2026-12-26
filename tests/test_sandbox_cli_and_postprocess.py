"""test_sandbox_cli_and_postprocess — 沙箱 CLI 与 LibreOffice 后处理（T03 Red）

覆盖 tasks.md T03：
  1. `tilo-export inspect --json [--render-pdf] [--stream]` / `postprocess` / `render` / `--version`；
  2. LibreOffice 不可用或超时时后处理降级，不阻断 `.docx` 交付；
  3. `[TILO_THOUGHT]` 流式行协议。
"""

import json
from pathlib import Path

from docx import Document

from docx_kit import __version__ as docx_kit_version
from docx_kit import sandbox_postprocess as postprocess
from docx_kit.sandbox_cli import build_parser, main


def _make_docx(path: Path) -> Path:
    doc = Document()
    doc.add_heading("民事起诉状", level=0)
    doc.add_paragraph("正文段落。")
    doc.save(path)
    return path


# ─── 1. CLI ─────────────────────────────────────────────────────────
def test_parser_declares_all_subcommands():
    parser = build_parser()
    actions = [a for a in parser._actions if a.dest == "command"]
    assert actions, "必须声明子命令"
    choice_map = actions[0].choices
    assert {"inspect", "postprocess", "render"}.issubset(set(choice_map))
    assert any(a.dest == "version" for a in parser._actions)


def test_cli_version(capsys):
    assert main(["--version"]) == 0
    out = capsys.readouterr().out
    # 版本号唯一事实来源为已安装发行包元数据，断言动态版本以免升版后失效
    assert docx_kit_version in out
    assert out.startswith("docx-kit ")


def test_cli_inspect_json(tmp_path, capsys):
    path = _make_docx(tmp_path / "doc.docx")
    code = main(["inspect", str(path), "--json"])
    assert code == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["passed"] is False  # 缺页码域 / 缺签署区
    assert payload["page_stats"]["render"] == "disabled"


def test_cli_inspect_stream_emits_thought_lines(tmp_path, capsys):
    path = _make_docx(tmp_path / "doc.docx")
    code = main(["inspect", str(path), "--json", "--stream"])
    assert code == 0
    out = capsys.readouterr().out
    assert "[TILO_THOUGHT]" in out


def test_cli_inspect_render_pdf_degrades_without_libreoffice(tmp_path, capsys, monkeypatch):
    monkeypatch.setenv("TILO_SOFFICE_BIN", "/nonexistent/soffice")
    path = _make_docx(tmp_path / "doc.docx")
    code = main(["inspect", str(path), "--json", "--render-pdf"])
    assert code == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["page_stats"]["render"] == "skipped"
    assert any(item["code"] == "PDF_RENDER_UNAVAILABLE" for item in payload["warnings"])


def test_cli_postprocess_degrades_gracefully(tmp_path, monkeypatch):
    monkeypatch.setenv("TILO_SOFFICE_BIN", "/nonexistent/soffice")
    path = _make_docx(tmp_path / "doc.docx")
    assert main(["postprocess", str(path)]) == 0


def test_cli_render_markdown(tmp_path):
    md = tmp_path / "input.md"
    md.write_text("# 民事起诉状\n\n正文段落。", encoding="utf-8")
    out = tmp_path / "render.docx"
    code = main(["render", str(md), "--out", str(out), "--genre", "complaint"])
    assert code == 0
    assert out.exists()


# ─── 2. postprocess 降级 ────────────────────────────────────────────
def test_refresh_fields_returns_false_without_soffice(tmp_path, monkeypatch):
    monkeypatch.setenv("TILO_SOFFICE_BIN", "/nonexistent/soffice")
    path = _make_docx(tmp_path / "doc.docx")
    assert postprocess.refresh_fields_via_libreoffice(path) is False


def test_count_pages_returns_none_without_soffice(tmp_path, monkeypatch):
    monkeypatch.setenv("TILO_SOFFICE_BIN", "/nonexistent/soffice")
    path = _make_docx(tmp_path / "doc.docx")
    assert postprocess.count_pages(path) is None


def test_export_pdf_returns_none_without_soffice(tmp_path, monkeypatch):
    monkeypatch.setenv("TILO_SOFFICE_BIN", "/nonexistent/soffice")
    path = _make_docx(tmp_path / "doc.docx")
    assert postprocess.export_pdf(path) is None


def test_postprocess_marks_update_fields_when_refresh_fails(tmp_path, monkeypatch):
    monkeypatch.setenv("TILO_SOFFICE_BIN", "/nonexistent/soffice")
    path = _make_docx(tmp_path / "doc.docx")
    result = postprocess.postprocess_docx(path, render_pdf=True)
    assert result["refreshed"] is False
    assert result["pdf_path"] is None
    doc = Document(str(path))
    assert doc.settings.element.find(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}updateFields"
    ) is not None


def test_cli_render_and_postprocess_envelope(tmp_path, monkeypatch, capsys):
    """B11: render 与 postprocess 支持 --envelope / --job-id / --executor 并输出合法 WordJobResult。"""
    import json
    from docx_kit import sandbox_cli

    monkeypatch.setenv("TILO_SOFFICE_BIN", "/nonexistent/soffice")
    md = tmp_path / "draft.md"
    md.write_text("# 民事起诉状\n\n测试正文\n", encoding="utf-8")
    out_docx = tmp_path / "out.docx"
    rc = sandbox_cli.main([
        "render", str(md), "--out", str(out_docx),
        "--envelope", "--job-id", "ren-1", "--executor", "local_client",
    ])
    assert rc == 0
    ren_env = json.loads(capsys.readouterr().out.strip())
    assert ren_env["job_id"] == "ren-1"
    assert ren_env["op"] == "render"
    assert ren_env["status"] == "ok"
    assert ren_env["executor"] == "local_client"
    assert ren_env["artifacts"][0]["role"] == "rendered_docx"
    assert ren_env["artifacts"][0]["filename"] == "out.docx"

    post_out = tmp_path / "post_out"
    rc2 = sandbox_cli.main([
        "postprocess", str(out_docx), "--out-dir", str(post_out),
        "--envelope", "--job-id", "post-1", "--executor", "local_client",
    ])
    assert rc2 == 0
    post_env = json.loads(capsys.readouterr().out.strip())
    assert post_env["job_id"] == "post-1"
    assert post_env["op"] == "postprocess"
    assert post_env["status"] == "ok"
    assert post_env["artifacts"][0]["role"] == "postprocessed_docx"


def test_postprocess_readonly_input_does_not_fail_update_fields(tmp_path, monkeypatch):
    """I04：暂存输入 0o400 时，postprocess 工作副本不得继承只读权限导致 updateFields 回写 EPERM。"""
    import os
    import stat

    monkeypatch.setenv("TILO_SOFFICE_BIN", "/nonexistent/soffice")
    src = _make_docx(tmp_path / "ro_src.docx")
    os.chmod(src, 0o400)
    out_dir = tmp_path / "out"
    try:
        result = postprocess.postprocess_docx(src, render_pdf=False, out_dir=out_dir)
        assert "update_fields_error" not in result
        work_path = Path(str(result["output_path"]))
        assert stat.S_IMODE(work_path.stat().st_mode) & stat.S_IWUSR
        doc = Document(str(work_path))
        assert doc.settings.element.find(
            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}updateFields"
        ) is not None
    finally:
        os.chmod(src, 0o644)


def test_cli_replace_binds_case_id_and_operator_user_id_in_plan_token(tmp_path, capsys):
    """B22: sandbox_cli replace 透传 --case-id / --operator-user-id，跨案/跨用户重放 plan_token 必被拦截。"""
    import json
    from docx_kit import sandbox_cli

    src = tmp_path / "contract.docx"
    doc = Document()
    doc.add_paragraph("甲方：旧主体名称")
    doc.save(str(src))
    rules_json = json.dumps(
        [{"rule_id": "r1", "find": "旧主体名称", "replace": "新主体名称"}],
        ensure_ascii=False,
    )
    out_dir = tmp_path / "out"

    rc_dry = sandbox_cli.main([
        "replace", str(src),
        "--rules", rules_json,
        "--envelope",
        "--job-id", "rep-b22",
        "--case-id", "case-A",
        "--operator-user-id", "user-1",
    ])
    assert rc_dry == 0
    dry_env = json.loads(capsys.readouterr().out.strip())
    plan_token = dry_env["plan_token"]
    assert plan_token

    # 跨案重放被拦截
    rc_cross_case = sandbox_cli.main([
        "replace", str(src),
        "--rules", rules_json,
        "--apply",
        "--plan-token", plan_token,
        "--out-dir", str(out_dir),
        "--envelope",
        "--job-id", "rep-b22",
        "--case-id", "case-B",
        "--operator-user-id", "user-1",
    ])
    assert rc_cross_case == 2
    cross_case_env = json.loads(capsys.readouterr().out.strip())
    assert cross_case_env["error_code"] == "PLAN_TOKEN_MISMATCH"

    # 跨操作人重放被拦截
    rc_cross_user = sandbox_cli.main([
        "replace", str(src),
        "--rules", rules_json,
        "--apply",
        "--plan-token", plan_token,
        "--out-dir", str(out_dir),
        "--envelope",
        "--job-id", "rep-b22",
        "--case-id", "case-A",
        "--operator-user-id", "user-2",
    ])
    assert rc_cross_user == 2
    cross_user_env = json.loads(capsys.readouterr().out.strip())
    assert cross_user_env["error_code"] == "PLAN_TOKEN_MISMATCH"

    # 同案同操作人放行落盘
    rc_ok = sandbox_cli.main([
        "replace", str(src),
        "--rules", rules_json,
        "--apply",
        "--plan-token", plan_token,
        "--out-dir", str(out_dir),
        "--envelope",
        "--job-id", "rep-b22",
        "--case-id", "case-A",
        "--operator-user-id", "user-1",
    ])
    assert rc_ok == 0
    ok_env = json.loads(capsys.readouterr().out.strip())
    assert ok_env["status"] == "ok"
    assert len(ok_env["artifacts"]) == 1
