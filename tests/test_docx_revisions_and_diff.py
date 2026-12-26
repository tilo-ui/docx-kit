"""Word 原生修订与批注解析、定稿副本及双文档 Diff 单测。"""

from __future__ import annotations

import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import nsdecls

from docx_kit.docx_diff import diff_docx
from docx_kit.docx_revisions import inspect_revisions, resolve_revisions
from docx_kit.docx_template_norm import compute_file_sha256


def _write_custom_doc(
    path: Path, body_inner: str, extra_files: dict[str, str] | None = None
) -> None:
    doc = Document()
    doc.add_paragraph("占位")
    doc.save(str(path))
    tmp = path.with_suffix(".tmp")
    with (
        zipfile.ZipFile(path, "r") as zin,
        zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in zin.infolist():
            if info.filename == "word/document.xml":
                xml = (
                    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    f"<w:document {nsdecls('w')}><w:body>{body_inner}<w:sectPr/></w:body></w:document>"
                )
                zout.writestr(info, xml.encode("utf-8"))
            else:
                zout.writestr(info, zin.read(info.filename))
        for name, content in (extra_files or {}).items():
            zout.writestr(name, content.encode("utf-8"))
    tmp.replace(path)


def test_inspect_and_resolve_revisions_by_strategy(tmp_path: Path) -> None:
    src = tmp_path / "rev.docx"
    body = (
        "<w:p><w:r><w:t>金额：</w:t></w:r>"
        '<w:del w:id="1" w:author="张律师" w:date="2026-12-01T10:00:00Z"><w:r><w:delText>50万</w:delText></w:r></w:del>'
        '<w:ins w:id="2" w:author="张律师" w:date="2026-12-01T10:01:00Z"><w:r><w:t>80万</w:t></w:r></w:ins>'
        "</w:p>"
    )
    comments = (
        f'<?xml version="1.0" encoding="UTF-8"?><w:comments {nsdecls("w")}>'
        '<w:comment w:id="10" w:author="李律师"><w:p><w:r><w:t>请确认依据</w:t></w:r></w:p></w:comment>'
        "</w:comments>"
    )
    _write_custom_doc(src, body, {"word/comments.xml": comments})
    orig_sha = compute_file_sha256(src)

    ins = inspect_revisions(src)
    assert ins.status == "ok"
    assert ins.summary["revision_count"] == 2
    assert ins.summary["comment_count"] == 1
    assert ins.summary["by_author"]["张律师"] == 2

    accepted = resolve_revisions(src, tmp_path / "acc", strategy="accept_all")
    assert accepted.status == "ok"
    assert compute_file_sha256(src) == orig_sha
    acc_doc = Document(str(tmp_path / "acc" / accepted.artifacts[0].filename))
    assert "80万" in acc_doc.paragraphs[0].text
    assert "50万" not in acc_doc.paragraphs[0].text

    rejected = resolve_revisions(src, tmp_path / "rej", strategy="reject_all")
    assert rejected.status == "ok"
    rej_doc = Document(str(tmp_path / "rej" / rejected.artifacts[0].filename))
    assert "50万" in rej_doc.paragraphs[0].text
    assert "80万" not in rej_doc.paragraphs[0].text


def test_unknown_revision_element_blocked(tmp_path: Path) -> None:
    src = tmp_path / "unknown_rev.docx"
    body = '<w:p><w:fooBarChange w:id="99" w:author="X"/></w:p>'
    _write_custom_doc(src, body)

    ins = inspect_revisions(src)
    assert ins.status == "blocked"
    assert ins.error_code == "REVISION_KIND_UNSUPPORTED"

    res = resolve_revisions(src, tmp_path / "out", strategy="accept_all")
    assert res.status == "blocked"
    assert res.artifacts == []


def test_diff_docx_paragraphs_tables_and_degraded(tmp_path: Path) -> None:
    left = tmp_path / "left.docx"
    right = tmp_path / "right.docx"
    d1 = Document()
    d1.add_paragraph("第一段相同")
    d1.add_paragraph("旧条款内容")
    t1 = d1.add_table(rows=1, cols=2)
    t1.cell(0, 0).text = "甲"
    t1.cell(0, 1).text = "100"
    d1.save(str(left))

    d2 = Document()
    d2.add_paragraph("第一段相同")
    d2.add_paragraph("新条款内容")
    t2 = d2.add_table(rows=1, cols=2)
    t2.cell(0, 0).text = "甲"
    t2.cell(0, 1).text = "200"
    d2.sections[0].header.paragraphs[0].text = "新页眉"
    d2.save(str(right))

    res = diff_docx(
        left, right, tmp_path / "diff_out", render_pdf=False, executor="local_client"
    )
    assert res.status == "ok"
    assert res.degraded is True
    assert res.summary["paragraph_change_count"] == 1
    assert res.summary["table_change_count"] == 1
    assert res.summary["section_change_count"] == 1
    assert len(res.artifacts) == 2


def test_by_author_reject_and_format_revision_restore(tmp_path: Path) -> None:
    """#7: by_author + action=reject 不误删其他作者修订/范围标记，且 reject_all 还原 rPrChange 旧格式。"""
    src = tmp_path / "fmt_rev.docx"
    body = (
        "<w:p>"
        '<w:moveFromRangeStart w:id="2" w:name="mv"/>'
        '<w:ins w:id="1" w:author="甲"><w:r><w:t>甲新增</w:t></w:r></w:ins>'
        '<w:ins w:id="2" w:author="乙"><w:r><w:t>乙保留</w:t></w:r></w:ins>'
        '<w:moveFromRangeEnd w:id="2"/>'
        '<w:r><w:rPr><w:b/><w:rPrChange w:id="3" w:author="甲"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>样式文本</w:t></w:r>'
        "</w:p>"
    )
    _write_custom_doc(src, body)

    partial = resolve_revisions(
        src, tmp_path / "part", strategy="by_author", action="reject", authors=["甲"]
    )
    assert partial.status == "ok"
    with zipfile.ZipFile(tmp_path / "part" / partial.artifacts[0].filename, "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8")
    assert "甲新增" not in doc_xml
    assert "乙保留" in doc_xml
    assert "moveFromRangeStart" in doc_xml
    assert "<w:i/>" in doc_xml
    assert "<w:b/>" not in doc_xml


def test_cli_revisions_mode_and_action_flags(tmp_path: Path, capsys) -> None:
    """#1: CLI revisions 位置参数 mode 与 --action 不再冲突（默认 accept，前置 --action reject 生效）。"""
    import json
    from docx_kit.sandbox_cli import main as cli_main

    src = tmp_path / "cli_rev.docx"
    body = (
        "<w:p>"
        '<w:ins w:id="1" w:author="甲"><w:r><w:t>甲新增</w:t></w:r></w:ins>'
        '<w:ins w:id="2" w:author="乙"><w:r><w:t>乙保留</w:t></w:r></w:ins>'
        "</w:p>"
    )
    _write_custom_doc(src, body)

    rc_acc = cli_main([
        "revisions",
        "resolve",
        str(src),
        "--out-dir",
        str(tmp_path / "acc_cli"),
        "--strategy",
        "by_author",
        "--authors",
        "甲",
        "--job-id",
        "cli-acc",
    ])
    assert rc_acc == 0
    acc_payload = json.loads(capsys.readouterr().out.strip())
    assert acc_payload["summary"]["action"] == "accept"
    acc_doc = Document(
        str(tmp_path / "acc_cli" / acc_payload["artifacts"][0]["filename"])
    )
    assert "甲新增" in acc_doc.paragraphs[0].text

    rc_rej = cli_main([
        "revisions",
        "--action",
        "reject",
        "resolve",
        str(src),
        "--out-dir",
        str(tmp_path / "rej_cli"),
        "--strategy",
        "by_author",
        "--authors",
        "甲",
        "--job-id",
        "cli-rej",
    ])
    assert rc_rej == 0
    rej_payload = json.loads(capsys.readouterr().out.strip())
    assert rej_payload["summary"]["action"] == "reject"
    # python-docx paragraph.text 不读取未定稿 w:ins 内文本，直接核验 XML
    with zipfile.ZipFile(
        tmp_path / "rej_cli" / rej_payload["artifacts"][0]["filename"], "r"
    ) as zf:
        rej_xml = zf.read("word/document.xml").decode("utf-8")
    assert "甲新增" not in rej_xml
    assert "乙保留" in rej_xml


def test_corrupt_xml_part_and_cell_revisions(tmp_path: Path) -> None:
    """#9/#10: 损坏 XML 部件阻断不静默跳过；delInstrText 还原为 instrText；reject cellIns 删除所属单元格。"""
    src_bad = tmp_path / "corrupt_footer.docx"
    _write_custom_doc(
        src_bad,
        "<w:p><w:r><w:t>ok</w:t></w:r></w:p>",
        {"word/footer99.xml": "<w:ftr><broken"},
    )
    ins_bad = inspect_revisions(src_bad)
    assert ins_bad.status == "blocked"
    assert ins_bad.error_code == "CORE_XML_SYNTAX_ERROR"

    src_cell = tmp_path / "cell_rev.docx"
    body = (
        "<w:tbl><w:tr>"
        '<w:tc><w:tcPr><w:cellIns w:id="1" w:author="甲"/></w:tcPr><w:p><w:r><w:t>新单元格</w:t></w:r></w:p></w:tc>'
        "<w:tc><w:p><w:r><w:t>旧单元格</w:t></w:r></w:p></w:tc>"
        "</w:tr></w:tbl>"
        '<w:p><w:del w:id="2" w:author="甲"><w:r><w:delInstrText> PAGE </w:delInstrText></w:r></w:del></w:p>'
    )
    _write_custom_doc(src_cell, body)
    rej = resolve_revisions(src_cell, tmp_path / "cell_rej", strategy="reject_all")
    assert rej.status == "ok"
    with zipfile.ZipFile(tmp_path / "cell_rej" / rej.artifacts[0].filename, "r") as zf:
        xml = zf.read("word/document.xml").decode("utf-8")
    assert "新单元格" not in xml
    assert "旧单元格" in xml
    assert "delInstrText" not in xml
    assert "instrText" in xml


def test_table_row_property_revisions_and_diff_page_count_only(
    tmp_path: Path, monkeypatch
) -> None:
    """#3/#24: trPr/del accept 删除整行、trPr/ins reject 删除整行；diff 仅 count_pages 时保持 degraded=True 且不含 render 层。"""
    src_row = tmp_path / "row_rev.docx"
    body = (
        "<w:tbl>"
        '<w:tr><w:trPr><w:del w:id="10" w:author="甲"/></w:trPr>'
        "<w:tc><w:p><w:r><w:t>拟删除行</w:t></w:r></w:p></w:tc></w:tr>"
        '<w:tr><w:trPr><w:ins w:id="11" w:author="乙"/></w:trPr>'
        "<w:tc><w:p><w:r><w:t>拟新增行</w:t></w:r></w:p></w:tc></w:tr>"
        "<w:tr><w:tc><w:p><w:r><w:t>正常保留行</w:t></w:r></w:p></w:tc></w:tr>"
        "</w:tbl>"
    )
    _write_custom_doc(src_row, body)

    acc = resolve_revisions(src_row, tmp_path / "row_acc", strategy="accept_all")
    assert acc.status == "ok"
    with zipfile.ZipFile(tmp_path / "row_acc" / acc.artifacts[0].filename, "r") as zf:
        acc_xml = zf.read("word/document.xml").decode("utf-8")
    assert "拟删除行" not in acc_xml
    assert "拟新增行" in acc_xml
    assert "正常保留行" in acc_xml

    rej = resolve_revisions(src_row, tmp_path / "row_rej", strategy="reject_all")
    assert rej.status == "ok"
    with zipfile.ZipFile(tmp_path / "row_rej" / rej.artifacts[0].filename, "r") as zf:
        rej_xml = zf.read("word/document.xml").decode("utf-8")
    assert "拟删除行" in rej_xml
    assert "拟新增行" not in rej_xml
    assert "正常保留行" in rej_xml

    # #24: diff 在 count_pages 成功返回时仍保持 degraded=True 且 executed_layers 不含 render
    left = tmp_path / "left_diff.docx"
    right = tmp_path / "right_diff.docx"
    _write_custom_doc(left, "<w:p><w:r><w:t>第一段</w:t></w:r></w:p>")
    _write_custom_doc(right, "<w:p><w:r><w:t>第二段</w:t></w:r></w:p>")
    monkeypatch.setattr(
        "docx_kit.sandbox_postprocess.count_pages", lambda _p, out_dir=None: 2
    )
    diff_res = diff_docx(
        left, right, tmp_path / "diff_out", render_pdf=True, executor="cloud_sandbox"
    )
    assert diff_res.status == "ok"
    assert diff_res.degraded is True
    assert "render" not in diff_res.executed_layers
    assert any(f.code == "PAGE_COUNT_ONLY" for f in diff_res.findings)


def test_paragraph_mark_deletion_accept_blocked_reject_ok(tmp_path: Path) -> None:
    """段落标记删除 accept 未实现跨段合并前 Fail-Closed 交人工定稿；reject 仅删标记保留两段。"""
    from docx import Document

    src = tmp_path / "pmark.docx"
    body = (
        '<w:p><w:pPr><w:rPr><w:del w:id="2" w:author="甲" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>'
        "<w:r><w:t>第一段</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>第二段</w:t></w:r></w:p>"
    )
    _write_custom_doc(src, body)

    acc_dir = tmp_path / "pm_acc"
    acc = resolve_revisions(src, acc_dir, strategy="accept_all")
    assert acc.status == "blocked"
    assert acc.error_code == "REVISION_KIND_UNSUPPORTED"
    assert acc.artifacts == []
    assert not acc_dir.exists() or list(acc_dir.glob("*.docx")) == []

    rej_dir = tmp_path / "pm_rej"
    rej = resolve_revisions(src, rej_dir, strategy="reject_all")
    assert rej.status == "ok"
    assert rej.artifacts
    out_doc = Document(str(rej_dir / rej.artifacts[0].filename))
    assert [p.text for p in out_doc.paragraphs] == ["第一段", "第二段"]


def test_paragraph_mark_insertion_reject_blocked_accept_ok(tmp_path: Path) -> None:
    """段落标记插入 reject 需与下一段合并，未实现前 Fail-Closed；accept 仅删插入标记保留两段。"""
    from docx import Document

    src = tmp_path / "pmark_ins.docx"
    body = (
        '<w:p><w:pPr><w:rPr><w:ins w:id="3" w:author="乙" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>'
        "<w:r><w:t>第一段</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>第二段</w:t></w:r></w:p>"
    )
    _write_custom_doc(src, body)

    rej_dir = tmp_path / "pmi_rej"
    rej = resolve_revisions(src, rej_dir, strategy="reject_all")
    assert rej.status == "blocked"
    assert rej.error_code == "REVISION_KIND_UNSUPPORTED"
    assert rej.artifacts == []
    assert not rej_dir.exists() or list(rej_dir.glob("*.docx")) == []

    acc_dir = tmp_path / "pmi_acc"
    acc = resolve_revisions(src, acc_dir, strategy="accept_all")
    assert acc.status == "ok"
    out_doc = Document(str(acc_dir / acc.artifacts[0].filename))
    assert [p.text for p in out_doc.paragraphs] == ["第一段", "第二段"]
