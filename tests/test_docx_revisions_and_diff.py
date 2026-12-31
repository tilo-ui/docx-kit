"""Word 原生修订与批注解析、定稿副本及双文档 Diff 单测。"""

from __future__ import annotations

import json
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


def test_adjacent_row_and_cell_revisions_no_skip_and_empty_table_pruned(
    tmp_path: Path,
) -> None:
    """阻断1回归：相邻 trPr/w:ins 与相邻 cellIns 全量拒绝后零残留，全行被删时移除空表。"""
    src_rows = tmp_path / "adj_rows.docx"
    body = (
        "<w:tbl>"
        '<w:tr><w:trPr><w:ins w:id="1" w:author="A"/></w:trPr><w:tc><w:p><w:r><w:t>r0</w:t></w:r></w:p></w:tc></w:tr>'
        '<w:tr><w:trPr><w:ins w:id="2" w:author="A"/></w:trPr><w:tc><w:p><w:r><w:t>r1</w:t></w:r></w:p></w:tc></w:tr>'
        "</w:tbl>"
        "<w:p><w:r><w:t>keep</w:t></w:r></w:p>"
    )
    _write_custom_doc(src_rows, body)
    res_rows = resolve_revisions(src_rows, tmp_path / "rows_out", strategy="reject_all")
    assert res_rows.status == "ok"
    out_rows = tmp_path / "rows_out" / res_rows.artifacts[0].filename
    after_rows = inspect_revisions(out_rows)
    assert after_rows.summary["revision_count"] == 0
    with zipfile.ZipFile(out_rows, "r") as zf:
        xml = zf.read("word/document.xml").decode("utf-8")
    assert "<w:tbl>" not in xml
    assert "keep" in xml

    src_cells = tmp_path / "adj_cells.docx"
    cell_body = (
        "<w:tbl><w:tr>"
        '<w:tc><w:tcPr><w:cellIns w:id="1" w:author="A"/></w:tcPr><w:p><w:r><w:t>c0</w:t></w:r></w:p></w:tc>'
        '<w:tc><w:tcPr><w:cellIns w:id="2" w:author="A"/></w:tcPr><w:p><w:r><w:t>c1</w:t></w:r></w:p></w:tc>'
        "<w:tc><w:p><w:r><w:t>c2</w:t></w:r></w:p></w:tc>"
        "</w:tr></w:tbl>"
    )
    _write_custom_doc(src_cells, cell_body)
    res_cells = resolve_revisions(src_cells, tmp_path / "cells_out", strategy="reject_all")
    assert res_cells.status == "ok"
    out_cells = tmp_path / "cells_out" / res_cells.artifacts[0].filename
    after_cells = inspect_revisions(out_cells)
    assert after_cells.summary["revision_count"] == 0


def test_corrupt_comments_extended_and_extended_ns_unknown_revision(
    tmp_path: Path,
) -> None:
    """重要5回归：commentsExtended.xml 损坏阻断；w15 扩展命名空间修订元素 Fail-Closed。"""
    src_ext = tmp_path / "bad_comments_ext.docx"
    comments = (
        f'<?xml version="1.0" encoding="UTF-8"?><w:comments {nsdecls("w")}>'
        '<w:comment w:id="1" w:author="A"><w:p><w:r><w:t>hi</w:t></w:r></w:p></w:comment>'
        "</w:comments>"
    )
    _write_custom_doc(
        src_ext,
        "<w:p><w:r><w:t>正文</w:t></w:r></w:p>",
        {
            "word/comments.xml": comments,
            "word/commentsExtended.xml": "<w15:commentsEx><broken",
        },
    )
    ins_ext = inspect_revisions(src_ext)
    assert ins_ext.status == "blocked"
    assert ins_ext.error_code == "CORE_XML_SYNTAX_ERROR"

    src_w15 = tmp_path / "w15_unknown.docx"
    body_w15 = (
        '<w:p xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">'
        '<w15:customChange w:id="5"/></w:p>'
    )
    _write_custom_doc(src_w15, body_w15)
    ins_w15 = inspect_revisions(src_w15)
    assert ins_w15.status == "blocked"
    assert ins_w15.error_code == "REVISION_KIND_UNSUPPORTED"


def test_diff_detects_revisions_nested_table_ref_kinds_and_perf(
    tmp_path: Path,
) -> None:
    """阻断2/重要7/8/9回归：感知 w:ins/w:delText、嵌套表格、单元格差异、ref_kind 与 20k 段性能。"""
    import time

    left = tmp_path / "l_rev.docx"
    right = tmp_path / "r_rev.docx"
    _write_custom_doc(
        left,
        "<w:p><w:r><w:t>合同金额为100万元。</w:t></w:r></w:p>"
        "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>100</w:t></w:r></w:p>"
        "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>子项A</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
        "</w:tc></w:tr></w:tbl>",
    )
    _write_custom_doc(
        right,
        "<w:p><w:r><w:t>合同金额为100万元。</w:t></w:r>"
        '<w:ins w:id="1" w:author="B"><w:r><w:t>（含税）</w:t></w:r></w:ins></w:p>'
        "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>200</w:t></w:r></w:p>"
        "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>子项B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
        "</w:tc></w:tr></w:tbl>",
    )
    res = diff_docx(
        left,
        right,
        tmp_path / "d_out",
        input_ref_kinds=["cloud_file", "local_cas"],
    )
    assert res.status == "ok"
    assert res.summary["is_identical"] is False
    assert res.summary["paragraph_change_count"] == 1
    assert res.summary["right_has_revisions"] is True
    assert res.summary["table_change_count"] == 2
    assert any(f.code == "UNRESOLVED_REVISIONS_PRESENT" for f in res.findings)
    assert [d.ref_kind for d in res.source_digests] == ["cloud_file", "local_cas"]

    # 右侧 ZIP 损坏时应保留 input_0 哈希
    bad_right = tmp_path / "bad_r.docx"
    bad_right.write_bytes(b"not-a-zip")
    bad_res = diff_docx(left, bad_right, tmp_path / "bad_out")
    assert bad_res.status == "blocked"
    assert "input_0" in bad_res.source_hashes
    assert "input_1" in bad_res.source_hashes

    # 20,000 段性能验证（< 2s）
    big_l = tmp_path / "big_l.docx"
    big_r = tmp_path / "big_r.docx"
    l_xml = "".join(f"<w:p><w:r><w:t>第{i}条 通用条款内容</w:t></w:r></w:p>" for i in range(20000))
    r_xml = "".join(
        f"<w:p><w:r><w:t>第{i}条 {'变更后条款内容' if i in (500, 15000) else '通用条款内容'}</w:t></w:r></w:p>"
        for i in range(20000)
    )
    _write_custom_doc(big_l, l_xml)
    _write_custom_doc(big_r, r_xml)
    t0 = time.perf_counter()
    big_res = diff_docx(big_l, big_r, tmp_path / "big_out")
    elapsed = time.perf_counter() - t0
    assert big_res.status == "ok"
    assert big_res.summary["paragraph_change_count"] == 2
    assert elapsed < 2.0, f"20,000 段 diff 耗时过长: {elapsed:.2f}s"


def test_p0_magic_format_semantic_changes_risk_and_gridspan(tmp_path: Path) -> None:
    """P0回归：魔数加密/伪Word探测、邻接修订语义归并、法律风险分层与gridSpan逻辑列展开。"""
    from docx_kit._word_ops_common import detect_word_format

    enc = tmp_path / "enc.docx"
    enc.write_bytes(
        b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
        + b"\x00" * 16
        + b"E\x00n\x00c\x00r\x00y\x00p\x00t\x00e\x00d\x00P\x00a\x00c\x00k\x00a\x00g\x00e"
    )
    assert detect_word_format(enc) == "encrypted_ole2"
    enc_res = inspect_revisions(enc)
    assert enc_res.status == "blocked"
    assert enc_res.error_code == "WORD_FILE_ENCRYPTED"

    pseudo = tmp_path / "fake.docx"
    pseudo.write_bytes(b"<html><body>not real docx</body></html>")
    assert detect_word_format(pseudo) == "pseudo_text_doc"
    pseudo_res = inspect_revisions(pseudo)
    assert pseudo_res.status == "blocked"
    assert pseudo_res.error_code == "PSEUDO_WORD_FORMAT"

    # 同段紧邻 del+ins 归并为单条 replace，且违约金数值变动分级为 high
    sem_doc = tmp_path / "sem.docx"
    _write_custom_doc(
        sem_doc,
        "<w:p><w:r><w:t>违约金为</w:t></w:r>"
        '<w:del w:id="1" w:author="张律师"><w:r><w:delText>5%</w:delText></w:r></w:del>'
        '<w:ins w:id="2" w:author="张律师"><w:r><w:t>20%</w:t></w:r></w:ins>'
        "</w:p>",
    )
    sem_res = inspect_revisions(sem_doc)
    assert sem_res.status == "ok"
    assert sem_res.summary["semantic_change_count"] == 1
    chg = sem_res.summary["semantic_changes"][0]
    assert chg["change_type"] == "replace"
    assert chg["before_text"] == "5%"
    assert chg["after_text"] == "20%"
    assert chg["risk_level"] == "high"
    assert sem_res.summary["risk_counts"]["high"] == 1

    # gridSpan 展开对齐：右侧行尾列值相同，不应因前两列合并误报 C2/C3 错位
    t_left = tmp_path / "t_left.docx"
    t_right = tmp_path / "t_right.docx"
    row_merged = (
        "<w:tbl><w:tr>"
        '<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>合并标题</w:t></w:r></w:p></w:tc>'
        "<w:tc><w:p><w:r><w:t>末列100</w:t></w:r></w:p></w:tc>"
        "</w:tr></w:tbl>"
    )
    row_merged_changed = row_merged.replace("末列100", "末列200")
    _write_custom_doc(t_left, row_merged)
    _write_custom_doc(t_right, row_merged_changed)
    tres = diff_docx(t_left, t_right, tmp_path / "t_out")
    assert tres.status == "ok"
    assert tres.summary["table_change_count"] == 1
    assert tres.summary["risk_counts"] is not None
    import json

    report = json.loads((tmp_path / "t_out" / "diff_report.json").read_text(encoding="utf-8"))
    cell_diffs = report["table_changes"][0]["cell_diffs"]
    assert len(cell_diffs) == 1
    assert cell_diffs[0]["col"] == 3


def test_p1_append_native_comments_preserves_original(tmp_path: Path) -> None:
    """P1回归：原生批注写回独立副本，原件 SHA 不变，副本可被 inspect_revisions 读回。"""
    from docx_kit.docx_comments import append_native_comments

    src = tmp_path / "plain.docx"
    _write_custom_doc(
        src,
        "<w:p><w:r><w:t>第一条 甲方应于签约后支付首付款。</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>第二条 违约金按日万分之五计算。</w:t></w:r></w:p>",
    )
    orig_sha = compute_file_sha256(src)
    res = append_native_comments(
        src,
        tmp_path / "c_out",
        [
            {"target_text": "违约金", "author": "AI审查", "text": "建议明确违约金上限"},
            {"paragraph_index": 0, "text": "请补充付款期限"},
        ],
    )
    assert res.status == "ok"
    assert compute_file_sha256(src) == orig_sha
    assert res.summary["appended_count"] == 2
    out_docx = tmp_path / "c_out" / res.artifacts[0].filename
    check = inspect_revisions(out_docx)
    assert check.status == "ok"
    assert check.summary["comment_count"] == 2
    texts = {c["text"] for c in check.summary["comments"]}
    assert "建议明确违约金上限" in texts
    assert "请补充付款期限" in texts


def test_revisions_by_id_cell_del_unsupported_reject_and_truncation(
    tmp_path: Path,
) -> None:
    """深水区回归：by_revision_id 精准处理、cellDel、numberingChange/cellMerge、截断标志、线程与坐标。"""
    src = tmp_path / "deep.docx"
    body = (
        '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>第一章 费用条款</w:t></w:r></w:p>'
        '<w:p><w:ins w:id="1" w:author="甲"><w:r><w:t>保留A</w:t></w:r></w:ins>'
        '<w:ins w:id="2" w:author="乙"><w:r><w:t>剔除B</w:t></w:r></w:ins></w:p>'
        "<w:tbl><w:tr>"
        '<w:tc><w:tcPr><w:cellDel w:id="3" w:author="甲"/></w:tcPr><w:p><w:r><w:t>拟删单元格</w:t></w:r></w:p></w:tc>'
        "<w:tc><w:p><w:r><w:t>常驻单元格</w:t></w:r></w:p></w:tc>"
        "</w:tr></w:tbl>"
        "<w:p><w:r><w:rPr><w:b/>"
        '<w:rPrChange w:id="4" w:author="甲"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr>'
        "<w:t>字1</w:t></w:r>"
        "<w:r><w:rPr><w:u w:val=\"single\"/>"
        '<w:rPrChange w:id="5" w:author="甲"><w:rPr><w:strike/></w:rPr></w:rPrChange></w:rPr>'
        "<w:t>字2</w:t></w:r></w:p>"
    )
    comments = (
        f'<?xml version="1.0" encoding="UTF-8"?><w:comments {nsdecls("w")} xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">'
        '<w:comment w:id="1" w:author="甲"><w:p w15:paraId="P1"><w:r><w:t>主批注</w:t></w:r></w:p></w:comment>'
        '<w:comment w:id="2" w:author="乙"><w:p w15:paraId="P2"><w:r><w:t>回复批注</w:t></w:r></w:p></w:comment>'
        "</w:comments>"
    )
    comments_ext = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">'
        '<w15:commentEx w15:paraId="P2" w15:paraIdParent="P1"/>'
        "</w15:commentsEx>"
    )
    _write_custom_doc(
        src,
        body,
        {"word/comments.xml": comments, "word/commentsExtended.xml": comments_ext},
    )
    with zipfile.ZipFile(src, "r") as zf:
        orig_styles = zf.read("word/styles.xml") if "word/styles.xml" in zf.namelist() else None

    ins = inspect_revisions(src)
    assert ins.status == "ok"
    tbl_rev = next(r for r in ins.summary["revisions"] if r["revision_id"] == "3")
    assert "tbl[1]r[1]c[1]" in tbl_rev["location"]
    assert tbl_rev.get("section_title") == "第一章 费用条款"
    reply = next(c for c in ins.summary["comments"] if c["comment_id"] == "2")
    assert reply["parent_para_id"] == "P1"

    # 仅按 revision_id=2 拒绝：保留 id=1 与其他修订
    by_id = resolve_revisions(
        src, tmp_path / "by_id", strategy="by_revision_id", action="reject", revision_ids=["2"]
    )
    assert by_id.status == "ok"
    with zipfile.ZipFile(tmp_path / "by_id" / by_id.artifacts[0].filename, "r") as zf:
        xml = zf.read("word/document.xml").decode("utf-8")
        if orig_styles is not None:
            assert zf.read("word/styles.xml") == orig_styles
    assert "剔除B" not in xml
    assert "保留A" in xml
    assert "拟删单元格" in xml

    # accept_all: cellDel 整格被移除，且两个 rPrChange 全部清理
    acc = resolve_revisions(src, tmp_path / "acc_deep", strategy="accept_all")
    assert acc.status == "ok"
    with zipfile.ZipFile(tmp_path / "acc_deep" / acc.artifacts[0].filename, "r") as zf:
        acc_xml = zf.read("word/document.xml").decode("utf-8")
    assert "拟删单元格" not in acc_xml
    assert "常驻单元格" in acc_xml
    assert "rPrChange" not in acc_xml

    # reject_all: 两个相邻 run 的 rPrChange 均还原为旧属性
    rej = resolve_revisions(src, tmp_path / "rej_deep", strategy="reject_all")
    assert rej.status == "ok"
    with zipfile.ZipFile(tmp_path / "rej_deep" / rej.artifacts[0].filename, "r") as zf:
        rej_xml = zf.read("word/document.xml").decode("utf-8")
    assert "<w:i/>" in rej_xml
    assert "<w:strike/>" in rej_xml
    assert "<w:b/>" not in rej_xml
    assert "rPrChange" not in rej_xml

    # numberingChange 与 cellMerge 拒绝时 Fail-Closed
    for tag in (
        '<w:p><w:pPr><w:numPr><w:numberingChange w:id="1" w:author="A"/></w:numPr></w:pPr></w:p>',
        '<w:tbl><w:tr><w:tc><w:tcPr><w:cellMerge w:id="1" w:author="A"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>',
    ):
        p = tmp_path / ("num.docx" if "numbering" in tag else "merge.docx")
        _write_custom_doc(p, tag)
        r = resolve_revisions(p, tmp_path / "fc_out", strategy="reject_all")
        assert r.status == "blocked"
        assert r.error_code == "REVISION_KIND_UNSUPPORTED"

    # 505 条修订触发 revisions_truncated=True 且总数精确
    many_src = tmp_path / "many_rev.docx"
    many_body = "<w:p>" + "".join(
        f'<w:ins w:id="{i}" w:author="A"><w:r><w:t>x</w:t></w:r></w:ins>'
        for i in range(1, 506)
    ) + "</w:p>"
    _write_custom_doc(many_src, many_body)
    many_ins = inspect_revisions(many_src)
    assert many_ins.status == "ok"
    assert many_ins.summary["revisions_total"] == 505
    assert many_ins.summary["revisions_truncated"] is True
    assert len(many_ins.summary["revisions"]) == 500

    # 205 条批注触发 comments_truncated=True 且总数精确
    many_cmts_src = tmp_path / "many_cmts.docx"
    many_cmts_xml = (
        f'<?xml version="1.0" encoding="UTF-8"?><w:comments {nsdecls("w")}>'
        + "".join(
            f'<w:comment w:id="{i}" w:author="A"><w:p><w:r><w:t>c{i}</w:t></w:r></w:p></w:comment>'
            for i in range(1, 206)
        )
        + "</w:comments>"
    )
    _write_custom_doc(
        many_cmts_src,
        "<w:p><w:r><w:t>正文</w:t></w:r></w:p>",
        {"word/comments.xml": many_cmts_xml},
    )
    many_cmts_ins = inspect_revisions(many_cmts_src)
    assert many_cmts_ins.status == "ok"
    assert many_cmts_ins.summary["comments_total"] == 205
    assert many_cmts_ins.summary["comments_truncated"] is True
    assert len(many_cmts_ins.summary["comments"]) == 200


def test_diff_deltext_limit_truncation_identical_and_cli_ref_kinds(
    tmp_path: Path, capsys
) -> None:
    """深水区回归：delText感知、高风险置顶、MD截断提示、20001段阻断、一致件、CLI diff --ref-kinds。"""
    import json
    from docx_kit.sandbox_cli import main as cli_main

    # 1. w:delText 删除修订检测
    left = tmp_path / "del_l.docx"
    right = tmp_path / "del_r.docx"
    _write_custom_doc(left, "<w:p><w:r><w:t>违约金按10%执行</w:t></w:r></w:p>")
    _write_custom_doc(
        right,
        '<w:p><w:r><w:t>违约金按</w:t></w:r><w:del w:id="1" w:author="B"><w:r><w:delText>10%</w:delText></w:r></w:del><w:r><w:t>执行</w:t></w:r></w:p>',
    )
    dres = diff_docx(left, right, tmp_path / "del_out")
    assert dres.status == "ok"
    assert dres.summary["is_identical"] is False
    assert dres.summary["risk_counts"]["high"] == 1
    md = (tmp_path / "del_out" / "diff_report.md").read_text(encoding="utf-8")
    assert "零、高风险差异预警" in md
    assert "[-10%]" in md

    # 2. 两份完全一致文档
    same_res = diff_docx(left, left, tmp_path / "same_out")
    assert same_res.status == "ok"
    assert same_res.summary["is_identical"] is True
    assert same_res.summary["risk_counts"] == {"high": 0, "medium": 0, "low": 0}

    # 3a. 极高重复度（压缩比 > 100）被 ZIP 炸弹防线前置拦截
    bomb = tmp_path / "bomb.docx"
    _write_custom_doc(bomb, "<w:p/>" * 20001)
    bomb_res = diff_docx(left, bomb, tmp_path / "bomb_out")
    assert bomb_res.status == "blocked"
    assert bomb_res.error_code == "ZIP_BOMB_SUSPECTED"

    # 3b. 正常压缩比下 20,001 段触发 DIFF_PARAGRAPH_LIMIT
    over = tmp_path / "over.docx"
    _write_custom_doc(
        over,
        "".join(f"<w:p><w:r><w:t>{i:06x}-{(i * 2654435761) & 0xFFFFFFFF:08x}</w:t></w:r></w:p>" for i in range(20001)),
    )
    over_res = diff_docx(left, over, tmp_path / "over_out")
    assert over_res.status == "blocked"
    assert over_res.error_code == "DIFF_PARAGRAPH_LIMIT"

    # 4. 超 200 条段落差异触发 MD 截断提示但 JSON 完整保留
    many_l2 = tmp_path / "ml2.docx"
    many_r2 = tmp_path / "mr2.docx"
    _write_custom_doc(many_l2, "".join(f"<w:p><w:r><w:t>K{i}</w:t></w:r></w:p><w:p><w:r><w:t>A{i}</w:t></w:r></w:p>" for i in range(210)))
    _write_custom_doc(many_r2, "".join(f"<w:p><w:r><w:t>K{i}</w:t></w:r></w:p><w:p><w:r><w:t>B{i}</w:t></w:r></w:p>" for i in range(210)))
    tr_res = diff_docx(many_l2, many_r2, tmp_path / "tr_out")
    assert tr_res.status == "ok"
    assert tr_res.summary["paragraph_changes_truncated"] is True
    assert tr_res.summary["paragraph_change_count"] == 210
    tr_md = (tmp_path / "tr_out" / "diff_report.md").read_text(encoding="utf-8")
    assert "已截断：仅展示前 200/210" in tr_md
    tr_json = json.loads((tmp_path / "tr_out" / "diff_report.json").read_text(encoding="utf-8"))
    assert len(tr_json["paragraph_changes"]) == 210

    # 5. CLI diff --ref-kinds 集成断言
    rc = cli_main([
        "diff",
        str(left),
        str(right),
        "--out-dir",
        str(tmp_path / "cli_diff"),
        "--ref-kinds",
        "cloud_file",
        "local_path",
        "--envelope",
        "--job-id",
        "cli-diff-rk",
    ])
    assert rc == 0
    payload = json.loads(capsys.readouterr().out.strip())
    assert payload["status"] == "ok"
    assert [d["ref_kind"] for d in payload["source_digests"]] == ["cloud_file", "local_path"]

    # 6. CLI diff 输入不存在返回退出码 2
    rc_missing = cli_main([
        "diff",
        str(tmp_path / "missing.docx"),
        str(right),
        "--out-dir",
        str(tmp_path / "cli_missing"),
        "--envelope",
    ])
    assert rc_missing == 2
    miss_payload = json.loads(capsys.readouterr().out.strip())
    assert miss_payload["status"] == "blocked"
    assert miss_payload["error_code"] == "FILE_NOT_FOUND"


def test_diff_inline_snippet_md_escape_and_grid_span_note(tmp_path: Path) -> None:
    """长条款修改生成 inline_snippet，MD 转义 ~/<tag>，合并结构变化写入表格差异摘要。"""
    left = tmp_path / "l_snip.docx"
    right = tmp_path / "r_snip.docx"
    prefix = "甲乙双方经友好协商一致达成如下协议条款，本协议自双方签字盖章之日起生效，且在合同履行期间双方均应严格遵守保密与数据安全义务。"
    l_para = f"{prefix}违约方应支付违约金5万元（约5~10日内）<remark>。"
    r_para = f"{prefix}违约方应支付违约金20万元（约5~10日内）<remark>。"
    _write_custom_doc(
        left,
        f"<w:p><w:r><w:t>{l_para.replace('<', '&lt;').replace('>', '&gt;')}</w:t></w:r></w:p>"
        '<w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>表头</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
    )
    _write_custom_doc(
        right,
        f"<w:p><w:r><w:t>{r_para.replace('<', '&lt;').replace('>', '&gt;')}</w:t></w:r></w:p>"
        "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>表头A</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>表头B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
    )
    res = diff_docx(left, right, tmp_path / "snip_out")
    assert res.status == "ok"
    assert res.summary["risk_counts"]["high"] >= 1
    report_json = (tmp_path / "snip_out" / "diff_report.json").read_text(encoding="utf-8")
    assert "inline_snippet" in report_json
    assert "gridSpan 1→0" in report_json
    md_text = (tmp_path / "snip_out" / "diff_report.md").read_text(encoding="utf-8")
    assert "变更片段：" in md_text
    assert "\\~" in md_text
    assert "&lt;remark&gt;" in md_text
    assert not list((tmp_path / "snip_out").glob("*.tmp"))


def test_diff_sdt_table_alignment_notes_sections_and_suggested_actions(
    tmp_path: Path,
) -> None:
    """覆盖 w:sdt 内容控件、插表/插行不级联错位、脚注/尾注/批注差异、可读分节与批注建议。"""
    from docx_kit import docx_diff as diff_mod

    left = tmp_path / "l_full.docx"
    right = tmp_path / "r_full.docx"
    tbl_a = (
        "<w:tbl>"
        "<w:tr><w:tc><w:p><w:r><w:t>编号</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>内容</w:t></w:r></w:p></w:tc></w:tr>"
        "<w:tr><w:tc><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>首行</w:t></w:r></w:p></w:tc></w:tr>"
        "<w:tr><w:tc><w:p><w:r><w:t>2</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>末行</w:t></w:r></w:p></w:tc></w:tr>"
        "</w:tbl>"
    )
    tbl_a_inserted = (
        "<w:tbl>"
        "<w:tr><w:tc><w:p><w:r><w:t>编号</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>内容</w:t></w:r></w:p></w:tc></w:tr>"
        "<w:tr><w:tc><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>首行</w:t></w:r></w:p></w:tc></w:tr>"
        "<w:tr><w:tc><w:p><w:r><w:t>1.5</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>插行</w:t></w:r></w:p></w:tc></w:tr>"
        "<w:tr><w:tc><w:p><w:r><w:t>2</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>末行</w:t></w:r></w:p></w:tc></w:tr>"
        "</w:tbl>"
    )
    tbl_new_top = (
        "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>新增前置表</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
    )
    fn_l = (
        f'<?xml version="1.0" encoding="UTF-8"?><w:footnotes {nsdecls("w")}>'
        '<w:footnote w:id="0"><w:p><w:r><w:t>sep</w:t></w:r></w:p></w:footnote>'
        '<w:footnote w:id="1"><w:p><w:r><w:t>旧脚注</w:t></w:r></w:p></w:footnote>'
        "</w:footnotes>"
    )
    fn_r = (
        f'<?xml version="1.0" encoding="UTF-8"?><w:footnotes {nsdecls("w")}>'
        '<w:footnote w:id="0"><w:p><w:r><w:t>sep</w:t></w:r></w:p></w:footnote>'
        '<w:footnote w:id="1"><w:p><w:r><w:t>新脚注</w:t></w:r></w:p></w:footnote>'
        "</w:footnotes>"
    )
    _write_custom_doc(
        left,
        "<w:sdt><w:sdtContent><w:p><w:r><w:t>违约金为5万元</w:t></w:r></w:p></w:sdtContent></w:sdt>"
        + tbl_a
        + '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/></w:sectPr></w:pPr></w:p>',
        extra_files={"word/footnotes.xml": fn_l},
    )
    _write_custom_doc(
        right,
        "<w:sdt><w:sdtContent><w:p><w:r><w:t>违约金为20万元</w:t></w:r></w:p></w:sdtContent></w:sdt>"
        + tbl_new_top
        + tbl_a_inserted
        + '<w:p><w:pPr><w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr></w:pPr></w:p>',
        extra_files={"word/footnotes.xml": fn_r},
    )
    # 单独验证：只在前部插入新表时，原有未改动表不应被错位报差
    tbl_only_l = tmp_path / "tbl_l.docx"
    tbl_only_r = tmp_path / "tbl_r.docx"
    _write_custom_doc(tbl_only_l, tbl_a)
    _write_custom_doc(tbl_only_r, tbl_new_top + tbl_a)
    res_tbl = diff_docx(tbl_only_l, tbl_only_r, tmp_path / "tbl_out")
    assert res_tbl.summary["table_change_count"] == 1
    assert "右侧新增" in json.loads((tmp_path / "tbl_out" / "diff_report.json").read_text("utf-8"))["table_changes"][0]["summary"]

    # 验证完整差异：w:sdt、表内插行、脚注、可读分节、suggested_comment_actions
    res = diff_docx(left, right, tmp_path / "full_out")
    assert res.status == "ok"
    assert res.summary["paragraph_change_count"] == 1
    assert res.summary["footnote_change_count"] == 1
    assert res.summary["section_change_count"] == 1
    assert res.summary["suggested_comment_actions"]
    assert res.summary["suggested_comment_actions"][0]["op"] == "add_comment"
    assert "markdown_preview_truncated" in res.summary
    report = json.loads((tmp_path / "full_out" / "diff_report.json").read_text("utf-8"))
    sec_summary = report["section_changes"][0]["summary"]
    assert "纸张方向" in sec_summary and "{" not in sec_summary
    # 行对齐验证：tbl_a vs tbl_a_inserted 仅新增 1 行，不应报下方末行错位
    _, total_cell_diffs, ins_rows, del_rows, ins_previews, del_previews = diff_mod._diff_table_rows(
        [["编号", "内容"], ["1", "首行"], ["2", "末行"]],
        [["编号", "内容"], ["1", "首行"], ["1.5", "插行"], ["2", "末行"]],
    )
    assert total_cell_diffs == 0 and ins_rows == 1 and del_rows == 0
    assert ins_previews and "1.5" in ins_previews[0]["text"]
    assert del_previews == []


def test_diff_large_anchorless_slice_marks_truncated(
    tmp_path: Path, monkeypatch
) -> None:
    """超大无锚点差异片段触发截断时须写入 truncated 标记与 warning finding。"""
    from docx_kit import docx_diff as diff_mod

    monkeypatch.setattr(diff_mod, "_LARGE_DIFF_PRODUCT_THRESHOLD", 10)
    left = tmp_path / "big_l.docx"
    right = tmp_path / "big_r.docx"
    lp = "".join(f"<w:p><w:r><w:t>L{i}</w:t></w:r></w:p>" for i in range(60))
    rp = "".join(f"<w:p><w:r><w:t>R{i}</w:t></w:r></w:p>" for i in range(60))
    _write_custom_doc(left, lp)
    _write_custom_doc(right, rp)
    res = diff_docx(left, right, tmp_path / "big_out")
    assert res.status == "ok"
    assert res.summary["diff_truncated"] is True
    assert any(f.code == "DIFF_SLICE_TRUNCATED" for f in res.findings)
    report = json.loads((tmp_path / "big_out" / "diff_report.json").read_text("utf-8"))
    assert report["paragraph_changes"][0]["truncated"] is True
    assert report["paragraph_changes"][0]["left_truncated_count"] == 10


def test_diff_rels_normpath_table_risk_sdt_and_comment_linkage(tmp_path: Path) -> None:
    """回归：rels 相对路径归一化、表格风险分级与删行摘要、w:sdt 行穿透及建议批注联动精确命中。"""
    from docx_kit import docx_diff as diff_mod
    from docx_kit.docx_comments import append_native_comments

    # 1) rels 路径归一化
    rels_xml = (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="../word/header1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="./footer1.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="/word/header2.xml"/>'
        '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="../../escape.xml"/>'
        '</Relationships>'
    ).encode("utf-8")
    mapped = diff_mod._parse_rels_map({"word/_rels/document.xml.rels": rels_xml})
    assert mapped["rId1"] == "word/header1.xml"
    assert mapped["rId2"] == "word/footer1.xml"
    assert mapped["rId3"] == "word/header2.xml"
    assert "rId4" not in mapped

    # 2) 多行替换 + 含修订标记 + 表格金额变动/删行 + w:sdt 表格行
    left = tmp_path / "risk_l.docx"
    right = tmp_path / "risk_r.docx"
    left_body = (
        '<w:p><w:r><w:t>第一条 甲方应于签约后</w:t></w:r>'
        '<w:del w:id="1" w:author="A"><w:r><w:delText>5日</w:delText></w:r></w:del>'
        '<w:ins w:id="2" w:author="A"><w:r><w:t>10日</w:t></w:r></w:ins>'
        '<w:r><w:t>内付款</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>违约金为合同总额5%</w:t></w:r></w:p>'
        '<w:tbl>'
        '<w:tr><w:tc><w:p><w:r><w:t>项目</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>金额</w:t></w:r></w:p></w:tc></w:tr>'
        '<w:sdt><w:sdtContent><w:tr><w:tc><w:p><w:r><w:t>服务费</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>100万元</w:t></w:r></w:p></w:tc></w:tr></w:sdtContent></w:sdt>'
        '<w:tr><w:tc><w:p><w:r><w:t>违约担保金</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>20万元</w:t></w:r></w:p></w:tc></w:tr>'
        '</w:tbl>'
    )
    right_body = (
        '<w:p><w:r><w:t>第一条 甲方应于签约后30个工作日内付款</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>违约金上限调整为合同总额2%</w:t></w:r></w:p>'
        '<w:tbl>'
        '<w:tr><w:tc><w:p><w:r><w:t>项目</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>金额</w:t></w:r></w:p></w:tc></w:tr>'
        '<w:sdt><w:sdtContent><w:tr><w:tc><w:p><w:r><w:t>服务费</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>180万元</w:t></w:r></w:p></w:tc></w:tr></w:sdtContent></w:sdt>'
        '</w:tbl>'
    )
    _write_custom_doc(left, left_body)
    _write_custom_doc(right, right_body)
    res = diff_docx(left, right, tmp_path / "risk_out")
    assert res.status == "ok"
    assert res.summary["table_change_count"] == 1
    assert res.summary["risk_counts"]["high"] >= 2

    report = json.loads((tmp_path / "risk_out" / "diff_report.json").read_text("utf-8"))
    t_chg = report["table_changes"][0]
    assert t_chg["risk_level"] == "high"
    assert t_chg["deleted_rows"] == 1
    assert t_chg["deleted_row_previews"] and "违约担保金" in t_chg["deleted_row_previews"][0]["text"]
    md_text = (tmp_path / "risk_out" / "diff_report.md").read_text("utf-8")
    assert "删除行" in md_text and "违约担保金" in md_text

    # 3) 建议批注动作全部单行、无修订标记，并可直接喂给 append_native_comments 精准命中
    actions = res.summary["suggested_comment_actions"]
    assert actions
    for act in actions:
        assert "\n" not in act["target_text"]
        assert "[+" not in act["target_text"] and "[-" not in act["target_text"]
    cmt_payload = [
        {"target_text": act["target_text"], "text": act["comment"], "author": "审查助手"}
        for act in actions
    ]
    cmt_res = append_native_comments(right, tmp_path / "linked_cmt_out", cmt_payload)
    assert cmt_res.status == "ok"
    assert cmt_res.summary["fallback_count"] == 0
    assert all(c["matched"] is True for c in cmt_res.summary["comments"])




