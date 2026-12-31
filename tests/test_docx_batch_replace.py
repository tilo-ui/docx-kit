"""Word 文书单/多文件批量查找替换单测。"""

from __future__ import annotations

import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import nsdecls

from docx_kit.docx_batch_replace import run_batch_replace
from docx_kit.docx_template_norm import compute_file_sha256


def _make_cross_run_docx(path: Path) -> None:
    doc = Document()
    p = doc.add_paragraph()
    r1 = p.add_run("原告张")
    r1.bold = True
    p.add_run("三向被告李四")
    p.add_run("借款100万元。")
    doc.save(str(path))


def _make_docx_with_comment(path: Path) -> None:
    _make_cross_run_docx(path)
    tmp = path.with_suffix(".tmp")
    with (
        zipfile.ZipFile(path, "r") as zin,
        zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in zin.infolist():
            zout.writestr(info, zin.read(info.filename))
        zout.writestr(
            "word/comments.xml",
            f'<?xml version="1.0" encoding="UTF-8"?><w:comments {nsdecls("w")}><w:comment w:id="1" w:author="律师A"><w:p><w:r><w:t>核对金额</w:t></w:r></w:p></w:comment></w:comments>',
        )
    tmp.replace(path)


def test_cross_run_replace_two_phase_and_preserves_source(tmp_path: Path) -> None:
    src = tmp_path / "a.docx"
    _make_cross_run_docx(src)
    orig_sha = compute_file_sha256(src)
    rules = [{"rule_id": "r1", "find": "张三", "replace": "王五"}]

    dry = run_batch_replace([src], rules, apply=False)
    assert dry.status == "ok"
    assert dry.summary["total_hits"] == 1
    assert dry.plan_token

    # 错误 plan_token 阻断
    bad = run_batch_replace(
        [src], rules, apply=True, plan_token="0" * 64, out_dir=tmp_path / "out"
    )
    assert bad.status == "blocked"
    assert bad.error_code == "PLAN_TOKEN_MISMATCH"

    # 正确执行落副本且保留原件与首 Run 粗体格式
    applied = run_batch_replace(
        [src], rules, apply=True, plan_token=dry.plan_token, out_dir=tmp_path / "out"
    )
    assert applied.status == "ok"
    assert applied.completeness == "complete"
    assert len(applied.artifacts) == 1
    assert compute_file_sha256(src) == orig_sha

    out_doc = Document(str(tmp_path / "out" / applied.artifacts[0].filename))
    assert "王五" in out_doc.paragraphs[0].text
    assert out_doc.paragraphs[0].runs[0].bold is True


def test_fail_closed_and_explicit_skip_partial_applied(tmp_path: Path) -> None:
    src = tmp_path / "risk.docx"
    _make_docx_with_comment(src)
    rules = [{"rule_id": "r1", "find": "张三", "replace": "王五"}]

    blocked = run_batch_replace([src], rules, apply=False)
    assert blocked.status == "blocked"
    assert blocked.error_code == "HIGH_RISK_OBJECT_DETECTED"
    assert any(f.code == "REPLACE_RISK_COMMENTS" for f in blocked.findings)

    dry_skip = run_batch_replace(
        [src], rules, apply=False, skip_object_kinds=["comments"]
    )
    assert dry_skip.status == "ok"
    assert dry_skip.completeness == "partial_applied"
    assert any(
        f.code == "REPLACE_SKIPPED_COMMENTS" and f.severity == "warning"
        for f in dry_skip.findings
    )

    applied = run_batch_replace(
        [src],
        rules,
        apply=True,
        plan_token=dry_skip.plan_token,
        skip_object_kinds=["comments"],
        out_dir=tmp_path / "out",
    )
    assert applied.status == "ok"
    assert applied.completeness == "partial_applied"


def test_full_width_insensitive_match(tmp_path: Path) -> None:
    """#8: full_width_sensitive=False 时支持全角/半角字符映射精确替换。"""
    src = tmp_path / "fw.docx"
    doc = Document()
    doc.add_paragraph("金额：ＡＢＣ１００元")
    doc.save(str(src))
    rules = [
        {
            "rule_id": "fw1",
            "find": "abc100",
            "replace": "XYZ200",
            "case_sensitive": False,
            "full_width_sensitive": False,
        }
    ]

    dry = run_batch_replace([src], rules, apply=False)
    assert dry.status == "ok"
    assert dry.summary["total_hits"] == 1
    applied = run_batch_replace(
        [src], rules, apply=True, plan_token=dry.plan_token, out_dir=tmp_path / "out"
    )
    assert applied.status == "ok"
    out_doc = Document(str(tmp_path / "out" / applied.artifacts[0].filename))
    assert "XYZ200" in out_doc.paragraphs[0].text


def test_cross_run_replace_preserves_drawing_and_fixes_boundaries(
    tmp_path: Path,
) -> None:
    """#6/#7: 跨 Run 替换长度变化不误删后续文本，且不静默清空含 w:drawing 的非文本 Run。"""
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    # #7: 3 个 Run "a"|"bc"|"d", ab -> XYZ 应得到 XYZcd（不误删或重复 bc）
    src = tmp_path / "bound.docx"
    d = Document()
    p = d.add_paragraph()
    p.add_run("a")
    p.add_run("bc")
    p.add_run("d")
    d.save(str(src))

    rules = [{"rule_id": "r1", "find": "ab", "replace": "XYZ"}]
    dry = run_batch_replace([src], rules, apply=False)
    assert dry.status == "ok" and dry.plan_token
    app = run_batch_replace(
        [src], rules, apply=True, plan_token=dry.plan_token, out_dir=tmp_path / "out1"
    )
    assert app.status == "ok"
    out_doc = Document(str(tmp_path / "out1" / app.artifacts[0].filename))
    assert out_doc.paragraphs[0].text == "XYZcd"

    # #6: "ab" + <w:drawing/> + "cd" 执行 abcd -> X 应阻断而非静默删图
    img_src = tmp_path / "img.docx"
    d2 = Document()
    p2 = d2.add_paragraph()
    p2.add_run("ab")
    r_img = p2.add_run("")
    r_img._element.append(parse_xml(f"<w:drawing {nsdecls('w')}/>"))
    p2.add_run("cd")
    d2.save(str(img_src))

    rules2 = [{"rule_id": "r2", "find": "abcd", "replace": "X"}]
    dry2 = run_batch_replace([img_src], rules2, apply=False)
    assert dry2.status == "blocked"
    assert dry2.error_code == "REPLACE_CROSSES_NON_TEXT_OBJECT"
    assert not dry2.plan_token
    assert not (tmp_path / "out2").exists()


def test_skip_object_kinds_excludes_field_runs(tmp_path: Path) -> None:
    """#8: skip_object_kinds=['fields'] 时 dry-run 与 apply 均排除域内文本。"""
    from docx.oxml.ns import nsdecls

    src = tmp_path / "field_skip.docx"
    d = Document()
    d.add_paragraph("占位")
    d.save(str(src))
    tmp = src.with_suffix(".tmp")
    with (
        zipfile.ZipFile(src, "r") as zin,
        zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in zin.infolist():
            if info.filename == "word/document.xml":
                xml = (
                    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    f"<w:document {nsdecls('w')}><w:body><w:p>"
                    "<w:r><w:t>OLDNAME</w:t></w:r>"
                    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                    "<w:r><w:instrText> DOCVARIABLE X </w:instrText></w:r>"
                    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                    "<w:r><w:t>OLDNAME</w:t></w:r>"
                    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                    "</w:p><w:sectPr/></w:body></w:document>"
                )
                zout.writestr(info, xml.encode("utf-8"))
            else:
                zout.writestr(info, zin.read(info.filename))
    tmp.replace(src)

    rules = [{"rule_id": "r1", "find": "OLDNAME", "replace": "NEWNAME"}]
    dry = run_batch_replace([src], rules, apply=False, skip_object_kinds=["fields"])
    assert dry.status == "ok" and dry.completeness == "partial_applied"
    assert dry.summary["total_hits"] == 1

    app = run_batch_replace(
        [src],
        rules,
        apply=True,
        plan_token=dry.plan_token,
        skip_object_kinds=["fields"],
        out_dir=tmp_path / "out_f",
    )
    assert app.status == "ok" and app.completeness == "partial_applied"
    assert app.summary["total_hits"] == 1
    with zipfile.ZipFile(tmp_path / "out_f" / app.artifacts[0].filename, "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8")
    assert doc_xml.count("NEWNAME") == 1
    assert doc_xml.count("OLDNAME") == 1


def test_batch_replace_second_file_blocked_leaves_no_partial_output(
    tmp_path: Path,
) -> None:
    """多文件替换时预演后第 2 个源文件哈希变更触发阻断，第 1 个文件不得残留在 out_dir。"""
    f1 = tmp_path / "first.docx"
    d1 = Document()
    d1.add_paragraph("正常可替换内容 ALPHA")
    d1.save(str(f1))

    f2 = tmp_path / "second.docx"
    d2 = Document()
    d2.add_paragraph("第二份文书 ALPHA")
    d2.save(str(f2))

    rules = [{"rule_id": "r1", "find": "ALPHA", "replace": "BETA"}]
    dry = run_batch_replace([f1, f2], rules, apply=False)
    assert dry.status == "ok" and dry.plan_token

    # 用户核对预演后、点击确认前第 2 份源文件被外部改动：plan_token 重算失配，必须整体阻断且无半成品
    d2_tampered = Document(str(f2))
    d2_tampered.paragraphs[0].text = "第二份文书 ALPHA 已被外部改动"
    d2_tampered.save(str(f2))

    out_dir = tmp_path / "atomic_out"
    app = run_batch_replace(
        [f1, f2], rules, apply=True, plan_token=dry.plan_token, out_dir=out_dir
    )
    assert app.status == "blocked"
    assert app.error_code == "PLAN_TOKEN_MISMATCH"
    assert not out_dir.exists() or list(out_dir.iterdir()) == []


def test_footer_page_field_does_not_trigger_fields_block_and_plan_token_scope(
    tmp_path: Path,
) -> None:
    """#6/#19: 页脚原生 PAGE 域归属 headers_footers，不额外触发 fields 阻断；plan_token 绑定 case_id/operator_user_id。"""
    from docx.oxml import parse_xml

    src = tmp_path / "page_field.docx"
    d = Document()
    d.add_paragraph("原告张三诉被告李四")
    ftr = d.sections[0].footer
    fp = ftr.paragraphs[0]
    fp.add_run("第 ")
    r_fld = fp.add_run()
    r_fld._element.append(
        parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    )
    r_ins = fp.add_run()
    r_ins._element.append(
        parse_xml(f"<w:instrText {nsdecls('w')}> PAGE </w:instrText>")
    )
    r_end = fp.add_run()
    r_end._element.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))
    d.save(str(src))

    rules = [{"rule_id": "r1", "find": "张三", "replace": "王五"}]
    blocked = run_batch_replace(
        [src], rules, apply=False, case_id="case-A", operator_user_id="user-1"
    )
    assert blocked.status == "blocked"
    codes = {f.code for f in blocked.findings}
    assert "REPLACE_RISK_HEADERS_FOOTERS" in codes
    assert "REPLACE_RISK_FIELDS" not in codes

    dry_a = run_batch_replace(
        [src],
        rules,
        apply=False,
        skip_object_kinds=["headers_footers"],
        case_id="case-A",
        operator_user_id="user-1",
    )
    assert dry_a.status == "ok" and dry_a.plan_token
    cross_case = run_batch_replace(
        [src],
        rules,
        apply=True,
        plan_token=dry_a.plan_token,
        skip_object_kinds=["headers_footers"],
        out_dir=tmp_path / "out_cross",
        case_id="case-B",
        operator_user_id="user-1",
    )
    assert cross_case.status == "blocked"
    assert cross_case.error_code == "PLAN_TOKEN_MISMATCH"


def _write_body_xml(path: Path, body_xml: str) -> None:
    """生成最小 docx 后把 document.xml 正文替换为给定 OOXML 片段。"""
    d = Document()
    d.add_paragraph("占位")
    d.save(str(path))
    tmp = path.with_suffix(".tmp")
    with (
        zipfile.ZipFile(path, "r") as zin,
        zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in zin.infolist():
            if info.filename == "word/document.xml":
                xml = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    f"<w:document {nsdecls('w', 'r')}><w:body>{body_xml}<w:sectPr/></w:body></w:document>"
                )
                zout.writestr(info, xml.encode("utf-8"))
            else:
                zout.writestr(info, zin.read(info.filename))
    tmp.replace(path)


def test_simple_field_detected_and_skipped(tmp_path: Path) -> None:
    """w:fldSimple 简单域：未勾选 fields 时阻断；勾选后域结果文本保持不变且不计入命中。"""
    src = tmp_path / "fld_simple.docx"
    _write_body_xml(
        src,
        "<w:p><w:r><w:t>OLDNAME</w:t></w:r>"
        '<w:fldSimple w:instr=" DOCVARIABLE X "><w:r><w:t>OLDNAME</w:t></w:r></w:fldSimple></w:p>',
    )
    rules = [{"rule_id": "r1", "find": "OLDNAME", "replace": "NEWNAME"}]
    blocked = run_batch_replace([src], rules, apply=False)
    assert blocked.status == "blocked"
    assert any(f.code == "REPLACE_RISK_FIELDS" for f in blocked.findings)

    dry = run_batch_replace([src], rules, apply=False, skip_object_kinds=["fields"])
    assert dry.status == "ok" and dry.summary["total_hits"] == 1
    app = run_batch_replace(
        [src],
        rules,
        apply=True,
        plan_token=dry.plan_token,
        skip_object_kinds=["fields"],
        out_dir=tmp_path / "out",
    )
    assert app.status == "ok" and app.summary["total_hits"] == 1
    with zipfile.ZipFile(tmp_path / "out" / app.artifacts[0].filename, "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8")
    assert doc_xml.count("NEWNAME") == 1
    assert doc_xml.count("OLDNAME") == 1


def test_match_never_spans_skipped_hyperlink(tmp_path: Path) -> None:
    """勾选跳过超链接时，跨越超链接前后文本的匹配不成立，超链接内文本保持原样。"""
    src = tmp_path / "hyperlink_span.docx"
    _write_body_xml(
        src,
        '<w:p><w:r><w:t>原告</w:t></w:r><w:hyperlink r:id="rId99"><w:r><w:t>张三</w:t></w:r></w:hyperlink>'
        "<w:r><w:t>被告</w:t></w:r></w:p>",
    )
    rules = [{"rule_id": "r1", "find": "告被", "replace": "X"}]
    dry = run_batch_replace([src], rules, apply=False, skip_object_kinds=["hyperlinks"])
    assert dry.status == "ok"
    assert dry.summary["total_hits"] == 0


def test_merged_cell_dedup_and_nested_table_replaced(tmp_path: Path) -> None:
    """合并单元格按 _tc 去重只命中/替换一次（顺序规则不膨胀），且嵌套表格内文本可被命中替换。"""
    src = tmp_path / "table_cases.docx"
    d = Document()
    tbl = d.add_table(rows=2, cols=2)
    merged = tbl.cell(0, 0).merge(tbl.cell(0, 1))
    merged.text = "A"
    nested = tbl.cell(1, 0).add_table(rows=1, cols=1)
    nested.cell(0, 0).text = "NESTED_OLD"
    d.save(str(src))

    rules = [
        {"rule_id": "r1", "find": "A", "replace": "AA"},
        {"rule_id": "r2", "find": "NESTED_OLD", "replace": "NESTED_NEW"},
    ]
    dry = run_batch_replace([src], rules, apply=False)
    assert dry.status == "ok"
    assert dry.summary["total_hits"] == 2

    app = run_batch_replace(
        [src], rules, apply=True, plan_token=dry.plan_token, out_dir=tmp_path / "out"
    )
    assert app.status == "ok"
    out_doc = Document(str(tmp_path / "out" / app.artifacts[0].filename))
    assert out_doc.tables[0].cell(0, 0).text == "AA"
    assert out_doc.tables[0].cell(1, 0).tables[0].cell(0, 0).text == "NESTED_NEW"


def test_cross_paragraph_comment_and_field_protected_when_skipped(
    tmp_path: Path,
) -> None:
    """skip_object_kinds 跳过批注或复杂域时，跨段落批注/域的中间段落保持原样不被替换。"""
    src_comment = tmp_path / "cross_para_comment.docx"
    _write_body_xml(
        src_comment,
        '<w:p><w:commentRangeStart w:id="7"/><w:r><w:t>TARGET</w:t></w:r></w:p>'
        "<w:p><w:r><w:t>TARGET</w:t></w:r></w:p>"
        '<w:p><w:commentRangeEnd w:id="7"/><w:r><w:t>TARGET</w:t></w:r></w:p>',
    )
    rules = [{"rule_id": "r1", "find": "TARGET", "replace": "CHANGED"}]
    dry_c = run_batch_replace(
        [src_comment], rules, apply=False, skip_object_kinds=["comments"]
    )
    assert dry_c.status == "ok" and dry_c.summary["total_hits"] == 1
    app_c = run_batch_replace(
        [src_comment],
        rules,
        apply=True,
        plan_token=dry_c.plan_token,
        skip_object_kinds=["comments"],
        out_dir=tmp_path / "out_c",
    )
    assert app_c.status == "ok"
    doc_c = Document(str(tmp_path / "out_c" / app_c.artifacts[0].filename))
    assert [p.text for p in doc_c.paragraphs] == ["TARGET", "TARGET", "CHANGED"]

    src_field = tmp_path / "cross_para_field.docx"
    _write_body_xml(
        src_field,
        '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC </w:instrText></w:r></w:p>'
        "<w:p><w:r><w:t>TARGET</w:t></w:r></w:p>"
        '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>TARGET</w:t></w:r></w:p>',
    )
    dry_f = run_batch_replace(
        [src_field], rules, apply=False, skip_object_kinds=["fields"]
    )
    assert dry_f.status == "ok" and dry_f.summary["total_hits"] == 1
    app_f = run_batch_replace(
        [src_field],
        rules,
        apply=True,
        plan_token=dry_f.plan_token,
        skip_object_kinds=["fields"],
        out_dir=tmp_path / "out_f",
    )
    assert app_f.status == "ok"
    doc_f = Document(str(tmp_path / "out_f" / app_f.artifacts[0].filename))
    assert [p.text for p in doc_f.paragraphs] == ["", "TARGET", "CHANGED"]


def test_blocked_dry_run_omits_plan_token_and_invalid_skip_kind(
    tmp_path: Path,
) -> None:
    """高风险阻断态不返回 plan_token；非法 skip_object_kinds 立即阻断。"""
    src = tmp_path / "risk_tok.docx"
    _make_docx_with_comment(src)
    rules = [{"rule_id": "r1", "find": "张三", "replace": "王五"}]

    blocked = run_batch_replace([src], rules, apply=False)
    assert blocked.status == "blocked"
    assert blocked.plan_token is None

    invalid = run_batch_replace(
        [src], rules, apply=False, skip_object_kinds=["comment"]
    )
    assert invalid.status == "blocked"
    assert invalid.error_code == "INVALID_SKIP_OBJECT_KIND"


def test_empty_comments_xml_not_blocked_and_matches_truncated_flag(
    tmp_path: Path,
) -> None:
    """空 comments.xml 不误报阻断；单文件超过 100 处命中显式标记 matches_truncated=True。"""
    src = tmp_path / "empty_comments.docx"
    d = Document()
    for i in range(105):
        d.add_paragraph(f"第{i}段 HIT")
    d.save(str(src))
    tmp = src.with_suffix(".tmp")
    with (
        zipfile.ZipFile(src, "r") as zin,
        zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in zin.infolist():
            zout.writestr(info, zin.read(info.filename))
        zout.writestr(
            "word/comments.xml",
            f'<?xml version="1.0" encoding="UTF-8"?><w:comments {nsdecls("w")}/>',
        )
    tmp.replace(src)

    rules = [{"rule_id": "r1", "find": "HIT", "replace": "DONE"}]
    dry = run_batch_replace([src], rules, apply=False)
    assert dry.status == "ok"
    assert dry.summary["total_hits"] == 105
    f_report = dry.summary["files"][0]
    assert len(f_report["matches"]) == 100
    assert f_report["matches_truncated"] is True


def test_out_dir_required_keeps_metadata_and_zip_bomb_streaming(
    tmp_path: Path,
) -> None:
    """OUT_DIR_REQUIRED 保留 executor/source_hashes；伪造 file_size 的高压缩比 ZIP 被流式拦截。"""
    src = tmp_path / "ok.docx"
    _make_cross_run_docx(src)
    rules = [{"rule_id": "r1", "find": "张三", "replace": "王五"}]
    dry = run_batch_replace([src], rules, apply=False, executor="local_client")
    assert dry.status == "ok" and dry.plan_token
    missing_out = run_batch_replace(
        [src],
        rules,
        apply=True,
        plan_token=dry.plan_token,
        executor="local_client",
    )
    assert missing_out.status == "blocked"
    assert missing_out.error_code == "OUT_DIR_REQUIRED"
    assert missing_out.executor == "local_client"
    assert "input_0" in missing_out.source_hashes

    # 流式 ZIP 安全防线：高压缩比 ZIP 被拦截；伪造 header file_size=0 亦被安全阻断且不发生 OOM
    from docx_kit._word_ops_common import validate_zip_safety

    bomb_buf = tmp_path / "bomb.docx"
    with zipfile.ZipFile(bomb_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", "A" * (512 * 1024))
    raw_bytes = bomb_buf.read_bytes()
    res_bomb = validate_zip_safety(raw_bytes, job_id="j1", op="replace_dry_run")
    assert res_bomb is not None and res_bomb.error_code == "ZIP_BOMB_SUSPECTED"

    from unittest.mock import patch

    real_infolist = zipfile.ZipFile.infolist

    def _spoof_infolist(self: zipfile.ZipFile) -> list[zipfile.ZipInfo]:
        infos = real_infolist(self)
        for info in infos:
            info.file_size = 0
        return infos

    with patch.object(zipfile.ZipFile, "infolist", _spoof_infolist):
        res_spoof = validate_zip_safety(raw_bytes, job_id="j2", op="replace_dry_run")
    assert res_spoof is not None and res_spoof.status == "blocked"
    assert res_spoof.error_code in {"ZIP_BOMB_SUSPECTED", "ZIP_CORRUPT"}
