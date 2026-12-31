"""_word_ops_common / _word_semantics / docx_comments 专项边界测试。"""

from __future__ import annotations

import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import nsdecls
from lxml import etree

from docx_kit._word_ops_common import (
    check_ooxml_container_format,
    detect_word_format,
)
from docx_kit._word_semantics import (
    classify_semantic_change_risk,
    count_risk_levels,
    extract_semantic_changes,
)
from docx_kit.docx_comments import append_native_comments
from docx_kit.docx_revisions import inspect_revisions
from docx_kit.docx_template_norm import compute_file_sha256

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _make_docx(path: Path, body_inner: str, extra: dict[str, str] | None = None) -> None:
    doc = Document()
    doc.add_paragraph("placeholder")
    doc.save(str(path))
    tmp = path.with_suffix(".tmp")
    with (
        zipfile.ZipFile(path, "r") as zin,
        zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in zin.infolist():
            if info.filename == "word/document.xml":
                xml = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    f"<w:document {nsdecls('w')}><w:body>{body_inner}<w:sectPr/></w:body></w:document>"
                )
                zout.writestr(info, xml.encode("utf-8"))
            else:
                zout.writestr(info, zin.read(info.filename))
        for name, content in (extra or {}).items():
            zout.writestr(name, content.encode("utf-8"))
    tmp.replace(path)


def _doc_xml(body_inner: str) -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f"<w:document {nsdecls('w')}><w:body>{body_inner}</w:body></w:document>"
    ).encode("utf-8")


# ---------------- 1. 魔数格式探测边界 ----------------


def test_detect_word_format_all_variants(tmp_path: Path) -> None:
    valid = tmp_path / "ok.docx"
    _make_docx(valid, "<w:p><w:r><w:t>ok</w:t></w:r></w:p>")
    assert detect_word_format(valid) == "ooxml"
    assert detect_word_format(valid.read_bytes()) == "ooxml"
    assert check_ooxml_container_format(valid, job_id="j1", op="diff") is None

    ole2 = tmp_path / "legacy.doc"
    ole2.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 64)
    assert detect_word_format(ole2) == "ole2_doc"
    res_ole2 = check_ooxml_container_format(ole2, job_id="j2", op="diff")
    assert res_ole2 is not None and res_ole2.error_code == "LEGACY_DOC_UNSUPPORTED"

    enc_bytes = (
        b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
        + b"\x00" * 32
        + b"E\x00n\x00c\x00r\x00y\x00p\x00t\x00e\x00d\x00P\x00a\x00c\x00k\x00a\x00g\x00e"
    )
    enc = tmp_path / "enc.docx"
    enc.write_bytes(enc_bytes)
    assert detect_word_format(enc) == "encrypted_ole2"
    assert detect_word_format(enc_bytes) == "encrypted_ole2"
    res_enc = check_ooxml_container_format(enc, job_id="j3", op="revisions_inspect")
    assert res_enc is not None and res_enc.error_code == "WORD_FILE_ENCRYPTED"

    for idx, sample in enumerate((
        b"  <html><body>hi</body></html>",
        b"<!DOCTYPE html><p>x</p>",
        b'<?xml version="1.0"?><w:wordDocument/>',
        b"MIME-Version: 1.0\r\nContent-Type: multipart/related",
        b"{\\rtf1\\ansi\\deff0 test}",
        b"<w:wordDocument xmlns:w='urn:x'/>",
    )):
        p = tmp_path / f"pseudo_{idx}.doc"
        p.write_bytes(sample)
        assert detect_word_format(p) == "pseudo_text_doc"
        r = check_ooxml_container_format(p, job_id=f"p{idx}", op="diff")
        assert r is not None and r.error_code == "PSEUDO_WORD_FORMAT"

    unknown = tmp_path / "junk.docx"
    unknown.write_bytes(b"\x00\x01\x02random-bytes")
    assert detect_word_format(unknown) == "unknown"
    r_unk = check_ooxml_container_format(unknown, job_id="u", op="diff")
    assert r_unk is not None and r_unk.error_code == "ZIP_CORRUPT"


# ---------------- 2. 语义变更归并边界 ----------------


def test_semantic_changes_author_isolation_and_transparent_bridge() -> None:
    xml_bytes = _doc_xml(
        "<w:p>"
        "<w:pPr/>"
        '<w:del w:id="1" w:author="甲" w:date="2026-01-01"><w:r><w:delText>10</w:delText></w:r></w:del>'
        '<w:del w:id="2" w:author="甲"><w:r><w:delText>万元</w:delText></w:r></w:del>'
        '<w:bookmarkStart w:id="0" w:name="b1"/>'
        '<w:bookmarkEnd w:id="0"/>'
        '<w:proofErr w:type="spellStart"/>'
        '<w:r><w:t xml:space="preserve"> </w:t></w:r>'
        '<w:ins w:id="3" w:author="甲" w:date="2026-01-02"><w:r><w:t>20万元</w:t></w:r></w:ins>'
        "</w:p>"
    )
    chgs = extract_semantic_changes({"word/document.xml": xml_bytes})
    assert len(chgs) == 1
    assert chgs[0]["change_type"] == "replace"
    assert chgs[0]["before_text"] == "10万元"
    assert chgs[0]["after_text"] == "20万元"
    assert chgs[0]["revision_ids"] == ["1", "2", "3"]
    assert chgs[0]["risk_level"] == "high"

    # 多作者交错：require_same_author=True 不配对，False 配对
    mixed_xml = _doc_xml(
        "<w:p>"
        '<w:del w:id="1" w:author="甲"><w:r><w:delText>甲删</w:delText></w:r></w:del>'
        '<w:ins w:id="2" w:author="乙"><w:r><w:t>乙增</w:t></w:r></w:ins>'
        "</w:p>"
    )
    strict = extract_semantic_changes({"word/document.xml": mixed_xml}, require_same_author=True)
    assert [c["change_type"] for c in strict] == ["delete", "insert"]
    relaxed = extract_semantic_changes({"word/document.xml": mixed_xml}, require_same_author=False)
    assert len(relaxed) == 1 and relaxed[0]["change_type"] == "replace"


def test_semantic_changes_reverse_pair_move_and_non_transparent_split() -> None:
    xml_bytes = _doc_xml(
        "<w:p>"
        '<w:ins w:id="1" w:author="A"><w:r><w:t>新文本</w:t></w:r></w:ins>'
        '<w:del w:id="2" w:author="A"><w:r><w:delText>旧文本</w:delText></w:r></w:del>'
        "<w:r><w:t>分隔正文</w:t></w:r>"
        '<w:moveFrom w:id="3" w:author="A"><w:r><w:delText>移出段</w:delText></w:r></w:moveFrom>'
        '<w:moveTo w:id="4" w:author="A"><w:r><w:t>移入段</w:t></w:r></w:moveTo>'
        "<w:r><w:t>再分隔</w:t></w:r>"
        '<w:del w:id="5" w:author="A"><w:r><w:delText>孤删</w:delText></w:r></w:del>'
        "</w:p>"
    )
    hdr_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        f"<w:hdr {nsdecls('w')}><w:p>"
        '<w:ins w:id="6" w:author="A"><w:r><w:t>机密</w:t></w:r></w:ins>'
        "</w:p></w:hdr>"
    ).encode("utf-8")

    chgs = extract_semantic_changes(
        {"word/document.xml": xml_bytes, "word/header1.xml": hdr_xml}
    )
    assert len(chgs) == 4
    assert [(c["change_type"], c["before_text"], c["after_text"]) for c in chgs[:3]] == [
        ("replace", "旧文本", "新文本"),
        ("replace", "移出段", "移入段"),
        ("delete", "孤删", ""),
    ]
    assert chgs[3]["location"].startswith("word/header1.xml#p[1]")


def test_risk_classification_all_tiers_and_counts() -> None:
    assert classify_semantic_change_risk("5%", "10%", "replace")[0] == "high"
    assert classify_semantic_change_risk("1,000", "2,000", "replace")[0] == "high"
    assert classify_semantic_change_risk("10", "30", "replace", "于30个工作日内支付")[0] == "high"
    assert classify_semantic_change_risk("", "违约金按日计算", "insert")[0] == "high"
    assert classify_semantic_change_risk("北京市", "上海市法院管辖", "replace")[0] == "medium"
    assert classify_semantic_change_risk("这是一段超过十二个字的普通条款修改内容", "这是另一段修改", "replace")[0] == "medium"
    assert classify_semantic_change_risk("第一", "第二", "replace")[0] == "low"
    counts = count_risk_levels([
        {"risk_level": "high"},
        {"risk_level": "medium"},
        {"risk_level": "low"},
        {"risk_level": "unknown"},
    ])
    assert counts == {"high": 1, "medium": 1, "low": 2}


# ---------------- 3. 原生批注写回副本边界 ----------------


def test_append_comments_existing_part_no_dup_override_and_special_chars(
    tmp_path: Path,
) -> None:
    src = tmp_path / "with_comments.docx"
    existing_comments = (
        f'<?xml version="1.0" encoding="UTF-8"?><w:comments {nsdecls("w")}>'
        '<w:comment w:id="7" w:author="旧律师"><w:p><w:r><w:t>既有批注</w:t></w:r></w:p></w:comment>'
        "</w:comments>"
    )
    _make_docx(
        src,
        "<w:p><w:pPr/><w:r><w:t>合同主体条款</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>保密义务条款</w:t></w:r></w:p>",
        {"word/comments.xml": existing_comments},
    )
    # 同时注入 Content_Types Override 和 rels Relationship
    patched = tmp_path / "with_comments_wired.docx"
    with (
        zipfile.ZipFile(src, "r") as zin,
        zipfile.ZipFile(patched, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "[Content_Types].xml":
                root = etree.fromstring(data)
                ct_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
                ov = etree.SubElement(root, f"{{{ct_ns}}}Override")
                ov.set("PartName", "/word/comments.xml")
                ov.set(
                    "ContentType",
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
                )
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
            elif info.filename == "word/_rels/document.xml.rels":
                root = etree.fromstring(data)
                rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
                rel = etree.SubElement(root, f"{{{rel_ns}}}Relationship")
                rel.set("Id", "rId99")
                rel.set(
                    "Type",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
                )
                rel.set("Target", "comments.xml")
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
            zout.writestr(info, data)

    orig_sha = compute_file_sha256(patched)
    special_text = '请核对 <甲方 & 乙方> "金额" 换行\n说明'
    res = append_native_comments(
        patched,
        tmp_path / "out",
        [
            {"target_text": "不存在锚点", "paragraph_index": 99, "text": special_text},
            {"target_text": "保密义务", "author": "李律师", "text": "增加竞业限制"},
        ],
    )
    assert res.status == "ok"
    assert compute_file_sha256(patched) == orig_sha
    assert [c["comment_id"] for c in res.summary["comments"]] == ["8", "9"]
    assert res.summary["comments"][0]["paragraph_index"] == 0
    assert res.summary["comments"][1]["paragraph_index"] == 1

    out_docx = tmp_path / "out" / res.artifacts[0].filename
    with zipfile.ZipFile(out_docx, "r") as zf:
        ct_xml = zf.read("[Content_Types].xml").decode("utf-8")
        rels_xml = zf.read("word/_rels/document.xml.rels").decode("utf-8")
        doc_root = etree.fromstring(zf.read("word/document.xml"))
    assert ct_xml.count("/word/comments.xml") == 1
    assert rels_xml.count("comments.xml") == 1
    # pPr 后第一位应为 commentRangeStart（符合 OOXML schema 顺序）
    first_p = doc_root.find(f".//{{{W_NS}}}p")
    assert first_p is not None
    assert first_p[0].tag == f"{{{W_NS}}}pPr"
    assert first_p[1].tag == f"{{{W_NS}}}commentRangeStart"

    ins = inspect_revisions(out_docx)
    assert ins.status == "ok"
    assert ins.summary["comment_count"] == 3
    assert special_text.replace("\n", "") in "".join(c["text"] for c in ins.summary["comments"]).replace("\n", "")


def test_append_comments_fail_closed_cases(tmp_path: Path) -> None:
    empty_doc = tmp_path / "valid.docx"
    _make_docx(empty_doc, "<w:p><w:r><w:t>hello</w:t></w:r></w:p>")
    r_empty = append_native_comments(empty_doc, tmp_path / "o1", [{"text": "   "}])
    assert r_empty.status == "blocked"
    assert r_empty.error_code == "EMPTY_COMMENTS"

    bad_xml = tmp_path / "bad_xml.docx"
    _make_docx(bad_xml, "<w:p><w:r><w:t>ok</w:t></w:r></w:p>")
    bad_xml2 = tmp_path / "bad_xml2.docx"
    with (
        zipfile.ZipFile(bad_xml, "r") as zin,
        zipfile.ZipFile(bad_xml2, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in zin.infolist():
            if info.filename == "word/document.xml":
                zout.writestr(info, b"<w:document><broken")
            else:
                zout.writestr(info, zin.read(info.filename))
    r_bad = append_native_comments(bad_xml2, tmp_path / "o2", [{"text": "test"}])
    assert r_bad.status == "blocked"
    assert r_bad.error_code == "CORE_XML_SYNTAX_ERROR"
    assert not (tmp_path / "o2").exists() or list((tmp_path / "o2").glob("*.docx")) == []

    pseudo = tmp_path / "pseudo.docx"
    pseudo.write_bytes(b"<html>fake</html>")
    r_pseudo = append_native_comments(pseudo, tmp_path / "o3", [{"text": "test"}])
    assert r_pseudo.status == "blocked"
    assert r_pseudo.error_code == "PSEUDO_WORD_FORMAT"


def test_detect_word_format_rejects_non_word_zip(tmp_path: Path) -> None:
    """普通 ZIP / XLSX（含 PK\\x03\\x04 但无 word/document.xml）不得被误判为 ooxml。"""
    plain_zip = tmp_path / "fake.docx"
    with zipfile.ZipFile(plain_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/workbook.xml", "<workbook/>")
    assert detect_word_format(plain_zip) == "unknown"
    assert detect_word_format(plain_zip.read_bytes()) == "unknown"
    blocked = check_ooxml_container_format(plain_zip, job_id="z1", op="diff")
    assert blocked is not None and blocked.error_code == "ZIP_CORRUPT"


def test_semantic_changes_nested_inline_containers_tabs_and_footnotes() -> None:
    """修订位于 w:hyperlink / w:sdt / w:smartTag 或脚注部件时均应正确归并。"""
    doc_bytes = _doc_xml(
        "<w:p>"
        '<w:hyperlink r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<w:del w:id="1" w:author="甲"><w:r><w:delText>5%</w:delText></w:r></w:del>'
        '<w:ins w:id="2" w:author="甲"><w:r><w:t>10%</w:t></w:r></w:ins>'
        "</w:hyperlink>"
        "<w:r><w:tab/><w:t>分隔</w:t></w:r>"
        "<w:sdt><w:sdtContent>"
        '<w:ins w:id="3" w:author="乙"><w:r><w:t>控件新增违约金</w:t><w:br/><w:t>第二行</w:t></w:r></w:ins>'
        "</w:sdtContent></w:sdt>"
        "</w:p>"
    )
    fn_bytes = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        f"<w:footnotes {nsdecls('w')}>"
        '<w:footnote w:id="1"><w:p>'
        '<w:ins w:id="4" w:author="丙"><w:r><w:t>脚注新增30日</w:t></w:r></w:ins>'
        "</w:p></w:footnote></w:footnotes>"
    ).encode("utf-8")
    chgs = extract_semantic_changes({
        "word/document.xml": doc_bytes,
        "word/footnotes.xml": fn_bytes,
    })
    assert len(chgs) == 3
    assert chgs[0]["change_type"] == "replace"
    assert chgs[0]["before_text"] == "5%" and chgs[0]["after_text"] == "10%"
    assert chgs[1]["change_type"] == "insert"
    assert "控件新增违约金\n第二行" == chgs[1]["after_text"]
    assert chgs[2]["location"].startswith("word/footnotes.xml#p[1]")


def test_cli_comments_append_envelope_and_rel_type_dedup(
    tmp_path: Path, capsys
) -> None:
    """CLI comments append 输出标准 WordJobResult 信封并按 Relationship Type 去重。"""
    import json
    from docx_kit.sandbox_cli import main as cli_main

    src = tmp_path / "cli_src.docx"
    _make_docx(src, "<w:p><w:r><w:t>违约金按日万分之五计算</w:t></w:r></w:p>")
    out_dir = tmp_path / "cli_out"
    payload = json.dumps(
        [{"target_text": "违约金", "author": "法务", "text": "建议明确上限"}],
        ensure_ascii=False,
    )
    rc = cli_main([
        "comments",
        "append",
        str(src),
        "--out-dir",
        str(out_dir),
        "--comments",
        payload,
        "--envelope",
        "--job-id",
        "c-1",
    ])
    assert rc == 0
    env = json.loads(capsys.readouterr().out.strip())
    assert env["status"] == "ok"
    assert env["op"] == "comments_append"
    assert env["summary"]["appended_count"] == 1
    out_docx = out_dir / env["artifacts"][0]["filename"]
    assert out_docx.is_file()
    assert not list(out_dir.glob("*.tmp"))

    # 二次追加时不应重复写 Relationship
    out_dir2 = tmp_path / "cli_out2"
    rc2 = cli_main([
        "comments",
        "append",
        str(out_docx),
        "--out-dir",
        str(out_dir2),
        "--comments",
        payload,
        "--envelope",
    ])
    assert rc2 == 0
    env2 = json.loads(capsys.readouterr().out.strip())
    out_docx2 = out_dir2 / env2["artifacts"][0]["filename"]
    with zipfile.ZipFile(out_docx2, "r") as zf:
        rels_xml = zf.read("word/_rels/document.xml.rels").decode("utf-8")
    assert rels_xml.count("relationships/comments") == 1


def test_semantic_changes_whitespace_del_ins_normalized() -> None:
    """仅删除或插入空白时与相邻异类修订配对须归一化为 insert / delete 而非 replace。"""
    xml_bytes = (
        f'<w:document xmlns:w="{W_NS}"><w:body>'
        '<w:p>'
        '<w:del w:id="1" w:author="A"><w:r><w:delText xml:space="preserve"> </w:delText></w:r></w:del>'
        '<w:ins w:id="2" w:author="A"><w:r><w:t>新增条款30日</w:t></w:r></w:ins>'
        '</w:p>'
        '<w:p>'
        '<w:del w:id="3" w:author="A"><w:r><w:delText>删除违约金</w:delText></w:r></w:del>'
        '<w:ins w:id="4" w:author="A"><w:r><w:t xml:space="preserve">  </w:t></w:r></w:ins>'
        '</w:p>'
        '</w:body></w:document>'
    ).encode("utf-8")
    chgs = extract_semantic_changes({"word/document.xml": xml_bytes})
    assert len(chgs) == 2
    assert chgs[0]["change_type"] == "insert"
    assert chgs[0]["after_text"] == "新增条款30日"
    assert chgs[1]["change_type"] == "delete"
    assert chgs[1]["before_text"] == "删除违约金"


def test_append_comments_exact_range_and_unmatched_warning(tmp_path: Path) -> None:
    """精确子串范围批注（单 run 与跨普通 run 拆分保留格式）及未命中目标产生告警 finding。"""
    src = tmp_path / "span.docx"
    _make_docx(
        src,
        '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>合同违约金为50万元整</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>付款期限</w:t></w:r><w:r><w:t>为30个工作日</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>备注</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>补充说明</w:t></w:r></w:p>',
    )
    out_dir = tmp_path / "span_out"
    res = append_native_comments(
        src,
        out_dir,
        [
            {"target_text": "50万元", "author": "甲律师", "text": "核对金额上限"},
            {"target_text": "期限为30个", "author": "乙律师", "text": "缩短至15日"},
            {"target_text": "备注\t补充说明", "author": "丙律师", "text": "确认制表符定位"},
            {"target_text": "原文中不存在的词", "author": "丁律师", "text": "兜底告警校验"},
        ],
    )
    assert res.status == "ok"
    assert res.summary["appended_count"] == 4
    assert res.summary["fallback_count"] == 1
    cmts = res.summary["comments"]
    assert cmts[0]["matched"] is True and cmts[0]["range_scoped"] is True
    assert cmts[1]["matched"] is True and cmts[1]["range_scoped"] is True
    assert cmts[2]["matched"] is True and cmts[2]["paragraph_index"] == 2
    assert cmts[3]["matched"] is False and cmts[3]["match_mode"] == "fallback_first_para"
    assert any(f.code == "COMMENT_TARGET_NOT_FOUND" for f in res.findings)

    out_docx = out_dir / res.artifacts[0].filename
    with zipfile.ZipFile(out_docx, "r") as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8")
    root = etree.fromstring(doc_xml.encode("utf-8"))
    ns = {"w": W_NS}
    paras = root.findall(".//w:body/w:p", ns)
    # 首段精确包裹“50万元”且保留前段加粗格式
    p0_children = list(paras[0])
    start_idx = next(i for i, e in enumerate(p0_children) if e.tag.endswith("commentRangeStart") and e.attrib.get(f"{{{W_NS}}}id") == "1")
    end_idx = next(i for i, e in enumerate(p0_children) if e.tag.endswith("commentRangeEnd") and e.attrib.get(f"{{{W_NS}}}id") == "1")
    scoped_text = "".join(t.text or "" for ch in p0_children[start_idx:end_idx] for t in ch.findall(".//w:t", ns))
    assert scoped_text == "50万元"
    # 第二段跨 run 精确包裹“期限为30个”
    p1_children = list(paras[1])
    s1 = next(i for i, e in enumerate(p1_children) if e.tag.endswith("commentRangeStart") and e.attrib.get(f"{{{W_NS}}}id") == "2")
    e1 = next(i for i, e in enumerate(p1_children) if e.tag.endswith("commentRangeEnd") and e.attrib.get(f"{{{W_NS}}}id") == "2")
    scoped_text1 = "".join(t.text or "" for ch in p1_children[s1:e1] for t in ch.findall(".//w:t", ns))
    assert scoped_text1 == "期限为30个"
