"""损坏 Word 文档五层取证诊断与有界内容抢救单测。"""

from __future__ import annotations

import zipfile
from pathlib import Path

from docx import Document

from docx_kit.docx_forensics import diagnose_docx
from docx_kit.docx_template_norm import compute_file_sha256


def test_wrong_signature_detected_without_modifying_source(tmp_path: Path) -> None:
    fake = tmp_path / "renamed.docx"
    raw = b"%PDF-1.7\nfake pdf content"
    fake.write_bytes(raw)
    orig_sha = compute_file_sha256(fake)

    res = diagnose_docx(fake, tmp_path / "out", operator_user_id="u-1")
    assert res.status == "blocked"
    assert compute_file_sha256(fake) == orig_sha
    assert any(f.code == "WRONG_FILE_SIGNATURE" for f in res.findings)
    assert res.summary["detected_magic"] == "pdf"
    assert res.operator_user_id == "u-1"


def test_truncated_zip_central_dir_corrupt(tmp_path: Path) -> None:
    bad = tmp_path / "trunc.docx"
    bad.write_bytes(b"PK\x03\x04" + b"\x00" * 64)
    res = diagnose_docx(bad, tmp_path / "out")
    assert res.status == "blocked"
    assert any(f.code == "ZIP_CENTRAL_DIR_CORRUPT" for f in res.findings)


def test_malformed_document_xml_bounded_rescue_marks_incomplete(tmp_path: Path) -> None:
    src = tmp_path / "broken_xml.docx"
    d = Document()
    d.add_paragraph("初始文本")
    d.save(str(src))

    tmp = src.with_suffix(".tmp")
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            if info.filename == "word/document.xml":
                # 语法损坏但保留可抢救 w:t 文本
                zout.writestr(
                    info,
                    b'<?xml version="1.0"?><w:document><w:body><w:p><w:r><w:t>\xe5\x8f\xaf\xe6\x8a\xa2\xe6\x95\x91\xe6\xad\xa3\xe6\x96\x87</w:t></w:r></w:p><broken',
                )
            else:
                zout.writestr(info, zin.read(info.filename))
        zout.writestr("word/media/seal.png", b"\x89PNG\r\n\x1a\n1234")
    tmp.replace(src)
    orig_sha = compute_file_sha256(src)

    res = diagnose_docx(src, tmp_path / "out")
    assert compute_file_sha256(src) == orig_sha
    assert res.status == "ok"
    assert res.completeness == "partial_rescued"
    assert any(f.code == "CORE_XML_SYNTAX_ERROR" for f in res.findings)

    rescued = [a for a in res.artifacts if a.is_incomplete_rescue]
    assert len(rescued) >= 2
    assert all("_抢救件" in a.filename for a in rescued)
    assert all(len(a.missing_items) > 0 for a in rescued)
    md_text = (tmp_path / "out" / "broken_xml_抢救件.md").read_text(encoding="utf-8")
    assert "可抢救正文" in md_text


def test_xml_entity_expansion_does_not_expand(tmp_path: Path) -> None:
    """#13: parse_xml_safe 禁用实体扩展与网络访问，防 Billion Laughs / XXE。"""
    from docx_kit._word_ops_common import parse_xml_safe

    xxe = (
        b'<?xml version="1.0"?>'
        b'<!DOCTYPE foo [<!ENTITY lol "AAAAAA">]>'
        b'<root>&lol;</root>'
    )
    root = parse_xml_safe(xxe)
    assert root.text in (None, "")


def test_warning_broken_rel_does_not_create_rescue_copy(tmp_path: Path) -> None:
    """#30: 非关键断链 warning 不计入 missing_items，不把完好文书重建为 _抢救件.docx。"""
    src = tmp_path / "ok_with_stale_rel.docx"
    d = Document()
    d.add_paragraph("完好正文")
    d.save(str(src))
    tmp = src.with_suffix(".tmp")
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "word/_rels/document.xml.rels":
                text = data.decode("utf-8").replace(
                    "</Relationships>",
                    '<Relationship Id="rId999" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/missing.xml"/></Relationships>',
                )
                data = text.encode("utf-8")
            zout.writestr(info, data)
    tmp.replace(src)

    res = diagnose_docx(src, tmp_path / "diag_out", rescue_text=True, rescue_media=True, rebuild_docx=True)
    assert res.status == "ok"
    assert res.completeness == "complete"
    assert any(f.code == "RELS_BROKEN_TARGET" for f in res.findings)
    assert not any(a.filename.endswith("_抢救件.docx") for a in res.artifacts)


def test_regex_rescue_unescapes_xml_entities_and_truncated_zip(tmp_path: Path) -> None:
    """#22/#23: 正则抢救还原 XML 实体(&amp;/&lt;/&quot;)；尾部截断 ZIP 仍可经 local header 抢救前序段落。"""
    src = tmp_path / "entities_broken.docx"
    with zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
        zf.writestr(
            "word/document.xml",
            (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                '<w:body><w:p><w:r><w:t>甲方 &amp; 乙方 &lt;补充协议&gt; &quot;生效&quot;</w:t></w:r></w:p>'
                '<w:broken_unclosed>'
            ),
        )
    res = diagnose_docx(src, tmp_path / "out_ent", rescue_text=True, rescue_media=False, rebuild_docx=False)
    assert res.completeness == "partial_rescued"
    md_text = (tmp_path / "out_ent" / "entities_broken_抢救件.md").read_text(encoding="utf-8")
    assert '甲方 & 乙方 <补充协议> "生效"' in md_text
    assert "&amp;" not in md_text

    # 构造未压缩存储的 docx 后截断尾部（销毁中央目录）
    trunc_src = tmp_path / "truncated.docx"
    d = Document()
    d.add_paragraph("前序关键条款第一条")
    d.add_paragraph("第二条：金额一万元整")
    d.save(str(trunc_src))
    # 用 STORED 重建保证 word/document.xml 位于包前部，再截断尾部销毁中央目录
    stored_src = tmp_path / "stored_trunc.docx"
    with zipfile.ZipFile(trunc_src, "r") as zin, zipfile.ZipFile(stored_src, "w", zipfile.ZIP_STORED) as zout:
        doc_xml_data = zin.read("word/document.xml")
        zout.writestr("word/document.xml", doc_xml_data)
        for info in zin.infolist():
            if info.filename != "word/document.xml":
                zout.writestr(info, zin.read(info.filename))
    raw = stored_src.read_bytes()
    stored_src.write_bytes(raw[: int(len(raw) * 0.7)])

    res_trunc = diagnose_docx(stored_src, tmp_path / "out_trunc", rescue_text=True, rescue_media=False, rebuild_docx=True)
    assert res_trunc.completeness == "partial_rescued"
    assert any(f.code == "ZIP_CENTRAL_DIR_CORRUPT" for f in res_trunc.findings)
    trunc_md = (tmp_path / "out_trunc" / "stored_trunc_抢救件.md").read_text(encoding="utf-8")
    assert "前序关键条款第一条" in trunc_md


def test_healthy_docx_produces_no_rescue_artifacts(tmp_path: Path) -> None:
    """#10: 完全健康的 .docx 执行诊断不得产出任何 _抢救件 或虚假 missing_items。"""
    src = tmp_path / "healthy.docx"
    d = Document()
    d.add_paragraph("健康文档正文段落")
    d.save(str(src))

    res = diagnose_docx(src, tmp_path / "healthy_out", rescue_text=True, rescue_media=True, rebuild_docx=True)
    assert res.status == "ok"
    assert res.completeness == "complete"
    assert not any(a.is_incomplete_rescue or "_抢救件" in a.filename for a in res.artifacts)
    assert res.summary["missing_items"] == []
