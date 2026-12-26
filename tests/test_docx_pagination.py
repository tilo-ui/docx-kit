"""test_docx_pagination — 原生页码域、首页不同协同与 TOC 域单测（Phase 2）"""
from docx import Document
from docx.oxml.ns import qn

from docx_kit.docx_pagination import (
    apply_different_first_page,
    enable_update_fields,
    inject_page_number_fields,
    insert_native_toc,
)
from docx_kit.template_config import DocumentTemplateConfig


def _instr_texts(element):
    return [item.text or "" for item in element.iter(qn("w:instrText"))]


def _field_types(element):
    return [item.get(qn("w:fldCharType")) for item in element.iter(qn("w:fldChar"))]


def _footer_paragraph(doc):
    return doc.sections[0].footer.paragraphs[0]


def test_inject_page_number_fields_chinese_full():
    doc = Document()
    paragraph = _footer_paragraph(doc)

    inject_page_number_fields(paragraph, DocumentTemplateConfig())

    instructions = _instr_texts(paragraph._p)
    assert any("PAGE" in text and "NUMPAGES" not in text for text in instructions)
    assert any("NUMPAGES" in text for text in instructions)
    assert _field_types(paragraph._p) == ["begin", "separate", "end", "begin", "separate", "end"]
    text = paragraph.text
    assert "第" in text and "页 共" in text
    assert paragraph.alignment is not None


def test_inject_page_number_fields_simple_slash():
    doc = Document()
    paragraph = _footer_paragraph(doc)

    inject_page_number_fields(paragraph, DocumentTemplateConfig(), page_number_format="simple_slash")

    instructions = _instr_texts(paragraph._p)
    assert any("NUMPAGES" in text for text in instructions)
    assert "/" in paragraph.text
    assert len(_field_types(paragraph._p)) == 6


def test_inject_page_number_fields_number_only():
    doc = Document()
    paragraph = _footer_paragraph(doc)

    inject_page_number_fields(paragraph, {"pageNumberFormat": "number_only"})

    instructions = _instr_texts(paragraph._p)
    assert len(instructions) == 1
    assert "NUMPAGES" not in instructions[0]
    assert len(_field_types(paragraph._p)) == 3


def test_inject_page_number_fields_unknown_format_falls_back():
    doc = Document()
    paragraph = _footer_paragraph(doc)

    inject_page_number_fields(paragraph, DocumentTemplateConfig(), page_number_format="unsupported")

    assert any("NUMPAGES" in text for text in _instr_texts(paragraph._p))


def test_apply_different_first_page_copies_brand_header_and_blanks_footer():
    doc = Document()
    section = doc.sections[0]
    section.header.paragraphs[0].add_run("某某律师事务所")

    apply_different_first_page(doc, {"header_right": "某某律师事务所", "showPageNumberOnFirstPage": False})

    assert section.different_first_page_header_footer is True
    assert section.first_page_footer.paragraphs[0].text == ""
    assert "某某律师事务所" in section.first_page_header.paragraphs[0].text


def test_apply_different_first_page_without_brand_leaves_header_blank():
    doc = Document()
    section = doc.sections[0]
    section.header.paragraphs[0].add_run("系统默认页眉")

    apply_different_first_page(doc, DocumentTemplateConfig(show_page_number_on_first_page=False))

    assert section.different_first_page_header_footer is True
    assert section.first_page_header.paragraphs[0].text == ""


def test_apply_different_first_page_disabled_keeps_single_page_mode():
    doc = Document()
    section = doc.sections[0]

    apply_different_first_page(doc, DocumentTemplateConfig(show_page_number_on_first_page=True))

    assert section.different_first_page_header_footer is False


def test_insert_native_toc_writes_field_and_update_fields():
    doc = Document()

    insert_native_toc(doc, levels="1-3")

    instructions = [text for paragraph in doc.paragraphs for text in _instr_texts(paragraph._p)]
    assert any('TOC \\o "1-3"' in text for text in instructions)
    update_fields = doc.settings.element.find(qn("w:updateFields"))
    assert update_fields is not None
    assert update_fields.get(qn("w:val")) == "true"


def test_insert_native_toc_invalid_levels_falls_back():
    doc = Document()

    insert_native_toc(doc, levels="1-2-3")

    instructions = [text for paragraph in doc.paragraphs for text in _instr_texts(paragraph._p)]
    assert any('TOC \\o "1-2"' in text for text in instructions)


def test_enable_update_fields_is_idempotent():
    doc = Document()

    enable_update_fields(doc)
    enable_update_fields(doc)

    settings = doc.settings.element
    assert len(settings.findall(qn("w:updateFields"))) == 1
    assert settings.find(qn("w:updateFields")).get(qn("w:val")) == "true"
