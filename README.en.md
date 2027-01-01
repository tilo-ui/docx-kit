<div align="center">

# tilo-docx-kit

[简体中文](README.md) | **English**

[![PyPI](https://img.shields.io/pypi/v/tilo-docx-kit.svg)](https://pypi.org/project/tilo-docx-kit/)
[![Python](https://img.shields.io/pypi/pyversions/tilo-docx-kit.svg)](https://pypi.org/project/tilo-docx-kit/)
[![CI](https://github.com/tilo-ui/docx-kit/actions/workflows/ci.yml/badge.svg)](https://github.com/tilo-ui/docx-kit/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-f5b92f.svg)](LICENSE)
[![Demo](https://img.shields.io/badge/Demo-GitHub%20Pages-1f2937.svg)](https://tilo-ui.github.io/docx-kit/)

Python Word / DOCX generation, layout, and inspection toolkit

[Website](https://tilo.work) · [GitHub](https://github.com/tilo-ui/docx-kit) · [PyPI](https://pypi.org/project/tilo-docx-kit/) · [Live Demo](https://tilo-ui.github.io/docx-kit/) · [Changelog](CHANGELOG.md)

</div>

Sister open-source project to [`@tilo-ui/content-kit`](https://github.com/tilo-ui/content-kit): `@tilo-ui/content-kit` handles frontend content rendering and editing, while `tilo-docx-kit` handles Python Word document generation, template inspection, revisions, comments, and diffing.

## Features

- **DocxBuilder**: Unified Word style injection facade with presets for official documents, law firm letters, general reports, and 10 legal document genres.
- **DocxTableLayout**: Content-density-driven adaptive table column width allocation with line-wrap protection.
- **DocxMarkdownParser / DocxJudicialParser**: High-fidelity Markdown and judicial document conversion to Word paragraphs and tables.
- **DocxTipTapParser / parse_html_to_docx**: Bidirectional TipTap JSON and rich HTML conversion using a built-in stdlib HTML parser (supports `colspan` / `rowspan` merges and borderless signature tables).
- **Template Style Profile**: Dual-mode starter template generation, style feature extraction, and forced style override (`template_style_profile`).
- **Inspection / Batch Replace / Revisions / Native Comments / Diff / Forensics**: Streaming ZIP safety checks, XXE protection, risk grading with comment suggestions, and a unified `WordJobResult` envelope.

## Installation

```bash
pip install tilo-docx-kit
```

> Only public dependencies (`python-docx`, `pydantic`, `lxml`) are required. Legacy `tilo_export` module aliases and the `tilo-export` CLI remain available during the transition period.

## Quick Start

```python
from docx import Document
from docx_kit import DocxBuilder, parse_markdown_to_docx

doc = Document()
DocxBuilder.setup_styles(doc, {"primary_color": "1A365D"})
parse_markdown_to_docx("# Complaint\n\nFacts and Grounds...", doc)
doc.save("complaint.docx")
```

## Base DOCX Template (`base_docx`)

Pass `base_docx` to use an existing DOCX file as the base template, preserving its styles, page setup, headers/footers, and final section properties. By default, existing body content is cleared before writing new content while the source file remains read-only:

```python
from docx_kit import LegalDocxBuilder

builder = LegalDocxBuilder.from_sandbox(
    genre="complaint",
    base_docx="./templates/complaint_template.docx",
    clear_body=True,  # Pass False to keep existing body content
)
builder.add_title("Civil Complaint")
builder.add_body("...")
builder.save("./outputs/doc_r1.docx")
```

CLI usage:

```bash
docx-kit render input.md --out output.docx --genre complaint \
  --base-docx ./templates/complaint_template.docx
```

## Interactive Demo

Live site: [tilo-ui.github.io/docx-kit](https://tilo-ui.github.io/docx-kit/) (Chinese/English switcher, real `.docx` sample downloads, and round-trip previews).

[`demo/`](demo/) provides an interactive showcase built with Vite, React, and [`@tilo-ui/content-kit`](https://github.com/tilo-ui/content-kit) (rendering `README.md` / `README.en.md`, `diff_report.md`, and sample Markdown with `MarkdownContent`, alongside round-trip `.docx` previews):

```bash
python3 demo/build_demo.py
cd demo && pnpm install && pnpm dev
```

---

<div align="center">

[MIT](LICENSE) © 2026 [Tilo Work](https://tilo.work)

</div>
