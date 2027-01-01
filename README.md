<div align="center">

# tilo-docx-kit

**简体中文** | [English](README.en.md)

[![PyPI](https://img.shields.io/pypi/v/tilo-docx-kit.svg)](https://pypi.org/project/tilo-docx-kit/)
[![Python](https://img.shields.io/pypi/pyversions/tilo-docx-kit.svg)](https://pypi.org/project/tilo-docx-kit/)
[![CI](https://github.com/tilo-ui/docx-kit/actions/workflows/ci.yml/badge.svg)](https://github.com/tilo-ui/docx-kit/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-f5b92f.svg)](LICENSE)
[![Demo](https://img.shields.io/badge/Demo-GitHub%20Pages-1f2937.svg)](https://tilo-ui.github.io/docx-kit/)

Python Word / DOCX 生成、排版与质检工具包

[官网](https://tilo.work) · [GitHub](https://github.com/tilo-ui/docx-kit) · [PyPI](https://pypi.org/project/tilo-docx-kit/) · [在线 Demo](https://tilo-ui.github.io/docx-kit/) · [更新日志](CHANGELOG.md)

</div>

与 [`@tilo-ui/content-kit`](https://github.com/tilo-ui/content-kit) 同系开源：一个面向前端内容渲染与编辑，一个面向 Python Word 文档生成、模板体检与批改对比。

## 功能特性

- **DocxBuilder**: 统一 Word 样式注入门面，支持红头公文、律所抬头发函、通用报告等多套排版模版。
- **DocxTableLayout**: 纯算法驱动的自适应表格列宽与自动换行保护算法。
- **DocxMarkdownParser / DocxJudicialParser**: 司法公文与标准 Markdown 向 Word 段落/表格的高保真转换引擎。
- **DocxTipTapParser / parse_html_to_docx**: TipTap JSON 与富文本 HTML 向 Word 的双向解析（内置纯标准库 HTML 解析器，支持 `colspan` / `rowspan` 合并与无框签署表）。
- **模板体检 / 批量替换 / 修订定稿 / 差异对比 / 取证诊断**: 内置流式 ZIP 安全防线、XXE 防护与统一 `WordJobResult` 信封。

## 安装

```bash
pip install tilo-docx-kit
```

> 仅依赖公网包（`python-docx`、`pydantic`、`lxml`），开箱可用。原 `tilo_export` 模块路径与 `tilo-export` CLI 在过渡期内保留向后兼容别名。

## 快速使用

```python
from docx import Document
from docx_kit import DocxBuilder, parse_markdown_to_docx

doc = Document()
DocxBuilder.setup_styles(doc, {"primary_color": "1A365D"})
parse_markdown_to_docx("# 起诉状\n\n事实与理由...", doc)
doc.save("起诉状.docx")
```

## 参考 DOCX 底稿（base_docx）

传入 `base_docx` 时以用户 DOCX 为底稿，保留其样式表、页面设置、页眉页脚与最终节属性；默认清空旧正文后写入新内容，原文件只读：

```python
from docx_kit import LegalDocxBuilder

builder = LegalDocxBuilder.from_sandbox(
    genre="complaint",
    base_docx="./templates/起诉状模板.docx",
    clear_body=True,  # 保留底稿原正文时传 False
)
builder.add_title("民事起诉状")
builder.add_body("...")
builder.save("./outputs/doc_r1.docx")
```

CLI 同步支持：

```bash
docx-kit render input.md --out output.docx --genre complaint \
  --base-docx ./templates/起诉状模板.docx
```

## 交互式 Demo 与介绍页

在线访问：[tilo-ui.github.io/docx-kit](https://tilo-ui.github.io/docx-kit/)（支持中英文切换、真实 `.docx` 样本下载与往返预览）。

[`demo/`](demo/) 提供基于 Vite + React + [`@tilo-ui/content-kit`](https://github.com/tilo-ui/content-kit) 的交互式介绍页（使用 `MarkdownContent` 渲染 `README.md`、`diff_report.md` 与样例 Markdown，并提供真实 `.docx` 下载与往返预览）：

```bash
python3 demo/build_demo.py
cd demo && pnpm install && pnpm dev
```

---

<div align="center">

[MIT](LICENSE) © 2026 [Tilo Work](https://tilo.work)

</div>
