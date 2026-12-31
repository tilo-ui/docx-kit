# Changelog

本文件记录 `tilo-docx-kit` 对外可见的变更。结构参考 Keep a Changelog，版本遵循 SemVer。

约定：

- 破坏性变更须递增主版本号，或在过渡期保留旧入口别名并注明计划移除版本。
- 发布至公网 PyPI 前须补齐对应版本段落，严禁同版本号覆盖重发。

## [0.0.3.1] - 2026-12-31

### 修复与优化

- **差异对比与风险分级**（`docx_kit.docx_diff`、`docx_kit._word_semantics`）：修复相对 `rels` 归一化问题，并接入表格差异风险分级与批注建议输出。
- **原生批注锚定**（`docx_kit.docx_comments`）：优化 `target_text` 锚定与 run 范围包裹稳定性。

### Demo 与文档

- **交互式 Demo 更新**：同步 `v0.0.2`～`v0.0.3.1` 新增能力（差异风险分级与建议批注、原生批注追加与 CLI 示例、标准版式样板生成与双模式特征提取），重新生成 `demo-data.json` 与真实示例产物，并新增零依赖中英文双语切换。

## [0.0.3] - 2026-12-31

### 新增

- **原生批注追加与语义层**（`docx_kit.docx_comments`、`docx_kit._word_semantics`）：支持向 `.docx` 追加原生批注及 CLI 调用，并通过 `tilo_export.docx_comments` 兼容别名同步暴露。

### 修复与优化

- **差异对比与修订处理**：优化 `docx_diff` 结构对齐与 `docx_revisions` 修订语义归并。
- **批量查找替换**：修复合并单元格与跨段保护问题，并改为流式 ZIP 计数。

## [0.0.2] - 2026-12-26

### 新增

- **标准版式样板与双模式特征提取**（`docx_kit.template_style_profile`）：支持生成标准样板、双模式提取 `.docx`/`.dotx` 版式特征及套版强制覆盖，并在 `docx_kit` 顶层重导出（`tilo_export.template_style_profile` 同步通过兼容别名暴露）。
- **`docx_inspector` 增强**：模板体检链路支持调用 `extract_template_style_profile`。

## [0.0.1] - 2026-12-26

### 首发公开版本

- **包名与仓库**：PyPI 发行包名 `tilo-docx-kit`（主模块 `docx_kit`、主 CLI `docx-kit`），开源仓库 `https://github.com/tilo-ui/docx-kit`，采用 MIT 许可证。
- **核心排版与转换能力**：
  - `DocxBuilder` / `LegalDocxBuilder`：统一 Word 样式注入、底稿模式（`base_docx`）与 10 类法律文种预设。
  - `parse_markdown_to_docx` / `parse_judicial_markdown_to_docx` / `parse_json_to_docx` / `parse_html_to_docx`：支持 Markdown、司法公文、TipTap JSON 与富文本 HTML（含 `colspan` / `rowspan` 合并与无框签署表）直转 `.docx`。
  - `docx_to_html`：`.docx` 反向解析为可编辑 HTML 与块映射（完整保留 `colspan` 邻格文本与单元格对齐）。
  - `allocate_column_widths` / `layout_table_widths`：按内容密度自适应表格列宽。
- **文档质检与安全工具链**：
  - `inspect_template_docx`：模板静态体检、字体白名单与可选 LibreOffice 渲染层检查。
  - `run_batch_replace`：两阶段（Dry-Run `plan_token` → Apply）批量查找替换，默认对 8 类高风险 OOXML 对象执行 Fail-Closed 保护。
  - `inspect_revisions` / `resolve_revisions` / `diff_docx` / `diagnose_docx`：原生修订定稿、双文档结构差异对比、损坏文档五层取证与有界抢救。
- **零私有依赖**：运行时仅依赖公网包 `python-docx>=1.1.0`、`pydantic>=2.0.0`、`lxml>=5.0.0`；内置 `docx_kit.word_ops_types` 与纯标准库 `_html_parser`。
- **向后兼容**：过渡期保留 `tilo_export` 模块兼容别名（同一模块对象）与 `tilo-export` CLI 别名。
- **介绍页与 CI/CD**：新增基于 Vite + React + `@tilo-ui/content-kit` 的 `demo/` 在线示例站，并配置 GitHub Pages、CI 与 PyPI Trusted Publishing workflows。
