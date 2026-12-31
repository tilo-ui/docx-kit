# docx-kit Demo（官方介绍页与在线示例）

本目录是 `docx-kit`（[github.com/tilo-ui/docx-kit](https://github.com/tilo-ui/docx-kit)）对外公开的交互式介绍页与真实示例生成器：

- **数据与 `.docx` 样本**：由纯 Python 脚本 `build_demo.py` 生成（仅依赖 `docx-kit` 与标准库），覆盖文种排版、HTML 合并表格、两阶段批量替换、差异风险分级、原生 Word 批注追加（`append_native_comments`）及标准版式样板提取（`template_style_profile`）。
- **中英文切换**：内置零依赖中英文 UI 切换（顶栏 `EN` / `中文` 按钮，自动读取 `?lang=en|zh`、`localStorage` 与浏览器语言）。
- **Markdown 渲染**：通过 `@tilo-ui/content-kit/markdown`（`MarkdownContent`）与 `@tilo-ui/content-kit/styles.css` 实时渲染 `README.md`、`diff_report.md` 与示例 `sample_complaint.md`；右侧 `.paper` 保留真实 `.docx` 反解预览。
- **视觉规范**：采用中性灰纸面双基底、1px 发丝线、克制品牌金 `#F5B92F`（≤5%）与官方 Logo 母版，并将语义变量统一映射至 `--tk-*`。

> `@tilo-ui/content-kit` 通过 `demo/.npmrc` 指向公开 registry（`https://npm.cnb.cool/tilo-work/tilo-npm-content-kit/-/packages/`），无需私有凭据，可直接安装构建。

## 本地运行与构建

```bash
# 1. 生成全部真实示例产物与 src/data/demo-data.json（在仓库根目录可执行 .venv/bin/python）
python3 demo/build_demo.py

# 2. 安装 Demo 依赖并开发 / 构建
cd demo
pnpm install
pnpm dev          # 本地预览
pnpm typecheck    # TS 类型检查
pnpm build        # 产出静态 dist/（含 outputs/*.docx 与 assets/）
```

## 部署

构建完成后将 `demo/dist/` 部署至 GitHub Pages 或任意静态托管平台即可。若挂在子路径下（如 `/docx-kit/`），构建时传入 `VITE_PAGES_BASE=/docx-kit/ pnpm build`。
