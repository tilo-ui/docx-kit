#!/usr/bin/env python3
"""build_demo.py — 一键运行 docx-kit 核心链路并生成介绍页所需数据与真实样本。

特点：
  1. 仅依赖 `docx-kit` 自身与 Python 标准库，无任何内部私有包或 Node 依赖；
  2. 所有示例数据均为虚构通用文案，真实调用 SDK 生成 `.docx` 样本、往返 HTML 预览、
     模板体检 `WordJobResult`、两阶段批量替换结果与双文档差异对比报告；
  3. 输出 `demo/public/outputs/`（供静态站下载）与 `demo/src/data/demo-data.json`
     （供 Vite + React + `@tilo-ui/content-kit` 静态介绍页渲染）。

用法::

    python3 demo/build_demo.py
"""

from __future__ import annotations

import json
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

DEMO_DIR = Path(__file__).resolve().parent
SDK_ROOT = DEMO_DIR.parent
SDK_SRC = SDK_ROOT / "src"
PUBLIC_DIR = DEMO_DIR / "public"
OUTPUT_DIR = PUBLIC_DIR / "outputs"
DATA_DIR = DEMO_DIR / "src" / "data"

if str(SDK_SRC) not in sys.path:
    sys.path.insert(0, str(SDK_SRC))

from docx import Document  # noqa: E402

from docx_kit import (  # noqa: E402
    STARTER_TEMPLATE_FILENAME,
    __version__,
    allocate_column_widths,
    analyze_column_densities,
    append_native_comments,
    build_starter_template_docx,
    extract_template_style_profile,
    parse_html_to_docx,
    parse_judicial_markdown_to_docx,
)
from docx_kit.docx_batch_replace import run_batch_replace  # noqa: E402
from docx_kit.docx_diff import diff_docx  # noqa: E402
from docx_kit.docx_inspector import inspect_template_docx  # noqa: E402
from docx_kit.docx_to_html import docx_to_html  # noqa: E402
from docx_kit.genre_profiles import (  # noqa: E402
    GENRE_FEATURES,
    GENRE_PRESETS,
    DocGenre,
)
from docx_kit.word_ops_types import ReplaceRule  # noqa: E402

SAMPLE_COMPLAINT_MD = """# 民事起诉状

**原告**：甲科技有限公司，住所地：示例市高新区创新大道 1 号。
法定代表人：张某，执行董事。

**被告**：乙商贸有限公司，住所地：示例市中心区商务路 88 号。
法定代表人：李某，总经理。

## 诉讼请求

1. 判令被告向原告支付货款本金人民币 320,000.00 元；
2. 判令被告支付逾期付款违约金（按合同约定标准计算至实际付清之日止）；
3. 本案诉讼费用由被告承担。

## 事实与理由

2025 年 6 月 10 日，原告与被告签订《设备采购合同》（合同编号：DEMO-2025-001），约定原告向被告供应智能办公终端一批，合同总价人民币 320,000.00 元。原告已按约交付全部货物并通过验收。

截至起诉之日，经原告多次催收，被告仍未支付上述款项，已构成违约。为维护原告合法权益，特向贵院提起诉讼，请依法判如所请。

## 证据清单

| 序号 | 证据名称 | 证明目的 | 页码 |
| --- | --- | --- | --- |
| 1 | 《设备采购合同》 | 证明双方买卖合同关系及付款约定 | 1-4 |
| 2 | 货物签收单与验收记录 | 证明原告已全面履行交货义务 | 5-6 |
| 3 | 催款函及送达回执 | 证明原告已履行催告义务 | 7-8 |

此致
示例市高新区人民法院

具状人：甲科技有限公司
2026 年 12 月 26 日
"""

SAMPLE_CONTRACT_HTML = """
<h1>软件服务采购报价单（示例）</h1>
<p style="text-align: center;">合同编号：<strong>DEMO-2026-019</strong>｜适用主体：甲科技有限公司</p>
<h2>一、报价明细（支持 colspan / rowspan 合并单元格）</h2>
<table>
  <thead>
    <tr>
      <th>模块分类</th>
      <th>服务内容</th>
      <th>交付周期</th>
      <th>金额（元）</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td rowspan="2">基础部署</td>
      <td>文档排版引擎标准授权（含 10 类文种预设）</td>
      <td>3 个工作日</td>
      <td>80,000</td>
    </tr>
    <tr>
      <td>表格列宽自适应与合并单元格适配</td>
      <td>2 个工作日</td>
      <td>40,000</td>
    </tr>
    <tr>
      <td>质检工具链</td>
      <td>模板体检、批量替换与双文档差异对比</td>
      <td>5 个工作日</td>
      <td>60,000</td>
    </tr>
    <tr>
      <td colspan="3" style="text-align: right;"><strong>含税合计（人民币）</strong></td>
      <td><strong>180,000</strong></td>
    </tr>
  </tbody>
</table>
<h2>二、签署确认（无框表格示例）</h2>
<table data-borderless="true">
  <tbody>
    <tr>
      <td><p>甲方：甲科技有限公司</p><p>授权代表：____________</p></td>
      <td><p>乙方：乙商贸有限公司</p><p>授权代表：____________</p></td>
    </tr>
  </tbody>
</table>
"""

TABLE_LAYOUT_SAMPLE = [
    ["序号", "证据名称", "证明目的", "页码"],
    [
        "1",
        "《设备采购合同》",
        "证明双方买卖合同关系、价款标准及逾期违约责任约定",
        "1-4",
    ],
    [
        "2",
        "货物签收单与验收记录",
        "证明原告已于约定日期前交付全部设备且验收合格",
        "5-6",
    ],
    ["3", "催款函及快递送达回执", "证明原告多次书面催告后被告仍未履行付款义务", "7-8"],
]

GENRE_LABELS: dict[str, str] = {
    "complaint": "起诉状",
    "appeal": "上诉状",
    "defense": "答辩状",
    "procedural": "程序性申请书",
    "contract": "合同 / 协议",
    "legal_opinion": "法律意见 / 代理词",
    "letter": "律师函 / 催告函",
    "review_opinion": "审查意见",
    "evidence_catalog": "证据目录",
    "general": "通用文书",
}

SEGMENT_COLORS = ["#18181b", "#3f3f46", "#52525b", "#b45309"]

SNIPPETS: dict[str, str] = {
    "markdown": """from docx import Document
from docx_kit import parse_judicial_markdown_to_docx

doc = Document()
parse_judicial_markdown_to_docx(doc, markdown_text)
doc.save("complaint_judicial.docx")""",
    "html": """from docx import Document
from docx_kit import parse_html_to_docx

# 内置纯标准库 HTML 解析器，无需安装任何私有包
doc = Document()
parse_html_to_docx(doc, html_with_merged_table, doc_genre="contract")
doc.save("contract_merged_table.docx")""",
    "replace": """from docx_kit.docx_batch_replace import run_batch_replace
from docx_kit.word_ops_types import ReplaceRule

rules = [
    ReplaceRule(rule_id="r1", find="甲科技有限公司", replace="丙数字科技有限公司"),
    ReplaceRule(rule_id="r2", find="180,000", replace="198,000"),
]
# 阶段一：Dry-Run 生成 plan_token，不写文件（contract 含目录域，显式跳过 fields）
plan = run_batch_replace(["contract.docx"], rules, apply=False, skip_object_kinds=("fields",))
# 阶段二：校验 plan_token 后生成替换副本（原件只读）
result = run_batch_replace(
    ["contract.docx"],
    rules,
    apply=True,
    plan_token=plan.plan_token,
    skip_object_kinds=("fields",),
    out_dir="./replaced",
)""",
    "diff": """from docx_kit.docx_diff import diff_docx

result = diff_docx("contract_v1.docx", "contract_v2.docx", out_dir="./diff")
# summary 内含 risk_counts（高/中/低风险统计）与 suggested_comment_actions（批注建议）
print(result.summary["risk_counts"])
print(result.summary["suggested_comment_actions"])""",
    "comments": """from docx_kit import append_native_comments

# 可直接消费 diff_docx 输出的 suggested_comment_actions，在隔离副本中精确锚定写入批注
result = append_native_comments(
    "contract_v2.docx",
    "./commented",
    [
        {"target_text": "198,000", "author": "法务审核", "text": "合同含税合计由 180,000 改为 198,000，请复核加总。"},
        {"target_text": "丙数字科技有限公司", "author": "法务审核", "text": "签约主体已变更，请核验开票信息与印章。"},
    ],
    job_id="demo-comments",
    executor="local_client",
)""",
    "comments_cli": """docx-kit comments append contract_v2.docx \\
  --out-dir ./commented \\
  --comments '[{"target_text":"198,000","author":"法务审核","text":"请复核总价变更"}]' \\
  --envelope""",
    "template": """from pathlib import Path
from docx import Document
from docx_kit import (
    STARTER_TEMPLATE_FILENAME,
    apply_style_profile_to_document,
    build_starter_template_docx,
    extract_template_style_profile,
)

# 1. 生成内置锚点的标准版式样板（用户仅调整格式后上传）
Path(STARTER_TEMPLATE_FILENAME).write_bytes(build_starter_template_docx())

# 2. 双模式提取版式特征（starter_anchor 锚点模式 / heuristic 通用识别模式）
profile = extract_template_style_profile(STARTER_TEMPLATE_FILENAME)

# 3. 套版强制覆盖到目标 Document
doc = Document("draft.docx")
apply_style_profile_to_document(doc, profile)""",
    "inspect": """from docx_kit.docx_inspector import inspect_template_docx

report = inspect_template_docx("complaint_judicial.docx", genre="complaint")
print(report.status, len(report.findings))""",
}


def _fmt_size(byte_size: int) -> str:
    return f"{byte_size / 1024:.1f} KB"


def _build_genres() -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    for genre in DocGenre:
        key = genre.value
        preset = GENRE_PRESETS.get(key, {})
        feat = GENRE_FEATURES.get(key, {})
        margins = (
            f"{preset['margin_top_mm']} / {preset['margin_bottom_mm']} / "
            f"{preset['margin_left_mm']} / {preset['margin_right_mm']} mm"
            if "margin_top_mm" in preset
            else "继承默认"
        )
        items.append({
            "key": key,
            "label": GENRE_LABELS.get(key, key),
            "font": str(preset.get("font_family", "继承默认")),
            "body_pt": (
                f"{preset['body_font_size_pt']} pt"
                if "body_font_size_pt" in preset
                else "继承默认"
            ),
            "line_spacing": (
                str(preset["line_spacing"]) if "line_spacing" in preset else "继承默认"
            ),
            "margins": margins,
            "include_toc": bool(feat.get("include_toc")),
            "borderless_signature": bool(feat.get("borderless_signature")),
        })
    return items


def _build_artifacts() -> dict[str, Any]:
    """运行 docx-kit 核心链路并生成全部真实示例文件与数据快照。"""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    # 1. 司法公文 Markdown → DOCX
    complaint_path = OUTPUT_DIR / "complaint_judicial.docx"
    complaint_doc = Document()
    parse_judicial_markdown_to_docx(complaint_doc, SAMPLE_COMPLAINT_MD)
    complaint_doc.save(str(complaint_path))
    complaint_html = docx_to_html(complaint_path).html

    # 2. 富文本 HTML（含合并单元格 + 无框签署表）→ DOCX
    contract_path = OUTPUT_DIR / "contract_merged_table.docx"
    contract_doc = Document()
    parse_html_to_docx(
        contract_doc,
        SAMPLE_CONTRACT_HTML,
        doc_genre="contract",
    )
    contract_doc.save(str(contract_path))
    contract_preview_html = docx_to_html(contract_path).html

    # 3. 模板静态体检
    inspect_res = inspect_template_docx(
        complaint_path,
        job_id="demo-template-check",
        genre="complaint",
        render_pdf=False,
        executor="local_client",
    )

    # 4. 两阶段批量替换（先 dry-run 拿 plan_token，再 apply 产出新副本）
    # 说明：contract 文种默认包含 Word 目录域，此处显式传 skip_object_kinds=("fields",)
    # 放行非域正文替换，同时保留对修订/批注/页眉页脚等高风险对象的 Fail-Closed 保护。
    rules = [
        ReplaceRule(rule_id="r1", find="甲科技有限公司", replace="丙数字科技有限公司"),
        ReplaceRule(rule_id="r2", find="180,000", replace="198,000"),
    ]
    dry_run_res = run_batch_replace(
        [contract_path],
        rules,
        apply=False,
        skip_object_kinds=("fields",),
        job_id="demo-replace-dry-run",
        executor="local_client",
    )
    replace_out_dir = OUTPUT_DIR / "replaced"
    replace_out_dir.mkdir(parents=True, exist_ok=True)
    apply_res = run_batch_replace(
        [contract_path],
        rules,
        apply=True,
        plan_token=dry_run_res.plan_token,
        skip_object_kinds=("fields",),
        out_dir=replace_out_dir,
        job_id="demo-replace-apply",
        executor="local_client",
    )
    replaced_path = contract_path
    if apply_res.artifacts:
        candidate = replace_out_dir / apply_res.artifacts[0].filename
        if candidate.is_file():
            replaced_path = candidate

    # 5. 双文档结构与文本差异对比（含段落/表格风险分级与建议批注动作）
    diff_out_dir = OUTPUT_DIR / "diff"
    diff_out_dir.mkdir(parents=True, exist_ok=True)
    diff_res = diff_docx(
        contract_path,
        replaced_path,
        out_dir=diff_out_dir,
        render_pdf=False,
        job_id="demo-diff",
        executor="local_client",
    )
    diff_md_text = ""
    for art in diff_res.artifacts:
        if art.filename.endswith(".md"):
            diff_md_text = (diff_out_dir / art.filename).read_text(encoding="utf-8")
            break
    diff_risk_counts = dict(diff_res.summary.get("risk_counts") or {"high": 0, "medium": 0, "low": 0})
    diff_suggested_actions = list(diff_res.summary.get("suggested_comment_actions") or [])

    # 6. 原生 Word 批注追加（直接复用 diff_docx 产出的批注建议 + 1 条主体变更审核批注）
    comment_items: list[dict[str, str]] = []
    for action in diff_suggested_actions:
        if isinstance(action, dict) and action.get("comment"):
            comment_items.append({
                "target_text": str(action.get("target_text") or ""),
                "author": "法务审核",
                "text": str(action.get("comment") or ""),
            })
    comment_items.append({
        "target_text": "丙数字科技有限公司",
        "author": "法务审核",
        "text": "签约主体名称已由「甲科技有限公司」变更为「丙数字科技有限公司」，请同步核验开票信息与印章。",
    })
    comments_out_dir = OUTPUT_DIR / "commented"
    comments_out_dir.mkdir(parents=True, exist_ok=True)
    comments_res = append_native_comments(
        replaced_path,
        comments_out_dir,
        comment_items,
        job_id="demo-comments",
        executor="local_client",
    )
    commented_path: Path | None = None
    if comments_res.artifacts:
        candidate = comments_out_dir / comments_res.artifacts[0].filename
        if candidate.is_file():
            commented_path = candidate

    # 7. 标准版式样板生成与双模式版式特征提取
    starter_path = OUTPUT_DIR / STARTER_TEMPLATE_FILENAME
    starter_path.write_bytes(build_starter_template_docx())
    template_profile = extract_template_style_profile(starter_path)
    template_profile_json = json.dumps(template_profile, ensure_ascii=False, indent=2)
    profile_page = template_profile.get("page") or {}
    profile_styles = template_profile.get("styles") or {}
    template_profile_summary = {
        "extraction_mode": str(template_profile.get("extraction_mode") or ""),
        "is_starter_template": bool(template_profile.get("is_starter_template")),
        "schema_version": str(template_profile.get("schema_version") or ""),
        "page_size": f"{profile_page.get('width_mm', '-')} × {profile_page.get('height_mm', '-')} mm",
        "margins": (
            f"{profile_page.get('margin_top_mm', '-')} / {profile_page.get('margin_bottom_mm', '-')} / "
            f"{profile_page.get('margin_left_mm', '-')} / {profile_page.get('margin_right_mm', '-')} mm"
        ),
        "matched_anchor_count": len(template_profile.get("matched_anchors") or []),
        "missing_anchor_count": len(template_profile.get("missing_anchors") or []),
        "style_keys": list(profile_styles.keys()),
    }

    # 8. 自适应表格列宽算法真实计算
    densities, num_cols = analyze_column_densities(TABLE_LAYOUT_SAMPLE)
    max_width_in = 6.27  # A4 默认版心近似宽度（英寸）
    col_widths_in = allocate_column_widths(
        densities,
        num_cols,
        max_total_inches=max_width_in,
    )
    total_w = sum(col_widths_in) or 1.0
    colwidth_items = [
        {
            "header": TABLE_LAYOUT_SAMPLE[0][idx],
            "density": round(densities[idx], 1),
            "width_in": round(col_widths_in[idx], 2),
            "ratio_pct": round(col_widths_in[idx] / total_w * 100, 1),
            "color": SEGMENT_COLORS[idx % len(SEGMENT_COLORS)],
        }
        for idx in range(num_cols)
    ]

    inspect_json_str = json.dumps(
        inspect_res.model_dump(mode="json"), ensure_ascii=False, indent=2
    )
    inspect_report_path = OUTPUT_DIR / "inspect_report.json"
    inspect_report_path.write_text(inspect_json_str + "\n", encoding="utf-8")

    readme_path = SDK_ROOT / "README.md"
    readme_md = readme_path.read_text(encoding="utf-8") if readme_path.is_file() else ""
    readme_en_path = SDK_ROOT / "README.en.md"
    readme_en_md = readme_en_path.read_text(encoding="utf-8") if readme_en_path.is_file() else ""

    downloads = [
        {
            "title": "民事起诉状（司法公文版式）",
            "desc": "parse_judicial_markdown_to_docx 生成",
            "href": f"outputs/{complaint_path.name}",
            "size": _fmt_size(complaint_path.stat().st_size),
        },
        {
            "title": "采购报价单（合并单元格 + 无框签署）",
            "desc": "parse_html_to_docx 内置标准库解析生成",
            "href": f"outputs/{contract_path.name}",
            "size": _fmt_size(contract_path.stat().st_size),
        },
        {
            "title": "批量替换定稿副本",
            "desc": "两阶段 plan_token 校验后生成（原件只读）",
            "href": f"outputs/replaced/{replaced_path.name}",
            "size": _fmt_size(replaced_path.stat().st_size),
        },
        {
            "title": "模板体检 JSON 报告",
            "desc": "WordJobResult（word_ops.v1 严格 snake_case）",
            "href": "outputs/inspect_report.json",
            "size": _fmt_size(inspect_report_path.stat().st_size),
        },
        {
            "title": "标准版式样板（双模式锚点）",
            "desc": "build_starter_template_docx 生成，支持仅调格式回传",
            "href": f"outputs/{starter_path.name}",
            "size": _fmt_size(starter_path.stat().st_size),
        },
    ]
    if commented_path is not None:
        downloads.insert(
            3,
            {
                "title": "已批注合同副本（原生 Word 批注）",
                "desc": "append_native_comments 精确锚定写入（原件只读）",
                "href": f"outputs/commented/{commented_path.name}",
                "size": _fmt_size(commented_path.stat().st_size),
            },
        )

    return {
        "version": __version__,
        "built_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "readme_md": readme_md,
        "readme_en_md": readme_en_md,
        "sample_complaint_md": SAMPLE_COMPLAINT_MD.strip(),
        "sample_contract_html": SAMPLE_CONTRACT_HTML.strip(),
        "complaint_html": complaint_html,
        "contract_preview_html": contract_preview_html,
        "inspect_json": inspect_json_str,
        "replace_dry_run_json": json.dumps(
            dry_run_res.model_dump(mode="json"), ensure_ascii=False, indent=2
        ),
        "replace_apply_json": json.dumps(
            apply_res.model_dump(mode="json"), ensure_ascii=False, indent=2
        ),
        "diff_md": diff_md_text.strip(),
        "diff_json": json.dumps(
            diff_res.model_dump(mode="json"), ensure_ascii=False, indent=2
        ),
        "diff_risk_counts": diff_risk_counts,
        "diff_suggested_actions": diff_suggested_actions,
        "comments_json": json.dumps(
            comments_res.model_dump(mode="json"), ensure_ascii=False, indent=2
        ),
        "commented_href": (
            f"outputs/commented/{commented_path.name}" if commented_path is not None else ""
        ),
        "template_href": f"outputs/{starter_path.name}",
        "template_profile_json": template_profile_json,
        "template_profile_summary": template_profile_summary,
        "colwidth_items": colwidth_items,
        "genres": _build_genres(),
        "downloads": downloads,
        "snippets": SNIPPETS,
    }


def main() -> int:
    data = _build_artifacts()
    json_path = DATA_DIR / "demo-data.json"
    json_path.write_text(
        json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(f"✔ Demo 数据生成完成：{json_path}")
    print(f"✔ 示例产物目录：{OUTPUT_DIR}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
