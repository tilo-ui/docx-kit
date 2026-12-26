"""docx_kit.docx_diff — 双 Word 文档结构与文本差异对比内核。

约束：
  - 单文件 ≤ 50 MiB，单侧段落 ≤ 20,000（超出 `blocked/DIFF_PARAGRAPH_LIMIT`）；
  - 提取段落、表格行与节/页眉页脚元数据，输出 `.json` 与人读 `.md` 差异报告；
  - 无 LibreOffice 或 `render_pdf=False` 时 `degraded=True`，明确区分文本结构差异与页面视觉对比。
"""

from __future__ import annotations

import difflib
import json
from pathlib import Path
from typing import Any

from docx import Document

from .word_ops_types import (
    SourceDigest,
    WordArtifactMeta,
    WordFinding,
    WordJobResult,
)

from . import __version__
from ._word_ops_common import (
    build_source_digests,
    make_blocked_result,
    validate_input_file,
    validate_zip_safety,
)
from .docx_template_norm import compute_file_sha256

MAX_DIFF_PARAGRAPHS = 20000


def _extract_doc_snapshot(path: Path) -> dict[str, Any]:
    doc = Document(str(path))
    paragraphs = [(p.text or "").strip() for p in doc.paragraphs]
    tables: list[list[str]] = []
    for tbl in doc.tables:
        rows = [
            " | ".join((c.text or "").strip() for c in row.cells) for row in tbl.rows
        ]
        tables.append(rows)
    sections: list[dict[str, str]] = []
    for idx, sec in enumerate(doc.sections):
        hdr = " / ".join(
            (p.text or "").strip()
            for p in sec.header.paragraphs
            if (p.text or "").strip()
        )
        ftr = " / ".join(
            (p.text or "").strip()
            for p in sec.footer.paragraphs
            if (p.text or "").strip()
        )
        sections.append({"section": str(idx), "header": hdr, "footer": ftr})
    return {"paragraphs": paragraphs, "tables": tables, "sections": sections}


def _render_markdown_report(
    left_name: str,
    right_name: str,
    changes: list[dict[str, Any]],
    table_changes: list[dict[str, Any]],
    section_changes: list[dict[str, Any]],
    degraded: bool,
) -> str:
    lines = [
        f"# 双文档差异对比报告：{left_name} ↔ {right_name}",
        "",
        f"- 段落变更条目：{len(changes)}",
        f"- 表格结构/内容变更：{len(table_changes)}",
        f"- 节与页眉页脚变更：{len(section_changes)}",
    ]
    if degraded:
        lines.append(
            "- **版式提示**：未完成版式视觉对比（当前仅包含文本与结构级差异）。"
        )
    lines.append("")
    if not changes and not table_changes and not section_changes:
        lines.append("两份文档的段落、表格及页眉页脚结构完全一致。")
        return "\n".join(lines) + "\n"
    if changes:
        lines.append("## 一、段落差异")
        for item in changes[:200]:
            tag = item["op"]
            if tag == "replace":
                lines.append(
                    f"- **[修改]** L{item['left_index']} → R{item['right_index']}"
                )
                lines.append(f"  - 原文：{item['left_text']}")
                lines.append(f"  - 新文：{item['right_text']}")
            elif tag == "delete":
                lines.append(f"- **[删除]** L{item['left_index']}：{item['left_text']}")
            elif tag == "insert":
                lines.append(
                    f"- **[新增]** R{item['right_index']}：{item['right_text']}"
                )
        lines.append("")
    if table_changes:
        lines.append("## 二、表格差异")
        for item in table_changes[:100]:
            lines.append(f"- 表格 {item['table_index']}：{item['summary']}")
        lines.append("")
    if section_changes:
        lines.append("## 三、节与页眉页脚差异")
        for item in section_changes:
            lines.append(f"- 节 {item['section']}：{item['summary']}")
        lines.append("")
    return "\n".join(lines) + "\n"


def diff_docx(
    left_path: Path | str,
    right_path: Path | str,
    out_dir: Path | str,
    *,
    render_pdf: bool = False,
    job_id: str = "diff-cli",
    executor: str = "cloud_sandbox",
) -> WordJobResult:
    """执行两份 `.docx` 的文本与结构级差异对比，输出 `.json` 与 `.md` 报告。"""
    left = Path(left_path)
    right = Path(right_path)
    left_sha, err = validate_input_file(
        left, job_id=job_id, op="diff", executor=executor
    )
    if err is not None:
        return err
    right_sha, err = validate_input_file(
        right, job_id=job_id, op="diff", executor=executor
    )
    if err is not None:
        return err
    source_hashes, source_digests = build_source_digests([left_sha, right_sha])
    for idx, p in enumerate((left, right)):
        zip_err = validate_zip_safety(
            p,
            job_id=job_id,
            op="diff",
            executor=executor,
            source_hashes={f"input_{idx}": source_hashes[f"input_{idx}"]},
        )
        if zip_err is not None:
            return zip_err

    left_snap = _extract_doc_snapshot(left)
    right_snap = _extract_doc_snapshot(right)

    if (
        len(left_snap["paragraphs"]) > MAX_DIFF_PARAGRAPHS
        or len(right_snap["paragraphs"]) > MAX_DIFF_PARAGRAPHS
    ):
        return make_blocked_result(
            job_id=job_id,
            op="diff",
            executor=executor,
            source_hashes=source_hashes,
            source_digests=source_digests,
            error_code="DIFF_PARAGRAPH_LIMIT",
            error_message=f"单侧文档段落超过 {MAX_DIFF_PARAGRAPHS} 段上限，已拒绝全量对比",
        )

    sm = difflib.SequenceMatcher(
        a=left_snap["paragraphs"], b=right_snap["paragraphs"], autojunk=False
    )
    para_changes: list[dict[str, Any]] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        if tag == "replace":
            para_changes.append({
                "op": "replace",
                "left_index": i1 + 1,
                "right_index": j1 + 1,
                "left_text": "\n".join(left_snap["paragraphs"][i1:i2]),
                "right_text": "\n".join(right_snap["paragraphs"][j1:j2]),
            })
        elif tag == "delete":
            for idx in range(i1, i2):
                para_changes.append({
                    "op": "delete",
                    "left_index": idx + 1,
                    "right_index": None,
                    "left_text": left_snap["paragraphs"][idx],
                    "right_text": "",
                })
        elif tag == "insert":
            for idx in range(j1, j2):
                para_changes.append({
                    "op": "insert",
                    "left_index": None,
                    "right_index": idx + 1,
                    "left_text": "",
                    "right_text": right_snap["paragraphs"][idx],
                })

    table_changes: list[dict[str, Any]] = []
    max_tables = max(len(left_snap["tables"]), len(right_snap["tables"]))
    for t_idx in range(max_tables):
        lt = left_snap["tables"][t_idx] if t_idx < len(left_snap["tables"]) else None
        rt = right_snap["tables"][t_idx] if t_idx < len(right_snap["tables"]) else None
        if lt != rt:
            if lt is None:
                desc = f"右侧新增表格（{len(rt or [])} 行）"
            elif rt is None:
                desc = f"左侧表格被移除（{len(lt)} 行）"
            else:
                desc = f"表格内容或行数变化（左 {len(lt)} 行 → 右 {len(rt)} 行）"
            table_changes.append({"table_index": t_idx + 1, "summary": desc})

    section_changes: list[dict[str, Any]] = []
    max_secs = max(len(left_snap["sections"]), len(right_snap["sections"]))
    for s_idx in range(max_secs):
        ls = (
            left_snap["sections"][s_idx] if s_idx < len(left_snap["sections"]) else None
        )
        rs = (
            right_snap["sections"][s_idx]
            if s_idx < len(right_snap["sections"])
            else None
        )
        if ls != rs:
            section_changes.append({
                "section": s_idx + 1,
                "summary": f"左={ls} / 右={rs}",
            })

    executed_layers: list[str] = ["structure"]
    degraded = True
    findings: list[WordFinding] = []
    page_count_info: dict[str, Any] | None = None
    if render_pdf and executor != "local_client":
        from .sandbox_postprocess import count_pages

        lp = count_pages(left, out_dir=out_dir)
        rp = count_pages(right, out_dir=out_dir)
        if lp is not None and rp is not None:
            page_count_info = {
                "left_pages": lp,
                "right_pages": rp,
                "equal": lp == rp,
            }
            findings.append(
                WordFinding(
                    severity="info",
                    code="PAGE_COUNT_ONLY",
                    layer="render",
                    location=f"{left.name} vs {right.name}",
                    message=f"已完成 PDF 页数统计（左 {lp} 页 / 右 {rp} 页），尚未执行页面像素与版式视觉差异对比；页数一致不代表版式一致。",
                )
            )
        else:
            findings.append(
                WordFinding(
                    severity="warning",
                    code="PDF_RENDER_UNAVAILABLE",
                    layer="render",
                    location=f"{left.name} vs {right.name}",
                    message="未完成版式视觉对比（渲染组件不可用）",
                )
            )

    target_dir = Path(out_dir)
    target_dir.mkdir(parents=True, exist_ok=True)
    report_payload = {
        "left": {
            "filename": left.name,
            "sha256": left_sha,
            "paragraph_count": len(left_snap["paragraphs"]),
        },
        "right": {
            "filename": right.name,
            "sha256": right_sha,
            "paragraph_count": len(right_snap["paragraphs"]),
        },
        "paragraph_changes": para_changes,
        "table_changes": table_changes,
        "section_changes": section_changes,
        "page_count": page_count_info,
        "degraded": degraded,
        "tool_version": __version__,
    }
    json_path = target_dir / "diff_report.json"
    json_path.write_text(
        json.dumps(report_payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    md_text = _render_markdown_report(
        left.name, right.name, para_changes, table_changes, section_changes, degraded
    )
    md_path = target_dir / "diff_report.md"
    md_path.write_text(md_text, encoding="utf-8")

    return WordJobResult(
        job_id=job_id,
        op="diff",
        status="ok",
        completeness="complete",
        executor=executor,  # type: ignore[arg-type]
        executed_layers=executed_layers,  # type: ignore[arg-type]
        degraded=degraded,
        source_hashes={"input_0": left_sha, "input_1": right_sha},
        source_digests=[
            SourceDigest(input_index=0, ref_kind="local_path", sha256=left_sha),
            SourceDigest(input_index=1, ref_kind="local_path", sha256=right_sha),
        ],
        findings=findings,
        artifacts=[
            WordArtifactMeta(
                role="diff_report",
                filename="diff_report.json",
                sha256=compute_file_sha256(json_path),
                byte_size=json_path.stat().st_size,
            ),
            WordArtifactMeta(
                role="diff_report_markdown",
                filename="diff_report.md",
                sha256=compute_file_sha256(md_path),
                byte_size=md_path.stat().st_size,
            ),
        ],
        summary={
            "paragraph_change_count": len(para_changes),
            "table_change_count": len(table_changes),
            "section_change_count": len(section_changes),
            "is_identical": not (para_changes or table_changes or section_changes),
            "markdown_preview": md_text[:1500],
        },
        tool_version=__version__,
    )


__all__ = ["MAX_DIFF_PARAGRAPHS", "diff_docx"]
