"""
docx_kit.sandbox_cli — `tilo-export` 命令行入口（云端沙箱与桌面端本地轻沙箱共用）

子命令：
  - `inspect <docx>`：确定性质检，`--json` 保持旧输出形态；`--envelope` 输出 WordJobResult；
  - `template-check <docx|dotx>`：模板前置体检（.dotx 规范化、结构与字体白名单、可选渲染层）；
  - `replace <docx...>`：单/多文件批量查找替换（两阶段 Dry-Run / Apply + Fail-Closed）；
  - `revisions <inspect|resolve> <docx>`：原生修订与批注解析及受控定稿副本生成；
  - `diff <left_docx> <right_docx>`：双文档文本与结构差异对比；
  - `diagnose <file>`：损坏文档五层取证诊断与有界内容抢救；
  - `postprocess <docx>`：LibreOffice 字段刷新 + PDF 联产 + 页数统计（支持 `--out-dir`）；
  - `render <md|html>`：按文种版式渲染唯一 `.docx` 成品；
  - `--version`：输出版本号。
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path
from typing import Any, Sequence

from . import __version__
from .docx_template_norm import compute_file_sha256
from .genre_profiles import coerce_doc_genre
from .sandbox_postprocess import postprocess_docx

DEFAULT_SETTINGS_PATH = os.environ.get(
    "TILO_USER_SETTINGS_PATH",
    "/home/user/work/.tilo/user_template_settings.json",
)
_ENVELOPE_COMMANDS = frozenset({
    "template-check",
    "replace",
    "revisions",
    "diff",
    "diagnose",
    "comments",
})


def _version_string() -> str:
    return f"docx-kit {__version__}"


def build_parser() -> argparse.ArgumentParser:
    """构建 argparse 解析器。"""
    parser = argparse.ArgumentParser(
        prog="docx-kit",
        description="Tilo 法律文书 `.docx` 沙箱工具链（质检 / 模板体检 / 批量替换 / 修订对比 / 取证诊断 / 后处理 / 渲染）",
    )
    parser.add_argument("--version", action="version", version=_version_string())

    subparsers = parser.add_subparsers(dest="command", required=False)

    inspect_parser = subparsers.add_parser(
        "inspect", help="对成品 .docx 执行确定性质检"
    )
    inspect_parser.add_argument("docx", help="待质检的 .docx 路径")
    inspect_parser.add_argument("--json", action="store_true", help="输出 JSON 报告")
    inspect_parser.add_argument(
        "--envelope", action="store_true", help="输出 WordJobResult 信封"
    )
    inspect_parser.add_argument("--job-id", default="inspect-cli", help="作业 ID")
    inspect_parser.add_argument(
        "--out-dir", default=None, help="隔离输出目录（原文件只读）"
    )
    inspect_parser.add_argument(
        "--render-pdf", action="store_true", help="启用渲染层检查"
    )
    inspect_parser.add_argument(
        "--stream", action="store_true", help="输出 [TILO_THOUGHT] 思考增量"
    )
    inspect_parser.add_argument(
        "--genre", default=None, help="文种标识（prose: complaint 等）"
    )
    inspect_parser.add_argument(
        "--settings", default=None, help="用户模板配置 JSON 路径"
    )
    inspect_parser.add_argument(
        "--executor", default="cloud_sandbox", help="执行环境标记"
    )

    tmpl_parser = subparsers.add_parser(
        "template-check", help="对 .docx/.dotx 模板执行前置体检"
    )
    tmpl_parser.add_argument("docx", help="待体检的 .docx/.dotx 路径")
    tmpl_parser.add_argument("--json", action="store_true", help="输出 JSON 报告")
    tmpl_parser.add_argument(
        "--envelope", action="store_true", help="输出 WordJobResult 信封"
    )
    tmpl_parser.add_argument("--job-id", default="template-check-cli", help="作业 ID")
    tmpl_parser.add_argument(
        "--out-dir", default=None, help="隔离输出目录（原文件只读）"
    )
    tmpl_parser.add_argument(
        "--render-pdf", action="store_true", help="启用 LibreOffice 渲染层检查"
    )
    tmpl_parser.add_argument("--genre", default=None, help="文种标识")
    tmpl_parser.add_argument("--executor", default="cloud_sandbox", help="执行环境标记")

    replace_parser = subparsers.add_parser(
        "replace", help="单/多文件批量查找替换（两阶段 Fail-Closed）"
    )
    replace_parser.add_argument("docx", nargs="+", help="待替换的 .docx 路径列表")
    replace_parser.add_argument(
        "--rules", required=True, help="替换规则 JSON 文件路径或 JSON 字符串"
    )
    replace_parser.add_argument(
        "--out-dir", default=None, help="输出副本目录（--apply 必填）"
    )
    replace_parser.add_argument(
        "--apply", action="store_true", help="执行替换落副本（需配合 --plan-token）"
    )
    replace_parser.add_argument(
        "--plan-token", default=None, help="dry-run 返回的确认令牌"
    )
    replace_parser.add_argument(
        "--skip-kinds", nargs="*", default=[], help="显式允许跳过的高风险对象类型"
    )
    replace_parser.add_argument(
        "--envelope", action="store_true", help="输出 WordJobResult 信封"
    )
    replace_parser.add_argument("--job-id", default="replace-cli", help="作业 ID")
    replace_parser.add_argument(
        "--executor", default="cloud_sandbox", help="执行环境标记"
    )
    replace_parser.add_argument(
        "--case-id", default=None, help="所属案件 ID（纳入 plan_token 绑定防跨案重放）"
    )
    replace_parser.add_argument(
        "--operator-user-id",
        default=None,
        help="操作人用户 ID（纳入 plan_token 绑定防跨用户重放）",
    )

    rev_parser = subparsers.add_parser("revisions", help="原生修订与批注解析及受控定稿")
    rev_parser.add_argument(
        "mode", choices=["inspect", "resolve"], help="动作：inspect 或 resolve"
    )
    rev_parser.add_argument("docx", help="待处理的 .docx 路径")
    rev_parser.add_argument(
        "--out-dir", default=None, help="定稿副本输出目录（resolve 必填）"
    )
    rev_parser.add_argument(
        "--strategy",
        default="accept_all",
        choices=["accept_all", "reject_all", "by_author", "by_revision_id"],
        help="定稿策略",
    )
    rev_parser.add_argument(
        "--action",
        dest="resolve_action",
        default="accept",
        choices=["accept", "reject"],
        help="局部定稿动作（by_author / by_revision_id 时生效）",
    )
    rev_parser.add_argument(
        "--authors", nargs="*", default=[], help="by_author 策略目标作者列表"
    )
    rev_parser.add_argument(
        "--revision-ids",
        nargs="*",
        default=[],
        help="by_revision_id 策略目标修订 ID 列表",
    )
    rev_parser.add_argument(
        "--envelope", action="store_true", help="输出 WordJobResult 信封"
    )
    rev_parser.add_argument("--job-id", default="revisions-cli", help="作业 ID")
    rev_parser.add_argument("--executor", default="cloud_sandbox", help="执行环境标记")

    diff_parser = subparsers.add_parser("diff", help="双 Word 文档差异对比")
    diff_parser.add_argument("left", help="左侧源文档 .docx 路径")
    diff_parser.add_argument("right", help="右侧目标文档 .docx 路径")
    diff_parser.add_argument("--out-dir", required=True, help="差异报告输出目录")
    diff_parser.add_argument("--render-pdf", action="store_true", help="启用渲染层对比")
    diff_parser.add_argument(
        "--ref-kinds",
        nargs="*",
        default=None,
        help="左右输入引用类型（如 cloud_file local_path）",
    )
    diff_parser.add_argument(
        "--envelope", action="store_true", help="输出 WordJobResult 信封"
    )
    diff_parser.add_argument("--job-id", default="diff-cli", help="作业 ID")
    diff_parser.add_argument("--executor", default="cloud_sandbox", help="执行环境标记")

    comments_parser = subparsers.add_parser(
        "comments", help="在隔离副本中批量追加原生 Word 批注"
    )
    comments_parser.add_argument(
        "mode", choices=["append"], help="动作：append"
    )
    comments_parser.add_argument("docx", help="待批注的 .docx 路径")
    comments_parser.add_argument(
        "--out-dir", required=True, help="已批注副本输出目录"
    )
    comments_parser.add_argument(
        "--comments", required=True, help="批注 JSON 文件路径或 JSON 字符串"
    )
    comments_parser.add_argument(
        "--envelope", action="store_true", help="输出 WordJobResult 信封"
    )
    comments_parser.add_argument("--job-id", default="comments-cli", help="作业 ID")
    comments_parser.add_argument(
        "--executor", default="cloud_sandbox", help="执行环境标记"
    )

    diag_parser = subparsers.add_parser(
        "diagnose", help="损坏 Word 文档分层取证诊断与有界抢救"
    )
    diag_parser.add_argument("file", help="疑似损坏的文档路径")
    diag_parser.add_argument(
        "--out-dir", required=True, help="诊断报告与抢救产物输出目录"
    )
    diag_parser.add_argument("--no-text", action="store_true", help="不生成抢救文本")
    diag_parser.add_argument("--no-media", action="store_true", help="不打包完好媒体")
    diag_parser.add_argument(
        "--no-rebuild", action="store_true", help="不重建基础 .docx"
    )
    diag_parser.add_argument(
        "--envelope", action="store_true", help="输出 WordJobResult 信封"
    )
    diag_parser.add_argument("--job-id", default="diagnose-cli", help="作业 ID")
    diag_parser.add_argument("--executor", default="cloud_sandbox", help="执行环境标记")
    diag_parser.add_argument("--operator-user-id", default=None, help="操作用户 ID")

    post_parser = subparsers.add_parser(
        "postprocess", help="字段刷新 / PDF 联产 / 页数统计"
    )
    post_parser.add_argument("docx", help="待后处理的 .docx 路径")
    post_parser.add_argument(
        "--out-dir", default=None, help="输出目录（传入时保持原文件只读）"
    )
    post_parser.add_argument("--render-pdf", action="store_true", help="联产 PDF")
    post_parser.add_argument(
        "--stream", action="store_true", help="输出 [TILO_THOUGHT] 思考增量"
    )
    post_parser.add_argument(
        "--envelope", action="store_true", help="输出 WordJobResult 信封"
    )
    post_parser.add_argument("--job-id", default="postprocess-cli", help="作业 ID")
    post_parser.add_argument("--executor", default="cloud_sandbox", help="执行环境标记")

    render_parser = subparsers.add_parser("render", help="按文种版式渲染 .docx")
    render_parser.add_argument("source", help="Markdown 或 HTML 源文件")
    render_parser.add_argument("--out", required=True, help="输出 .docx 路径")
    render_parser.add_argument("--genre", default=None, help="文种标识")
    render_parser.add_argument(
        "--settings", default=None, help="用户模板配置 JSON 路径"
    )
    render_parser.add_argument(
        "--base-docx",
        default=None,
        help="参考 DOCX/DOTX 底稿路径（保留其样式、页面与页眉页脚）",
    )
    render_parser.add_argument(
        "--keep-body", action="store_true", help="保留底稿原正文，仅在末尾追加内容"
    )
    render_parser.add_argument(
        "--envelope", action="store_true", help="输出 WordJobResult 信封"
    )
    render_parser.add_argument("--job-id", default="render-cli", help="作业 ID")
    render_parser.add_argument(
        "--executor", default="cloud_sandbox", help="执行环境标记"
    )

    return parser


def _load_settings(path_value: str | None) -> dict[str, Any] | None:
    if not path_value:
        return None
    path = Path(path_value)
    try:
        if not path.is_file():
            return None
        payload = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    return payload if isinstance(payload, dict) else None


def _stream(message: str) -> None:
    print(f"[TILO_THOUGHT] {message}", flush=True)


def _cmd_inspect(args: argparse.Namespace) -> int:
    from .docx_inspector import evaluate_docx, report_to_word_job_result

    settings = _load_settings(args.settings)
    on_thought = _stream if args.stream else None
    report = evaluate_docx(
        args.docx,
        genre=coerce_doc_genre(args.genre),
        user_settings=settings,
        render_pdf=bool(args.render_pdf),
        on_thought_delta=on_thought,
    )
    if args.envelope:
        sha = compute_file_sha256(args.docx) if Path(args.docx).is_file() else None
        result = report_to_word_job_result(
            report,
            job_id=args.job_id,
            op="inspect",
            source_sha256=sha,
            executor=args.executor,
            degraded=(not bool(args.render_pdf))
            or report.page_stats.get("render") != "ok",
        )
        print(result.model_dump_json(), flush=True)
    else:
        print(report.to_json(), flush=True)
    return 0


def _cmd_template_check(args: argparse.Namespace) -> int:
    from .docx_inspector import inspect_template_docx

    result = inspect_template_docx(
        args.docx,
        job_id=args.job_id,
        genre=args.genre,
        render_pdf=bool(args.render_pdf),
        out_dir=args.out_dir,
        executor=args.executor,
    )
    print(result.model_dump_json(), flush=True)
    return 0 if result.status == "ok" else 2


def _cmd_replace(args: argparse.Namespace) -> int:
    from .docx_batch_replace import run_batch_replace

    raw_rules = str(args.rules)
    rules_path = Path(raw_rules)
    rules_data = json.loads(
        rules_path.read_text(encoding="utf-8") if rules_path.is_file() else raw_rules
    )
    if not isinstance(rules_data, list):
        raise ValueError("rules 必须为规则对象数组")
    result = run_batch_replace(
        args.docx,
        rules_data,
        apply=bool(args.apply),
        plan_token=args.plan_token,
        skip_object_kinds=args.skip_kinds or (),
        out_dir=args.out_dir,
        job_id=args.job_id,
        executor=args.executor,
        case_id=args.case_id,
        operator_user_id=args.operator_user_id,
    )
    print(result.model_dump_json(), flush=True)
    return 0 if result.status == "ok" else 2


def _cmd_revisions(args: argparse.Namespace) -> int:
    from .docx_revisions import inspect_revisions, resolve_revisions

    if args.mode == "inspect":
        result = inspect_revisions(
            args.docx, job_id=args.job_id, executor=args.executor
        )
    else:
        if not args.out_dir:
            raise ValueError("revisions resolve 必须指定 --out-dir")
        result = resolve_revisions(
            args.docx,
            args.out_dir,
            strategy=args.strategy,
            action=args.resolve_action,
            authors=args.authors or (),
            revision_ids=args.revision_ids or (),
            job_id=args.job_id,
            executor=args.executor,
        )
    print(result.model_dump_json(), flush=True)
    return 0 if result.status == "ok" else 2


def _cmd_diff(args: argparse.Namespace) -> int:
    from .docx_diff import diff_docx

    result = diff_docx(
        args.left,
        args.right,
        args.out_dir,
        render_pdf=bool(args.render_pdf),
        job_id=args.job_id,
        executor=args.executor,
        input_ref_kinds=args.ref_kinds,
    )
    print(result.model_dump_json(), flush=True)
    return 0 if result.status == "ok" else 2


def _cmd_comments(args: argparse.Namespace) -> int:
    from .docx_comments import append_native_comments

    raw_comments = str(args.comments)
    comments_path = Path(raw_comments)
    comments_data = json.loads(
        comments_path.read_text(encoding="utf-8")
        if comments_path.is_file()
        else raw_comments
    )
    if not isinstance(comments_data, list):
        raise ValueError("comments 必须为批注对象数组")
    result = append_native_comments(
        args.docx,
        args.out_dir,
        comments_data,
        job_id=args.job_id,
        executor=args.executor,
    )
    print(result.model_dump_json(), flush=True)
    return 0 if result.status == "ok" else 2


def _cmd_diagnose(args: argparse.Namespace) -> int:
    from .docx_forensics import diagnose_docx

    result = diagnose_docx(
        args.file,
        args.out_dir,
        rescue_text=not bool(args.no_text),
        rescue_media=not bool(args.no_media),
        rebuild_docx=not bool(args.no_rebuild),
        job_id=args.job_id,
        executor=args.executor,
        operator_user_id=args.operator_user_id,
    )
    print(result.model_dump_json(), flush=True)
    return 0 if result.status == "ok" else 2


def _cmd_postprocess(args: argparse.Namespace) -> int:
    if args.stream:
        _stream(f"开始后处理：{Path(args.docx).name}")
    src_path = Path(args.docx)
    src_sha = compute_file_sha256(src_path) if src_path.is_file() else None
    result = postprocess_docx(
        args.docx,
        render_pdf=bool(args.render_pdf),
        out_dir=args.out_dir,
    )
    if args.stream:
        _stream(f"后处理完成：refreshed={result['refreshed']} pages={result['pages']}")
    if getattr(args, "envelope", False):
        from .word_ops_types import WordArtifactMeta, WordJobResult

        artifacts: list[WordArtifactMeta] = []
        out_docx = (
            Path(str(result["output_path"])) if result.get("output_path") else None
        )
        if out_docx is not None and out_docx.is_file():
            artifacts.append(
                WordArtifactMeta(
                    role="postprocessed_docx",
                    filename=out_docx.name,
                    sha256=compute_file_sha256(out_docx),
                    byte_size=out_docx.stat().st_size,
                )
            )
        pdf_raw = result.get("pdf_path")
        pdf_path = Path(str(pdf_raw)) if pdf_raw else None
        if pdf_path is not None and pdf_path.is_file():
            artifacts.append(
                WordArtifactMeta(
                    role="rendered_pdf",
                    filename=pdf_path.name,
                    sha256=compute_file_sha256(pdf_path),
                    byte_size=pdf_path.stat().st_size,
                )
            )
        layers: list[str] = ["structure"]
        if bool(args.render_pdf) and result.get("pages") is not None:
            layers.append("render")
        findings = []
        update_err = result.get("update_fields_error")
        if update_err:
            from .word_ops_types import WordFinding

            findings.append(
                WordFinding(
                    severity="warning",
                    code="POSTPROCESS_UPDATEFIELDS_FAILED",
                    layer="structure",
                    location=out_docx.name if out_docx is not None else "",
                    message=f"域刷新回写失败：{update_err}",
                )
            )
        envelope = WordJobResult(
            job_id=args.job_id,
            op="postprocess",
            status="ok",
            completeness="complete",
            executor=args.executor,
            executed_layers=layers,  # type: ignore[arg-type]
            degraded=bool(update_err)
            or (bool(args.render_pdf) and result.get("pages") is None),
            source_hashes={"input_0": src_sha} if src_sha else {},
            findings=findings,
            artifacts=artifacts,
            summary=result,
            tool_version=__version__,
        )
        print(envelope.model_dump_json(), flush=True)
        return 0
    print(json.dumps(result, ensure_ascii=False), flush=True)
    return 0


def _cmd_render(args: argparse.Namespace) -> int:
    from .docx_script_kit import LegalDocxBuilder

    source = Path(args.source)
    text = source.read_text(encoding="utf-8")
    src_sha = compute_file_sha256(source) if source.is_file() else None
    resolved_genre = coerce_doc_genre(args.genre)
    builder = LegalDocxBuilder.from_sandbox(
        resolved_genre,
        settings_path=args.settings or DEFAULT_SETTINGS_PATH,
        base_docx=args.base_docx,
        clear_body=not bool(args.keep_body),
    )
    if source.suffix.lower() in (".html", ".htm"):
        builder.add_html(text)
    else:
        builder.add_markdown(text)
    builder.save(args.out)
    out_path = Path(args.out)
    if getattr(args, "envelope", False):
        from .word_ops_types import WordArtifactMeta, WordJobResult

        source_hashes: dict[str, str] = {}
        if src_sha:
            source_hashes["input_0"] = src_sha
        if args.base_docx and Path(args.base_docx).is_file():
            source_hashes["base_docx"] = compute_file_sha256(args.base_docx)
        artifacts = []
        if out_path.is_file():
            artifacts.append(
                WordArtifactMeta(
                    role="rendered_docx",
                    filename=out_path.name,
                    sha256=compute_file_sha256(out_path),
                    byte_size=out_path.stat().st_size,
                )
            )
        envelope = WordJobResult(
            job_id=args.job_id,
            op="render",
            status="ok",
            completeness="complete",
            executor=args.executor,
            executed_layers=["structure"],
            degraded=False,
            source_hashes=source_hashes,
            artifacts=artifacts,
            summary={
                "output_path": str(out_path),
                "genre": getattr(resolved_genre, "value", args.genre),
                "base_docx_used": bool(args.base_docx),
            },
            tool_version=__version__,
        )
        print(envelope.model_dump_json(), flush=True)
        return 0
    print(str(args.out), flush=True)
    return 0


def _emit_uncaught_error(args: argparse.Namespace, exc: Exception) -> int:
    cmd = str(getattr(args, "command", None) or "")
    if getattr(args, "envelope", False) or cmd in _ENVELOPE_COMMANDS:
        from .word_ops_types import WordJobResult

        result = WordJobResult(
            job_id=str(getattr(args, "job_id", None) or "cli"),
            op=cmd.replace("-", "_") or "unknown",
            status="error",
            completeness="complete",
            tool_version=__version__,
            error_code="CLI_UNCAUGHT",
            error_message=f"{type(exc).__name__}: {exc}",
        )
        print(result.model_dump_json(), flush=True)
        return 1
    payload = {"passed": False, "error": f"{type(exc).__name__}: {exc}"}
    print(json.dumps(payload, ensure_ascii=False), flush=True)
    return 1


def main(argv: Sequence[str] | None = None) -> int:
    """CLI 主入口，返回进程退出码。"""
    parser = build_parser()
    try:
        args = parser.parse_args(argv)
    except SystemExit as exc:  # --version / --help 走 argparse 标准退出
        return int(exc.code or 0)
    cmd = getattr(args, "command", None)
    if not cmd:
        parser.print_help()
        return 0
    try:
        if cmd == "inspect":
            return _cmd_inspect(args)
        if cmd == "template-check":
            return _cmd_template_check(args)
        if cmd == "replace":
            return _cmd_replace(args)
        if cmd == "revisions":
            return _cmd_revisions(args)
        if cmd == "diff":
            return _cmd_diff(args)
        if cmd == "comments":
            return _cmd_comments(args)
        if cmd == "diagnose":
            return _cmd_diagnose(args)
        if cmd == "postprocess":
            return _cmd_postprocess(args)
        if cmd == "render":
            return _cmd_render(args)
    except Exception as exc:  # noqa: BLE001 - CLI 顶层兜底，避免沙箱脚本崩溃
        return _emit_uncaught_error(args, exc)
    return 2


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
