"""
docx_kit.docx_inspector — `.docx` 确定性质检器与 PAE 反思循环

职责：
  1. `evaluate_docx`：静态检查（占位符/路径/标题/签署/表格/字体/页码）+ 可选渲染层检查
     （页数、孤行标题、表格跨页），全部落在封闭缺陷码表 `DEFECT_CODES` 内；
  2. `run_pae_refine_cycle`：Plan-Act-Evaluate 反思闭环，最多 4 轮，失败时按输出文件名落
     `.refine_round_<stem>`（同目录多份产物互不覆盖）；`read_refine_round` 读取并兼容旧版共享 `.refine_round`；
  3. 每次评估可向沙箱 stdout 输出 `[TILO_THOUGHT]` 思考增量（同步/异步回调均可）。
"""

from __future__ import annotations

import asyncio
import inspect
import json
import re
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Callable, Iterator, Sequence

try:
    from configs import logger
except ImportError:  # pragma: no cover - 包外运行时兜底
    import logging

    logger = logging.getLogger("docx_kit.inspector")

from docx import Document
from docx.oxml.ns import qn

from .docx_font_sanitizer import _LEGACY_BAD_FONTS
from .genre_profiles import DocGenre, coerce_doc_genre, resolve_doc_genre
from .template_config import DOCUMENT_TEMPLATE_CONFIG

MAX_PAE_REFINE_ROUNDS = 4

# 封闭缺陷码表（14 项，顺序即稳定序列化顺序）
DEFECT_CODES: tuple[str, ...] = (
    "PLACEHOLDER_LEAK",
    "PATH_LEAK",
    "TITLE_TRAILING_PERIOD",
    "TITLE_STYLE_MISSING",
    "HEADING_KEEP_WITH_NEXT_MISSING",
    "SIGNATURE_BLOCK_MISSING",
    "TABLE_SPLIT_UNGUARDED",
    "TABLE_HEADER_NOT_REPEATED",
    "FONT_INCONSISTENT",
    "PAGE_FIELD_MISSING",
    "FIRST_PAGE_NUMBER_VISIBLE",
    "ORPHAN_HEADING",
    "TABLE_OVERFLOW",
    "PDF_RENDER_UNAVAILABLE",
)

_PLACEHOLDER_RE = re.compile(r"\{\{[^{}]*\}\}|【[^【】]{0,8}待[^【】]{0,8}】|XXX")
_DEFAULT_PATH_LEAK_PATTERNS = (
    r"/home/user/work",
    r"/mnt/case-inputs",
    r"/tmp/tilo",
    r"/\.inputs/",
    r"/Users/[A-Za-z0-9._-]+",
    r"/home/(?:user|runner|tilo|app|ubuntu|root)(?:/|$)",
    r"[A-Za-z]:\\Users\\[A-Za-z0-9._-]+",
)


def build_path_leak_regex(extra_roots: Sequence[str] | None = None) -> re.Pattern[str]:
    """构建路径泄露正则，默认覆盖云端沙箱、`.inputs/` 与常见桌面用户目录。"""
    parts = list(_DEFAULT_PATH_LEAK_PATTERNS)
    for root in extra_roots or ():
        cleaned = str(root).strip()
        if cleaned:
            parts.append(re.escape(cleaned))
    return re.compile("|".join(parts))


_PATH_LEAK_RE = build_path_leak_regex()
TEMPLATE_RULE_VERSION = "template-check.v2"
_SIGNATURE_RE = re.compile(
    r"^(?:具状人|起诉人|申请人|上诉人|答辩人|被上诉人|委托代理人|代理人|"
    r"法定代表人|负责人|签字|盖章)\s*[：:]?"
)
_HEADING_STYLE_RE = re.compile(r"(Title|Heading\s*\d|标题)")
_ORPHAN_HEADING_RE = re.compile(
    r"^(?:第[一二三四五六七八九十]+[章节编]|[一二三四五六七八九十]+、|（[一二三四五六七八九十]+）)"
)
_JUDICIAL_GENRES = {
    DocGenre.COMPLAINT,
    DocGenre.APPEAL,
    DocGenre.DEFENSE,
    DocGenre.PROCEDURAL,
}


@dataclass
class Defect:
    """单条缺陷（`page` 仅渲染层可填）。"""

    code: str
    page: int | None = None
    target: str = ""
    hint: str = ""
    severity: str = "blocking"

    def to_dict(self) -> dict[str, Any]:
        payload = asdict(self)
        payload.pop("severity", None)
        return payload


@dataclass
class DocxEvaluationReport:
    """质检报告（`passed` 仅由 blocking 缺陷决定，warnings 不阻断交付）。"""

    passed: bool
    genre: str
    page_stats: dict[str, Any] = field(
        default_factory=lambda: {"pages": None, "render": "disabled"}
    )
    blocking: list[Defect] = field(default_factory=list)
    warnings: list[Defect] = field(default_factory=list)

    def to_json(self) -> str:
        return json.dumps(
            {
                "passed": self.passed,
                "genre": self.genre,
                "page_stats": self.page_stats,
                "blocking": [item.to_dict() for item in self.blocking],
                "warnings": [item.to_dict() for item in self.warnings],
            },
            ensure_ascii=False,
        )


def _iter_footer_paragraphs(doc: Any) -> Iterator[Any]:
    """遍历全部节（含首页/偶数页）的页脚段落。"""
    for section in doc.sections:
        for footer in (
            section.footer,
            section.first_page_footer,
            section.even_page_footer,
        ):
            try:
                yield from footer.paragraphs
            except Exception:  # noqa: BLE001 - 某些节缺少页脚部件属正常
                continue


def _has_page_field(doc: Any) -> bool:
    """检测正文或页脚中是否存在 `PAGE` 域（`NUMPAGES` 不算页码）。"""
    candidates = list(doc.element.iter(qn("w:instrText")))
    for paragraph in _iter_footer_paragraphs(doc):
        candidates.extend(paragraph._p.iter(qn("w:instrText")))
    for node in candidates:
        text = node.text or ""
        if re.search(r"\bPAGE\b", text):
            return True
    return False


def _run_font(run: Any) -> str:
    """取 run 的东亚字体名（优先 rFonts eastAsia）。"""
    r_pr = run._r.find(qn("w:rPr"))
    if r_pr is None:
        return ""
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        return ""
    return (r_fonts.get(qn("w:eastAsia")) or "").strip()


def _check_tables(doc: Any) -> list[Defect]:
    """校验表格跨页保护与表头逐页重复。"""
    defects: list[Defect] = []
    for index, table in enumerate(doc.tables, start=1):
        rows = list(table.rows)
        if not rows:
            continue
        header = rows[0]
        if (
            header._tr.find(qn("w:trPr")) is not None
            and header._tr.find(qn("w:trPr")).find(qn("w:tblHeader")) is None
        ):
            defects.append(
                Defect(
                    code="TABLE_HEADER_NOT_REPEATED",
                    target=f"table#{index}",
                    hint="表头行需标记 w:tblHeader 以逐页重复",
                )
            )
        elif header._tr.find(qn("w:trPr")) is None:
            defects.append(
                Defect(
                    code="TABLE_HEADER_NOT_REPEATED",
                    target=f"table#{index}",
                    hint="表头行需标记 w:tblHeader 以逐页重复",
                )
            )
        for row_index, row in enumerate(rows, start=1):
            tr_pr = row._tr.find(qn("w:trPr"))
            if tr_pr is None or tr_pr.find(qn("w:cantSplit")) is None:
                defects.append(
                    Defect(
                        code="TABLE_SPLIT_UNGUARDED",
                        target=f"table#{index}/row#{row_index}",
                        hint="数据行需标记 w:cantSplit 禁止跨页断裂",
                    )
                )
                break
    return defects


def _render_pdf_pages(docx_path: Path) -> dict[str, Any] | None:
    """渲染 `.docx` 为 PDF 并提取页数、孤行标题与跨页表格（不可用返回 None）。"""
    from .sandbox_postprocess import export_pdf

    pdf_path = export_pdf(Path(docx_path))
    if pdf_path is None:
        return None
    try:
        import fitz  # type: ignore

        # 用上下文管理器打开，异常路径也能确保释放 PDF 句柄
        with fitz.open(str(pdf_path)) as document:
            page_count = document.page_count
            orphan_headings: list[dict[str, Any]] = []
            split_tables: list[int] = []
            for page_number in range(page_count):
                page = document[page_number]
                height = page.rect.height
                for block in page.get_text("blocks"):
                    text = (block[4] or "").strip().splitlines()
                    if not text:
                        continue
                    line = text[0].strip()
                    if block[3] > height * 0.88 and _ORPHAN_HEADING_RE.match(line):
                        orphan_headings.append({"page": page_number + 1, "text": line})
                try:
                    for table in page.find_tables().tables:
                        if table.bbox[3] > height - 6:
                            split_tables.append(page_number + 1)
                            break
                except Exception:  # noqa: BLE001 - 表格识别失败不影响页数统计
                    continue
        return {
            "pages": page_count,
            "orphan_headings": orphan_headings,
            "split_tables": sorted(set(split_tables)),
        }
    except Exception as exc:  # noqa: BLE001 - 渲染层任何异常均降级
        logger.warning(f"[docx_kit] PDF 渲染分析失败，降级跳过: {exc}")
        return None
    finally:
        try:
            pdf_path.unlink(missing_ok=True)
        except OSError:
            pass


def evaluate_docx(
    docx_path: Path | str,
    *,
    genre: object = None,
    user_settings: dict[str, Any] | None = None,
    render_pdf: bool = False,
    on_thought_delta: Callable[[str], Any] | None = None,
) -> DocxEvaluationReport:
    """对 `.docx` 执行确定性静态质检与可选渲染层质检。"""
    path = Path(docx_path)
    resolved_genre = (
        resolve_doc_genre(genre)
        if genre
        else coerce_doc_genre(genre) or DocGenre.GENERAL
    )
    report = DocxEvaluationReport(passed=True, genre=resolved_genre.value)
    primary_font = DOCUMENT_TEMPLATE_CONFIG.font_family
    if isinstance(user_settings, dict):
        primary_font = str(
            user_settings.get("fontFamily")
            or user_settings.get("font_family")
            or primary_font
        )

    if on_thought_delta is not None:
        _emit_thought(on_thought_delta, f"开始静态质检：{path.name}")

    if not path.is_file():
        raise FileNotFoundError(f"Package not found at '{path}'")
    try:
        doc = Document(str(path))
    except Exception as exc:  # noqa: BLE001 - 损坏/不可读文件按 blocking 质检结论返回，不抛未捕获异常
        report.passed = False
        report.blocking.append(
            Defect(
                code="DOCX_CORRUPT_OR_UNREADABLE",
                severity="blocking",
                target=path.name,
                hint=f"文档无法按 OOXML 读取或已损坏: {exc}",
            )
        )
        return report
    body_paragraphs = [p for p in doc.paragraphs if p.text.strip()]

    # 1. 占位符与内部路径泄漏
    for paragraph in doc.paragraphs:
        text = paragraph.text or ""
        if _PLACEHOLDER_RE.search(text):
            report.blocking.append(
                Defect(
                    code="PLACEHOLDER_LEAK",
                    target=text[:40],
                    hint="导出件禁止残留待填占位符",
                )
            )
        if _PATH_LEAK_RE.search(text):
            report.blocking.append(
                Defect(
                    code="PATH_LEAK",
                    target=text[:40],
                    hint="导出件不得暴露沙箱内部路径",
                )
            )

    # 2. 标题样式与末尾句号
    title_paragraphs = [
        p
        for p in body_paragraphs
        if _HEADING_STYLE_RE.search(getattr(p.style, "name", "") or "")
    ]
    if len(body_paragraphs) > 3 and not title_paragraphs:
        report.blocking.append(
            Defect(
                code="TITLE_STYLE_MISSING", hint="长文必须使用 Title/Heading 真实样式"
            )
        )
    for paragraph in title_paragraphs:
        if paragraph.text.strip().endswith("。"):
            report.blocking.append(
                Defect(
                    code="TITLE_TRAILING_PERIOD",
                    target=paragraph.text.strip()[:40],
                    hint="标题末尾不带句号",
                )
            )
        if paragraph.paragraph_format.keep_with_next is not True:
            report.blocking.append(
                Defect(
                    code="HEADING_KEEP_WITH_NEXT_MISSING",
                    target=paragraph.text.strip()[:40],
                    hint="标题需 keep_with_next 防止落页尾",
                )
            )

    # 3. 落款签署区
    has_signature = any(_SIGNATURE_RE.match(p.text.strip()) for p in body_paragraphs)
    if resolved_genre in _JUDICIAL_GENRES and not has_signature:
        report.blocking.append(
            Defect(code="SIGNATURE_BLOCK_MISSING", hint="诉讼文书必须包含落款/签署区")
        )

    # 4. 表格治理
    report.blocking.extend(_check_tables(doc))

    # 5. 字体一致性与页码
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            font_name = _run_font(run)
            if font_name and any(bad in font_name for bad in _LEGACY_BAD_FONTS):
                report.blocking.append(
                    Defect(
                        code="FONT_INCONSISTENT",
                        target=font_name,
                        hint="导出件不得残留主题/过时字体",
                    )
                )
                break

    if not _has_page_field(doc):
        report.blocking.append(
            Defect(code="PAGE_FIELD_MISSING", hint="页脚必须注入原生 PAGE 域")
        )

    show_first = True
    if isinstance(user_settings, dict):
        raw = user_settings.get(
            "showPageNumberOnFirstPage",
            user_settings.get("show_page_number_on_first_page"),
        )
        if isinstance(raw, bool):
            show_first = raw
    if (
        not show_first
        and _has_page_field(doc)
        and not doc.sections[0].different_first_page_header_footer
    ):
        report.blocking.append(
            Defect(
                code="FIRST_PAGE_NUMBER_VISIBLE",
                severity="blocking",
                hint="关闭首页页码时需启用 different_first_page_header_footer",
            )
        )

    # 6. 渲染层（页数/孤行/表格跨页）
    if render_pdf:
        rendered = _render_pdf_pages(path)
        if rendered is None:
            report.page_stats = {"pages": None, "render": "skipped"}
            report.warnings.append(
                Defect(
                    code="PDF_RENDER_UNAVAILABLE",
                    severity="warning",
                    hint="LibreOffice/PDF 渲染不可用，已降级为静态检查",
                )
            )
        else:
            report.page_stats = {
                "pages": rendered.get("pages"),
                "render": "libreoffice",
            }
            for item in rendered.get("orphan_headings", []):
                report.warnings.append(
                    Defect(
                        code="ORPHAN_HEADING",
                        page=item.get("page"),
                        target=str(item.get("text", ""))[:40],
                        severity="warning",
                        hint="标题落页尾，建议补充前置内容或分页",
                    )
                )
            for page_number in rendered.get("split_tables", []):
                report.warnings.append(
                    Defect(
                        code="TABLE_OVERFLOW",
                        page=page_number,
                        severity="warning",
                        hint="表格跨页，检查列宽与行高",
                    )
                )
    else:
        report.page_stats = {"pages": None, "render": "disabled"}

    report.passed = not report.blocking
    if on_thought_delta is not None:
        codes = ",".join(item.code for item in report.blocking) or "通过"
        _emit_thought(on_thought_delta, f"静态质检完成：{codes}")
    return report


def _emit_thought(
    callback: Callable[[str], Any] | None,
    message: str,
) -> None:
    """向回调推送一条思考增量（同步/异步均可，回调异常一律隔离）。"""
    if callback is None:
        return
    try:
        result = callback(message)
        if inspect.isawaitable(result):
            try:
                asyncio.run(_await(result))
            except RuntimeError:
                loop = asyncio.new_event_loop()
                try:
                    loop.run_until_complete(_await(result))
                finally:
                    loop.close()
    except Exception as exc:  # noqa: BLE001 - 回调失败不得中断质检
        logger.debug(f"[docx_kit] 思考增量回调异常已隔离: {exc}")


async def _await(awaitable: Any) -> Any:
    return await awaitable


def run_pae_refine_cycle(
    build_fn: Callable[[Path], Any],
    output_path: Path | str,
    *,
    max_rounds: int = MAX_PAE_REFINE_ROUNDS,
    genre: object = None,
    user_settings: dict[str, Any] | None = None,
    render_pdf: bool = False,
    out_dir: Path | str | None = None,
    on_thought_delta: Callable[[str], Any] | None = None,
) -> DocxEvaluationReport:
    """执行 PAE 反思闭环：构建 → 质检 → 未通过则重写，最多 `max_rounds` 轮。

    全部轮次仍不通过时，把轮次写入 `out_dir`（默认同目录）`.refine_round_<输出文件名>`。
    """
    if max_rounds <= 0:
        raise ValueError("max_rounds 必须为正整数")
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    marker_dir = Path(out_dir) if out_dir is not None else output.parent
    marker_dir.mkdir(parents=True, exist_ok=True)
    round_marker = marker_dir / f".refine_round_{output.stem}"

    report: DocxEvaluationReport | None = None
    for attempt in range(1, max_rounds + 1):
        build_fn(output)
        report = evaluate_docx(
            output,
            genre=genre,
            user_settings=user_settings,
            render_pdf=render_pdf,
            on_thought_delta=on_thought_delta,
        )
        if report.passed:
            try:
                round_marker.unlink(missing_ok=True)
            except OSError:
                pass
            _emit_thought(on_thought_delta, f"第 {attempt} 轮质检通过，交付终稿")
            return report
        _emit_thought(
            on_thought_delta,
            f"第 {attempt}/{max_rounds} 轮未通过："
            + ",".join(item.code for item in report.blocking),
        )

    try:
        # 记录实际执行轮数（= max_rounds，循环总是跑满）；按输出文件名隔离，避免并发覆盖
        round_marker.write_text(str(attempt), encoding="utf-8")
    except OSError as exc:
        logger.warning(f"[docx_kit] 写入 .refine_round 失败: {exc}")
    assert report is not None
    return report


def read_refine_round(output_path: str | Path) -> str | None:
    """读取反思轮次标记：优先按文件名隔离的新式标记，兼容旧版共享 `.refine_round`。

    旧版共享标记不区分产物，仅在它不早于产物本身时才采信，避免把同目录
    其他文书残留的轮次误认为当前产物的降级交付标记。

    Args:
        output_path: 产物 `.docx` 路径。

    Returns:
        标记内的轮次文本；无可采信标记时返回 None。
    """
    output = Path(output_path)
    scoped_marker = output.parent / f".refine_round_{output.stem}"
    legacy_marker = output.parent / ".refine_round"
    try:
        if scoped_marker.exists():
            return scoped_marker.read_text(encoding="utf-8").strip()
        if legacy_marker.exists():
            if (
                output.exists()
                and legacy_marker.stat().st_mtime < output.stat().st_mtime
            ):
                return None
            return legacy_marker.read_text(encoding="utf-8").strip()
    except OSError as exc:
        logger.warning(f"[docx_kit] 读取 .refine_round 标记失败: {exc}")
    return None


def report_to_word_job_result(
    report: DocxEvaluationReport,
    *,
    job_id: str,
    op: str = "inspect",
    source_sha256: str | None = None,
    executor: str = "cloud_sandbox",
    executed_layers: list[str] | None = None,
    degraded: bool = False,
    summary_extra: dict[str, Any] | None = None,
) -> Any:
    """将既有 DocxEvaluationReport 映射为严格 snake_case 的 WordJobResult。"""
    from .word_ops_types import SourceDigest, WordFinding, WordJobResult

    from . import __version__

    findings: list[WordFinding] = []
    for item in report.blocking:
        findings.append(
            WordFinding(
                severity="blocking",
                code=item.code,
                layer="structure" if item.page is None else "render",
                location=item.target,
                target=item.target,
                hint=item.hint,
                page=item.page,
                message=item.hint or item.code,
            )
        )
    for item in report.warnings:
        findings.append(
            WordFinding(
                severity="warning",
                code=item.code,
                layer="structure" if item.page is None else "render",
                location=item.target,
                target=item.target,
                hint=item.hint,
                page=item.page,
                message=item.hint or item.code,
            )
        )

    layers = (
        list(executed_layers)
        if executed_layers is not None
        else ["structure", "font_static"]
    )
    if report.page_stats.get("render") == "ok" and "render" not in layers:
        layers.append("render")

    summary: dict[str, Any] = {
        "passed": report.passed,
        "genre": report.genre,
        "page_stats": report.page_stats,
        "blocking_count": len(report.blocking),
        "warning_count": len(report.warnings),
    }
    if summary_extra:
        summary.update(summary_extra)

    source_hashes = {"input_0": source_sha256} if source_sha256 else {}
    source_digests = (
        [SourceDigest(input_index=0, ref_kind="local_path", sha256=source_sha256)]
        if source_sha256
        else []
    )
    return WordJobResult(
        job_id=job_id,
        op=op,
        status="ok" if report.passed else "blocked",
        completeness="complete",
        executor=executor,  # type: ignore[arg-type]
        executed_layers=layers,  # type: ignore[arg-type]
        degraded=degraded,
        source_hashes=source_hashes,
        source_digests=source_digests,
        findings=findings,
        artifacts=[],
        summary=summary,
        tool_version=__version__,
    )


def _check_template_static_details(doc: Any, allowed_fonts: set[str]) -> list[Any]:
    """检查模板标题样式、页码域、页眉页脚与字体白名单（纯静态，不依赖 LibreOffice）。"""
    from .word_ops_types import WordFinding

    findings: list[WordFinding] = []
    has_title_style = any(
        bool(
            _HEADING_STYLE_RE.search(
                str(getattr(getattr(p, "style", None), "name", "") or "")
            )
        )
        for p in doc.paragraphs
    )
    if not has_title_style:
        findings.append(
            WordFinding(
                severity="warning",
                code="TITLE_STYLE_MISSING",
                layer="structure",
                location="word/document.xml",
                target="word/document.xml",
                hint="建议设置「标题/Title」样式以便套版生成后自动套用标准层级。",
                message="模板未检测到标题样式（Title/Heading）",
            )
        )
    if not _has_page_field(doc):
        findings.append(
            WordFinding(
                severity="warning",
                code="PAGE_FIELD_MISSING",
                layer="structure",
                location="word/footer*.xml",
                target="word/footer*.xml",
                hint="建议在页脚插入 PAGE 页码域，避免导出文书缺少页码。",
                message="模板页脚未检测到 PAGE 页码域",
            )
        )

    has_header_text = False
    has_footer_text = False
    for sec in doc.sections:
        for hdr in (sec.header, sec.first_page_header):
            try:
                if any((p.text or "").strip() for p in hdr.paragraphs):
                    has_header_text = True
            except Exception:  # noqa: BLE001
                continue
        for ftr in (sec.footer, sec.first_page_footer):
            try:
                if any((p.text or "").strip() for p in ftr.paragraphs):
                    has_footer_text = True
            except Exception:  # noqa: BLE001
                continue
    if not has_header_text and not has_footer_text:
        findings.append(
            WordFinding(
                severity="info",
                code="HEADER_FOOTER_EMPTY",
                layer="structure",
                location="word/header*.xml",
                target="word/header*.xml",
                hint="如需保留律所抬头或统一页脚，请在模板中预设页眉页脚。",
                message="模板未配置页眉或页脚文案",
            )
        )

    legacy_hits: set[str] = set()
    disallowed_hits: set[str] = set()
    for p in doc.paragraphs:
        for run in p.runs:
            fname = _run_font(run)
            if not fname:
                continue
            if fname in _LEGACY_BAD_FONTS:
                legacy_hits.add(fname)
            elif fname not in allowed_fonts:
                disallowed_hits.add(fname)
    for bad in sorted(legacy_hits):
        findings.append(
            WordFinding(
                severity="warning",
                code="LEGACY_FONT_DETECTED",
                layer="font_static",
                location="word/document.xml",
                target="word/document.xml",
                hint=f"建议将遗留字体「{bad}」替换为仿宋、宋体或思源字体。",
                message=f"检测到遗留字体: {bad}",
            )
        )
    for font_name in sorted(disallowed_hits):
        findings.append(
            WordFinding(
                severity="warning",
                code="FONT_NOT_IN_ALLOWLIST",
                layer="font_static",
                location="word/document.xml",
                target="word/document.xml",
                hint=f"字体「{font_name}」不在标准白名单内，跨端渲染可能发生字形替换。",
                message=f"检测到非白名单字体: {font_name}",
            )
        )
    return findings


def inspect_template_docx(
    source: Path | str | bytes,
    *,
    job_id: str = "template-check",
    genre: object = None,
    render_pdf: bool = False,
    allowed_fonts: Sequence[str] | None = None,
    out_dir: Path | str | None = None,
    executor: str = "cloud_sandbox",
    filename: str = "",
) -> Any:
    """执行 `.docx`/`.dotx` 模板体检（结构 + 静态字体 + 可选 LibreOffice 渲染层）。

    无 LibreOffice 或 `render_pdf=False` 时 `executed_layers=["structure", "font_static"]` 且 `degraded=True`；
    仅当无阻断项且 `render` 层实际执行完成时，`summary["template_passed"]` 为 True。
    """
    from .word_ops_types import SourceDigest, WordFinding, WordJobResult

    from . import __version__
    from .docx_template_norm import (
        TemplateValidationError,
        compute_bytes_sha256,
        normalize_template_copy,
    )
    from .template_config import ALLOWED_FONTS

    if isinstance(source, (bytes, bytearray)):
        raw_bytes = bytes(source)
        src_sha = compute_bytes_sha256(raw_bytes)
        display_name = filename or "template.docx"
    else:
        src_path = Path(source)
        raw_bytes = src_path.read_bytes() if src_path.is_file() else b""
        src_sha = compute_bytes_sha256(raw_bytes) if raw_bytes else ""
        display_name = filename or src_path.name

    try:
        copy_path, was_dotx, src_sha = normalize_template_copy(
            raw_bytes if isinstance(source, (bytes, bytearray)) else source,
            out_dir=out_dir,
            filename=display_name,
        )
    except TemplateValidationError as exc:
        return WordJobResult(
            job_id=job_id,
            op="template_check",
            status="blocked",
            completeness="complete",
            executor=executor,  # type: ignore[arg-type]
            executed_layers=["structure"],
            degraded=False,
            source_hashes={"input_0": src_sha} if src_sha else {},
            source_digests=(
                [SourceDigest(input_index=0, ref_kind="local_path", sha256=src_sha)]
                if src_sha
                else []
            ),
            findings=[
                WordFinding(
                    severity="blocking",
                    code=exc.code,
                    layer="structure",
                    location=display_name,
                    target=display_name,
                    hint="请使用 Word 或 WPS 重新另存为无宏的 .docx 或 .dotx 模板后再上传。",
                    message=exc.message,
                )
            ],
            summary={
                "rule_version": TEMPLATE_RULE_VERSION,
                "was_dotx_normalized": False,
                "static_passed": False,
                "template_passed": False,
                "blocking_count": 1,
                "warning_count": 0,
            },
            tool_version=__version__,
            error_code=exc.code,
            error_message=exc.message,
        )

    import shutil

    try:
        from .template_style_profile import extract_template_style_profile

        doc = Document(str(copy_path))
        font_set = set(allowed_fonts) if allowed_fonts else set(ALLOWED_FONTS)
        findings = _check_template_static_details(doc, font_set)
        style_profile = extract_template_style_profile(copy_path)
        executed_layers: list[str] = ["structure", "font_static"]
        degraded = True
        render_status = "disabled"
        pages: int | None = None

        if render_pdf:
            from .sandbox_postprocess import count_pages

            pages = count_pages(copy_path, out_dir=out_dir)
            if pages is not None:
                executed_layers.append("render")
                degraded = False
                render_status = "ok"
            else:
                render_status = "unavailable"
                findings.append(
                    WordFinding(
                        severity="warning",
                        code="PDF_RENDER_UNAVAILABLE",
                        layer="render",
                        location=display_name,
                        target=display_name,
                        hint="当前环境缺少排版渲染组件，仅完成了结构与字体声明静态检查。",
                        message="未完成版式渲染检查（渲染组件不可用）",
                    )
                )

        blocking_count = sum(1 for f in findings if f.severity == "blocking")
        warning_count = sum(1 for f in findings if f.severity == "warning")
        static_passed = blocking_count == 0
        template_passed = static_passed and ("render" in executed_layers)
        return WordJobResult(
            job_id=job_id,
            op="template_check",
            status="ok" if static_passed else "blocked",
            completeness="complete",
            executor=executor,  # type: ignore[arg-type]
            executed_layers=executed_layers,  # type: ignore[arg-type]
            degraded=degraded,
            source_hashes={"input_0": src_sha},
            source_digests=[
                SourceDigest(input_index=0, ref_kind="local_path", sha256=src_sha)
            ],
            findings=findings,
            summary={
                "rule_version": TEMPLATE_RULE_VERSION,
                "genre": coerce_doc_genre(genre).value if genre else None,
                "was_dotx_normalized": was_dotx,
                "render_status": render_status,
                "pages": pages,
                "static_passed": static_passed,
                "template_passed": template_passed,
                "blocking_count": blocking_count,
                "warning_count": warning_count,
                "style_profile": style_profile,
                "style_profile_mode": style_profile.get("extraction_mode"),
                "is_starter_template": bool(style_profile.get("is_starter_template")),
            },
            tool_version=__version__,
        )
    finally:
        if out_dir is None:
            shutil.rmtree(copy_path.parent, ignore_errors=True)
        else:
            copy_path.unlink(missing_ok=True)


__all__ = [
    "DEFECT_CODES",
    "MAX_PAE_REFINE_ROUNDS",
    "TEMPLATE_RULE_VERSION",
    "Defect",
    "DocxEvaluationReport",
    "build_path_leak_regex",
    "evaluate_docx",
    "inspect_template_docx",
    "report_to_word_job_result",
    "run_pae_refine_cycle",
    "read_refine_round",
]
