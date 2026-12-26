"""
docx_kit.sandbox_postprocess — 沙箱内 LibreOffice 后处理封装

职责：字段/TOC 刷新、总页数统计、可选 PDF 联产与首页页码抑制。
LibreOffice 为可选依赖：缺失、超时或异常一律降级（返回 False/None），绝不阻断 `.docx` 交付。
安全约束：默认输出到独立临时目录或显式 `out_dir`，禁止向只读输入目录写入。
"""
from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
from pathlib import Path

try:
    from configs import logger
except ImportError:  # pragma: no cover
    import logging

    logger = logging.getLogger("docx_kit.postprocess")

_DEFAULT_TIMEOUT_SECONDS = 60.0


def _soffice_bin() -> str | None:
    """解析 LibreOffice 可执行文件：显式环境变量 > PATH 探测。"""
    configured = (os.environ.get("TILO_SOFFICE_BIN") or "").strip()
    if configured:
        if Path(configured).exists() or shutil.which(configured):
            return configured
        return None
    for candidate in ("soffice", "libreoffice"):
        found = shutil.which(candidate)
        if found:
            return found
    return None


def _timeout_seconds(timeout_sec: float | None) -> float:
    if timeout_sec is not None and timeout_sec > 0:
        return float(timeout_sec)
    try:
        return max(5.0, float(os.environ.get("TILO_SOFFICE_TIMEOUT", _DEFAULT_TIMEOUT_SECONDS)))
    except ValueError:
        return _DEFAULT_TIMEOUT_SECONDS


def _resolve_output_dir(out_dir: Path | str | None) -> tuple[Path, bool]:
    """返回 `(output_dir, is_temp)`；未显式传入时创建独立临时目录。"""
    if out_dir is not None:
        target = Path(out_dir)
        target.mkdir(parents=True, exist_ok=True)
        return target, False
    return Path(tempfile.mkdtemp(prefix="tilo-lo-out-")), True


def _convert_with_libreoffice(
    docx_path: Path,
    target_ext: str,
    timeout_sec: float | None = None,
) -> Path | None:
    """把 `.docx` 转换成目标格式，返回临时目录产物路径（失败返回 None）。"""
    binary = _soffice_bin()
    if binary is None:
        logger.info("[docx_kit] LibreOffice 不可用，后处理降级")
        return None
    if not docx_path.exists():
        return None

    temp_dir = Path(tempfile.mkdtemp(prefix="tilo-lo-"))
    try:
        subprocess.run(
            [
                binary,
                "--headless",
                "--norestore",
                "--convert-to",
                target_ext,
                "--outdir",
                str(temp_dir),
                str(docx_path),
            ],
            timeout=_timeout_seconds(timeout_sec),
            check=False,
            capture_output=True,
        )
    except (subprocess.TimeoutExpired, OSError) as exc:
        logger.warning(f"[docx_kit] LibreOffice 转换失败，降级: {exc}")
        shutil.rmtree(temp_dir, ignore_errors=True)
        return None

    candidate = temp_dir / f"{docx_path.stem}.{target_ext}"
    if candidate.exists():
        return candidate
    shutil.rmtree(temp_dir, ignore_errors=True)
    return None


def refresh_fields_via_libreoffice(
    docx_path: Path | str,
    *,
    out_dir: Path | str | None = None,
    timeout_sec: float | None = None,
) -> bool:
    """用 LibreOffice 重排 `.docx` 刷新 TOC/页码域缓存。

    传入 `out_dir` 时写入 `out_dir/<name>`（不改原文件）；未传时仅在输入可写且不等于只读目录时原地替换。
    """
    path = Path(docx_path)
    converted = _convert_with_libreoffice(path, "docx", timeout_sec)
    if converted is None:
        return False
    try:
        target = (Path(out_dir) / path.name) if out_dir is not None else path
        if out_dir is not None:
            target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(converted.read_bytes())
        return True
    except OSError as exc:
        logger.warning(f"[docx_kit] 字段刷新回写失败: {exc}")
        return False
    finally:
        shutil.rmtree(converted.parent, ignore_errors=True)


def export_pdf(
    docx_path: Path | str,
    *,
    out_dir: Path | str | None = None,
    timeout_sec: float | None = None,
) -> Path | None:
    """联产 PDF 至 `out_dir` 或独立临时目录（禁止污染输入目录），失败返回 None。"""
    path = Path(docx_path)
    converted = _convert_with_libreoffice(path, "pdf", timeout_sec)
    if converted is None:
        return None
    target_dir, _ = _resolve_output_dir(out_dir)
    target = target_dir / f"{path.stem}.pdf"
    try:
        target.write_bytes(converted.read_bytes())
        return target
    except OSError as exc:
        logger.warning(f"[docx_kit] PDF 落盘失败: {exc}")
        return None
    finally:
        shutil.rmtree(converted.parent, ignore_errors=True)


def count_pages(
    docx_path: Path | str,
    *,
    out_dir: Path | str | None = None,
) -> int | None:
    """统计成品页数（临时目录转 PDF 再读取），不可用时返回 None。"""
    temp_dir, is_temp = _resolve_output_dir(out_dir)
    pdf_path = export_pdf(docx_path, out_dir=temp_dir)
    if pdf_path is None:
        if is_temp:
            shutil.rmtree(temp_dir, ignore_errors=True)
        return None
    try:
        import fitz  # type: ignore

        with fitz.open(str(pdf_path)) as document:
            return int(document.page_count)
    except Exception as exc:  # noqa: BLE001 - 渲染库缺失只降级
        logger.warning(f"[docx_kit] 页数统计失败: {exc}")
        return None
    finally:
        try:
            pdf_path.unlink(missing_ok=True)
        except OSError:
            pass
        if is_temp:
            shutil.rmtree(temp_dir, ignore_errors=True)


def postprocess_docx(
    docx_path: Path | str,
    *,
    render_pdf: bool = True,
    out_dir: Path | str | None = None,
) -> dict[str, object]:
    """成品后处理：刷新字段 → 导出 PDF → 统计页数；传入 `out_dir` 时原文件保持只读。"""
    src = Path(docx_path)
    if out_dir is not None:
        target_dir = Path(out_dir)
        target_dir.mkdir(parents=True, exist_ok=True)
        work_path = target_dir / src.name
        if src.resolve() != work_path.resolve():
            # I04：仅复制文件内容，禁止继承 Seatbelt 暂存输入的 0o400 只读权限位
            shutil.copyfile(src, work_path)
            try:
                os.chmod(work_path, 0o644)
            except OSError:
                pass
    else:
        target_dir = src.parent
        work_path = src

    refreshed = refresh_fields_via_libreoffice(work_path, out_dir=target_dir if out_dir is not None else None)
    update_fields_error: str | None = None
    if not refreshed:
        try:
            from docx import Document
            from docx.oxml import parse_xml
            from docx.oxml.ns import nsdecls

            doc = Document(str(work_path))
            settings = doc.settings.element
            update_fields = (
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}updateFields"
            )
            if settings.find(update_fields) is None:
                settings.append(parse_xml(f'<w:updateFields {nsdecls("w")} w:val="true"/>'))
            doc.save(str(work_path))
        except Exception as exc:  # noqa: BLE001
            update_fields_error = f"{type(exc).__name__}: {exc}"
            logger.warning(f"[docx_kit] 写入 updateFields 失败: {exc}")

    pdf_out_dir = target_dir if out_dir is not None else None
    pdf_path = export_pdf(work_path, out_dir=pdf_out_dir) if render_pdf else None
    pages: int | None = None
    if pdf_path is not None:
        try:
            import fitz  # type: ignore

            with fitz.open(str(pdf_path)) as document:
                pages = int(document.page_count)
        except Exception:  # noqa: BLE001
            pages = None
        finally:
            if out_dir is None:
                temp_parent = pdf_path.parent
                try:
                    pdf_path.unlink(missing_ok=True)
                except OSError:
                    pass
                shutil.rmtree(temp_parent, ignore_errors=True)

    payload: dict[str, object] = {
        "refreshed": refreshed,
        "output_path": str(work_path),
        # out_dir 为空时临时 PDF 仅用于页数统计且已在 finally 清理，显式返回 None 避免调用方误判
        "pdf_path": str(pdf_path) if (out_dir is not None and pdf_path is not None and pdf_path.exists()) else None,
        "pages": pages,
    }
    if update_fields_error is not None:
        payload["update_fields_error"] = update_fields_error
    return payload


__all__ = [
    "count_pages",
    "export_pdf",
    "postprocess_docx",
    "refresh_fields_via_libreoffice",
]
