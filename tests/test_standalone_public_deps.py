"""test_standalone_public_deps — 验证 tilo-export 无 tilo-common 独立运行及契约同构。"""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path

import pytest

SDK_SRC = Path(__file__).resolve().parent.parent / "src"


def test_import_and_core_ops_without_tilo_common(tmp_path: Path) -> None:
    """在完全屏蔽 tilo_common 的子进程中验证核心导出与检查链路可用。"""
    out_docx = tmp_path / "standalone.docx"
    script = f"""
import sys
sys.path.insert(0, {str(SDK_SRC)!r})

class _BlockTiloCommon:
    def find_spec(self, fullname, path, target=None):
        if fullname == "tilo_common" or fullname.startswith("tilo_common."):
            raise ModuleNotFoundError("blocked for standalone test: " + fullname)
        return None

sys.meta_path.insert(0, _BlockTiloCommon())

from docx import Document
from tilo_export import parse_html_to_docx
from tilo_export.docx_batch_replace import run_batch_replace
from tilo_export.docx_diff import diff_docx
from tilo_export.docx_forensics import diagnose_docx
from tilo_export.docx_inspector import inspect_template_docx
from tilo_export.docx_revisions import inspect_revisions
from tilo_export.sandbox_cli import main as cli_main
from tilo_export.word_ops_types import ReplaceRule, WordJobResult

doc = Document()
parse_html_to_docx(
    doc,
    "<h1>民事起诉状</h1><p>原告：<strong>张三</strong></p>"
    "<table><tr><th>项目</th><th>金额</th></tr><tr><td>本金</td><td>10000</td></tr></table>",
)
doc.save({str(out_docx)!r})

tpl_res = inspect_template_docx({str(out_docx)!r}, job_id="j-tpl")
assert isinstance(tpl_res, WordJobResult)
assert tpl_res.schema_version == "word_ops.v1"

rep_res = run_batch_replace(
    [{str(out_docx)!r}],
    [ReplaceRule(rule_id="r1", find="张三", replace="李四")],
    apply=False,
    job_id="j-rep",
)
assert isinstance(rep_res, WordJobResult)

rev_res = inspect_revisions({str(out_docx)!r}, job_id="j-rev")
assert isinstance(rev_res, WordJobResult)

diff_res = diff_docx({str(out_docx)!r}, {str(out_docx)!r}, out_dir={str(tmp_path)!r}, job_id="j-diff")
assert isinstance(diff_res, WordJobResult)

diag_res = diagnose_docx({str(out_docx)!r}, out_dir={str(tmp_path)!r}, job_id="j-diag")
assert isinstance(diag_res, WordJobResult)

try:
    rc = cli_main(["--help"])
    assert rc == 0
except SystemExit as exc:
    assert exc.code == 0
"""
    proc = subprocess.run(
        [sys.executable, "-c", script],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, f"stdout={proc.stdout}\nstderr={proc.stderr}"


def _strip_descriptions(obj: object) -> object:
    """递归移除 JSON Schema 中的 docstring 描述文案，仅比较结构与约束。"""
    if isinstance(obj, dict):
        return {k: _strip_descriptions(v) for k, v in obj.items() if k != "description"}
    if isinstance(obj, list):
        return [_strip_descriptions(item) for item in obj]
    return obj


def test_word_ops_types_match_tilo_common_schema() -> None:
    """若安装有 tilo-common，断言同名内核 Pydantic 模型字段与 JSON Schema 同构。"""
    tc = pytest.importorskip("tilo_common.schema.word_ops")
    from tilo_export import word_ops_types as te

    shared_models = (
        "SourceDigest",
        "WordFinding",
        "WordArtifactMeta",
        "ReplaceRule",
        "WordJobResult",
    )
    for name in shared_models:
        te_cls = getattr(te, name)
        tc_cls = getattr(tc, name)
        assert list(te_cls.model_fields.keys()) == list(tc_cls.model_fields.keys()), (
            f"{name} 字段顺序或集合不一致"
        )
        assert _strip_descriptions(te_cls.model_json_schema()) == _strip_descriptions(
            tc_cls.model_json_schema()
        ), f"{name} JSON Schema 与 tilo-common 不一致"


def test_builtin_html_parser_matches_tilo_common() -> None:
    """若安装有 tilo-common，断言内置 _html_parser 与 tilo-common 解析结果一致。"""
    tc = pytest.importorskip("tilo_common.doc_ir.yjs.html_parser")
    from tilo_export import _html_parser as te

    samples = [
        "",
        "<h1>标题</h1><p style='text-align:center'><strong>加粗</strong>与<em>斜体</em></p>",
        "<ol start='3'><li>第一项</li><li>第二项<ul><li>子项</li></ul></li></ol>",
        "<table data-borderless='true'><colgroup><col style='width:120px'/></colgroup>"
        "<tr><th colspan='2'>表头</th></tr><tr><td rowspan='2'>合并</td><td>值</td></tr></table>",
        "<pre><code class='language-python'>print(1)</code></pre><blockquote>引用</blockquote><hr/>",
    ]
    for html in samples:
        assert te.html_to_prosemirror_ast(html) == tc.html_to_prosemirror_ast(html)


def test_src_has_zero_tilo_common_imports() -> None:
    """src/docx_kit 与兼容层源码不得再出现 tilo_common 导入语句。"""
    offenders: list[str] = []
    for pkg in ("docx_kit", "tilo_export"):
        for path in (SDK_SRC / pkg).rglob("*.py"):
            for lineno, line in enumerate(
                path.read_text(encoding="utf-8").splitlines(), 1
            ):
                stripped = line.strip()
                if stripped.startswith(("from tilo_common", "import tilo_common")):
                    offenders.append(f"{pkg}/{path.name}:{lineno}: {stripped}")
    assert not offenders, f"仍存在 tilo_common 导入: {offenders}"


def test_tilo_export_alias_shares_same_objects_as_docx_kit() -> None:
    """兼容别名 tilo_export.<submod> 必须与 docx_kit.<submod> 指向同一模块与类。"""
    import docx_kit
    import docx_kit.word_ops_types as dk_types
    import tilo_export
    import tilo_export.word_ops_types as te_types

    assert tilo_export.DocxBuilder is docx_kit.DocxBuilder
    assert te_types is dk_types
    assert te_types.ReplaceRule is dk_types.ReplaceRule
    assert te_types.WordJobResult is dk_types.WordJobResult
