"""docx_kit.word_ops_types — 自包含 Word 作业内核 Pydantic 契约（严格 snake_case）。

说明：
  - 仅使用 `pydantic` 与标准库定义 Word 检查/替换/修订/对比/诊断内核所需的最小模型；
  - 字段名、枚举值与校验规则保持与既有 `word_ops.v1` JSON 信封契约完全同构；
  - 不包含业务侧端云调度信封（如 `WordJobRequest` / `ResolvedWordJob` / `DocResourceRef`）。
"""

from __future__ import annotations

from typing import Any, Dict, List, Literal, Optional

from pydantic import BaseModel, ConfigDict, Field, field_validator

DocResourceRefKind = Literal["cloud_file", "user_template", "local_cas", "local_path"]
ExecutionTarget = Literal["cloud_sandbox", "local_client"]
ExecutionLayer = Literal["structure", "font_static", "render"]
DigestOrigin = Literal["server_verified", "client_reported"]
FindingSeverity = Literal["blocking", "warning", "info"]
WordJobStatus = Literal["ok", "blocked", "error", "timeout", "cancelled"]
WordCompleteness = Literal["complete", "partial_applied", "partial_rescued"]
RevisionResolveStrategy = Literal[
    "accept_all", "reject_all", "by_author", "by_revision_id"
]
RiskObjectKind = Literal[
    "revisions",
    "comments",
    "fields",
    "sdt",
    "headers_footers",
    "footnotes_endnotes",
    "hyperlinks",
    "textboxes_math",
]


class _StrictWordModel(BaseModel):
    model_config = ConfigDict(extra="forbid")


class SourceDigest(_StrictWordModel):
    """作业输入摘要留证条目。"""

    input_index: int = Field(ge=0)
    ref_kind: DocResourceRefKind
    ref_id: Optional[str] = None
    sha256: str = Field(..., pattern=r"^[a-fA-F0-9]{64}$")
    digest_origin: DigestOrigin = "server_verified"

    @field_validator("sha256")
    @classmethod
    def _normalize_sha256(cls, v: str) -> str:
        """将输入摘要 SHA-256 规范化为小写形式。"""
        return v.lower()


class WordFinding(_StrictWordModel):
    """结构化体检、保护与诊断发现条目。"""

    severity: FindingSeverity
    code: str
    layer: str
    location: str = ""
    target: str = ""
    hint: str = ""
    page: Optional[int] = None
    message: str


class WordArtifactMeta(_StrictWordModel):
    """作业产出文件元数据。"""

    artifact_id: Optional[str] = None
    role: str = "generated_file"
    filename: str
    sha256: str = Field(..., pattern=r"^[a-fA-F0-9]{64}$")
    byte_size: int = Field(ge=0)
    is_incomplete_rescue: bool = False
    missing_items: List[str] = Field(default_factory=list)

    @field_validator("sha256")
    @classmethod
    def _normalize_sha256(cls, v: str) -> str:
        """将产出文件 SHA-256 规范化为小写形式。"""
        return v.lower()


class ReplaceRule(_StrictWordModel):
    """单条查找替换规则。"""

    rule_id: str = Field(..., min_length=1, max_length=64)
    find: str = Field(..., min_length=1)
    replace: str = ""
    case_sensitive: bool = True
    full_width_sensitive: bool = True


class WordJobResult(_StrictWordModel):
    """统一 Word 作业结果信封（严格 snake_case）。"""

    schema_version: Literal["word_ops.v1"] = "word_ops.v1"
    job_id: str
    op: str
    status: WordJobStatus
    completeness: WordCompleteness = "complete"
    executor: Optional[ExecutionTarget] = None
    executed_layers: List[ExecutionLayer] = Field(default_factory=list)
    degraded: bool = False
    isolation_level: Optional[str] = None
    source_hashes: Dict[str, str] = Field(default_factory=dict)
    source_digests: List[SourceDigest] = Field(default_factory=list)
    findings: List[WordFinding] = Field(default_factory=list)
    findings_truncated: bool = False
    artifacts: List[WordArtifactMeta] = Field(default_factory=list)
    summary: Dict[str, Any] = Field(default_factory=dict)
    plan_token: Optional[str] = None
    tool_version: Optional[str] = None
    executed_at: Optional[str] = None
    operator_user_id: Optional[str] = None
    error_code: Optional[str] = None
    error_message: Optional[str] = None


__all__ = [
    "DigestOrigin",
    "DocResourceRefKind",
    "ExecutionLayer",
    "ExecutionTarget",
    "FindingSeverity",
    "ReplaceRule",
    "RevisionResolveStrategy",
    "RiskObjectKind",
    "SourceDigest",
    "WordArtifactMeta",
    "WordCompleteness",
    "WordFinding",
    "WordJobResult",
    "WordJobStatus",
]
