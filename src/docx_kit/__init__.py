"""
docx_kit — Python Word / DOCX 生成、排版与质检工具包 (DOCX Generation, Styling, Table Layout & Inspection)
"""

from importlib.metadata import PackageNotFoundError, version as _pkg_version

try:
    # 版本号唯一事实来源为已安装发行包的元数据，避免源码硬编码与实际制品版本脱节
    try:
        __version__ = _pkg_version("tilo-docx-kit")
    except PackageNotFoundError:
        try:
            __version__ = _pkg_version("docx-kit")
        except PackageNotFoundError:
            __version__ = _pkg_version("tilo-export")
except PackageNotFoundError:  # pragma: no cover - 源码直跑（未安装）场景
    __version__ = "0.0.0"

from .doc_normalizer import (
    DocumentFormatOptions,
    DocumentNormalizationResult,
    format_party_blocks,
    normalize_document_markdown,
)
from .docx_builder import DocxBuilder
from .docx_comments import append_native_comments
from .docx_header_footer import (
    setup_footer,
    setup_footer_with_watermark,
    setup_header,
    setup_judicial_footer,
    setup_judicial_header,
)
from .genre_profiles import (
    DOC_GENRE_VALUES,
    DocGenre,
    coerce_doc_genre,
)
from .docx_html_parser import parse_html_to_docx
from .docx_judicial_parser import (
    parse_judicial_markdown_to_docx,
    sanitize_initial_headings,
)
from .docx_markdown_parser import (
    parse_markdown_to_docx,
)
from .docx_parse_helpers import (
    add_table_to_doc,
)
from .docx_table_layout import (
    allocate_column_widths,
    analyze_column_densities,
    analyze_column_details,
    apply_table_widths,
    get_printable_page_width_inches,
    layout_table_widths,
)
from .docx_table_styler import (
    apply_table_header,
    insert_evidence_image_preview,
    merge_and_format_group_row,
    populate_row_cells,
    set_cell_border,
    set_cell_margins,
    set_table_col_widths,
)
from .docx_tiptap_parser import (
    parse_json_to_docx,
)
from .docx_script_kit import LegalDocxBuilder
from .docx_inspector import evaluate_docx, read_refine_round, run_pae_refine_cycle
from .docx_table_renderer import render_table
from .genre_profiles import genre_features, resolve_doc_genre
from .template_config import resolve_genre_template
from .document_style_profile import profile_from_template_settings
from .template_style_profile import (
    STARTER_TEMPLATE_FILENAME,
    apply_style_profile_to_document,
    build_starter_template_docx,
    extract_template_style_profile,
    extract_template_style_profile_from_document,
)
from .draftsman import Draftsman
from .template_config import (
    DOCUMENT_TEMPLATE_CONFIG,
    DocumentTemplateConfig,
    get_document_template_config,
    get_document_template_instance,
    get_judicial_document_template,
)

__all__ = [
    "DOCUMENT_TEMPLATE_CONFIG",
    "DOC_GENRE_VALUES",
    "DocGenre",
    "DocumentFormatOptions",
    "DocumentNormalizationResult",
    "DocumentTemplateConfig",
    "DocxBuilder",
    "LegalDocxBuilder",
    "STARTER_TEMPLATE_FILENAME",
    "Draftsman",
    "__version__",
    "apply_style_profile_to_document",
    "build_starter_template_docx",
    "evaluate_docx",
    "extract_template_style_profile",
    "extract_template_style_profile_from_document",
    "genre_features",
    "render_table",
    "resolve_doc_genre",
    "resolve_genre_template",
    "read_refine_round",
    "run_pae_refine_cycle",
    "add_table_to_doc",
    "allocate_column_widths",
    "analyze_column_densities",
    "analyze_column_details",
    "apply_table_header",
    "apply_table_widths",
    "coerce_doc_genre",
    "format_party_blocks",
    "get_document_template_config",
    "get_document_template_instance",
    "get_judicial_document_template",
    "get_printable_page_width_inches",
    "insert_evidence_image_preview",
    "layout_table_widths",
    "merge_and_format_group_row",
    "normalize_document_markdown",
    "parse_html_to_docx",
    "parse_json_to_docx",
    "parse_judicial_markdown_to_docx",
    "parse_markdown_to_docx",
    "populate_row_cells",
    "profile_from_template_settings",
    "sanitize_initial_headings",
    "set_cell_border",
    "set_cell_margins",
    "set_table_col_widths",
    "setup_footer",
    "setup_footer_with_watermark",
    "setup_header",
    "setup_judicial_footer",
    "setup_judicial_header",
    "append_native_comments",
]
