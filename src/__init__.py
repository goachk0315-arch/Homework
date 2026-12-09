"""AutoDocSummarizer core package."""

from src.models import (
    ActionItem,
    DocumentSummary,
    IntegratedReport,
    MetricHighlight,
    ParsedDocument,
    ParseErrorInfo,
    TableData,
)
from src.parser import (
    DocumentParseError,
    SUPPORTED_EXTENSIONS,
    parse_bytes,
    parse_directory,
    parse_file,
)
from src.summarizer import summarize_all, summarize_document
from src.exporter import (
    build_docx_bytes,
    build_markdown_str,
    export_docx,
    export_markdown,
    export_report,
)

__all__ = [
    "ActionItem",
    "DocumentParseError",
    "DocumentSummary",
    "IntegratedReport",
    "MetricHighlight",
    "ParseErrorInfo",
    "ParsedDocument",
    "SUPPORTED_EXTENSIONS",
    "TableData",
    "build_docx_bytes",
    "build_markdown_str",
    "export_docx",
    "export_markdown",
    "export_report",
    "parse_bytes",
    "parse_directory",
    "parse_file",
    "summarize_all",
    "summarize_document",
]
