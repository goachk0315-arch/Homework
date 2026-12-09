"""Shared data models for AutoDocSummarizer."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any


@dataclass
class TableData:
    """Structured table extracted from Markdown, Excel, CSV, or HWPX."""

    title: str
    headers: list[str]
    rows: list[list[str]]

    @property
    def row_count(self) -> int:
        return len(self.rows)

    @property
    def col_count(self) -> int:
        if self.headers:
            return len(self.headers)
        return max((len(r) for r in self.rows), default=0)


@dataclass
class ParsedDocument:
    """Normalized representation of a parsed document."""

    file_name: str
    file_path: str
    file_format: str
    title: str
    date: str
    raw_date: str
    category: str
    content: str
    tables: list[TableData] = field(default_factory=list)
    encoding: str = "utf-8"
    metadata: dict[str, Any] = field(default_factory=dict)


@dataclass
class ParseErrorInfo:
    """Information about a file that failed to parse."""

    file_name: str
    file_path: str
    reason: str


@dataclass
class ActionItem:
    """Action item or issue extracted from document text or tables."""

    status: str  # "완료" | "진행중" | "이슈"
    tag: str
    description: str
    source_doc: str
    source_file: str
    category: str
    date: str


@dataclass
class MetricHighlight:
    """Quantitative metric highlight extracted from a document."""

    value: str
    context: str
    source_doc: str
    category: str


@dataclass
class DocumentSummary:
    """Summary output for an individual document."""

    document: ParsedDocument
    three_line_summary: list[str]
    keywords: list[str]
    action_items: list[ActionItem]
    metrics: list[MetricHighlight]
    counts_by_status: dict[str, int]


@dataclass
class IntegratedReport:
    """Aggregated weekly/overall summary report across multiple documents."""

    report_title: str
    generated_at: str
    period_start: str
    period_end: str
    total_documents: int
    format_counts: dict[str, int]
    category_counts: dict[str, int]
    status_counts: dict[str, int]
    completion_rate: float
    executive_summary: list[str]
    top_keywords: list[tuple[str, int]]
    top_metrics: list[MetricHighlight]
    action_items_by_status: dict[str, list[ActionItem]]
    category_summaries: dict[str, dict[str, Any]]
    document_summaries: list[DocumentSummary]
    parse_errors: list[ParseErrorInfo] = field(default_factory=list)
