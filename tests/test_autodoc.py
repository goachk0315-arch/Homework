"""Automated unit & integration tests for AutoDocSummarizer."""

from __future__ import annotations

from pathlib import Path
import zipfile

import pytest
from docx import Document

import cli
from src.exporter import build_docx_bytes, build_markdown_str, export_report
from src.parser import (
    DocumentParseError,
    extract_date,
    parse_bytes,
    parse_directory,
    parse_file,
)
from src.summarizer import summarize_all, summarize_document

BASE_DIR = Path(__file__).resolve().parent.parent
SAMPLE_DIR = BASE_DIR / "sample_docs"


def test_sample_directory_parses_all_files_including_edge_cases():
    docs, errors = parse_directory(SAMPLE_DIR)
    assert errors == []
    assert len(docs) >= 10

    parsed_names = {d.file_name for d in docs}
    assert "edge_empty_corrupt.hwpx" in parsed_names

    edge_hwpx = next(d for d in docs if d.file_name == "edge_empty_corrupt.hwpx")
    assert "[빈 문서/손상 파일]" in edge_hwpx.content
    assert "[빈 문서/손상 파일]" in edge_hwpx.title
    assert edge_hwpx.metadata.get("recovery_status") == "empty_document"
    assert edge_hwpx.metadata.get("parse_note") == "[빈 문서/손상 파일]"
    assert edge_hwpx.metadata.get("xml_fallback_used") is True

    fmt_counts = {}
    for d in docs:
        fmt_counts[d.file_format] = fmt_counts.get(d.file_format, 0) + 1

    assert fmt_counts[".txt"] >= 3
    assert fmt_counts[".md"] >= 3
    assert fmt_counts[".xlsx"] >= 2
    assert fmt_counts[".hwpx"] >= 2


def test_hwpx_multistage_xml_partial_recovery_and_empty_fallback(tmp_path: Path):
    # Stage 2: Malformed/unclosed XML containing real Korean/English text
    partial_hwpx = tmp_path / "partial_broken.hwpx"
    broken_xml_with_text = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<hs:sec xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" '
        'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph">'
        '<hp:p><hp:run><hp:t>긴급 설비 점검 복구 테스트 보고서</hp:t></hp:run></hp:p>'
        '<hp:p><hp:run><hp:t>작성일: 2026-12-09</hp:t></hp:run></hp:p>'
        '<hp:p><hp:run><hp:t>[이슈] 보일러 3호기 압력 센서 3.8 bar 이상 감지 및 교체 필요</hp:t>'
        '<hp:p><hp:run><t>API 연동 상태 정상 99.2%</t>'  # Unclosed tags intentionally
    )
    with zipfile.ZipFile(partial_hwpx, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("mimetype", "application/hwp+zip", compress_type=zipfile.ZIP_STORED)
        zf.writestr("Contents/section0.xml", broken_xml_with_text)

    doc = parse_file(partial_hwpx)
    assert doc.metadata.get("recovery_status") == "xml_partial_recovered"
    assert doc.metadata.get("parse_note") == "[XML 부분 복구됨]"
    assert "[XML 부분 복구됨]" in doc.title
    assert "보일러 3호기 압력 센서" in doc.content
    assert "API 연동 상태 정상 99.2%" in doc.content

    summary = summarize_document(doc)
    assert any("[XML 부분 복구됨]" in line for line in summary.three_line_summary)
    assert summary.counts_by_status["이슈"] >= 1

    report = summarize_all([doc])
    md_text = build_markdown_str(report)
    assert "[XML 부분 복구됨]" in md_text

    # Stage 3: Valid XML with completely empty text
    empty_xml_hwpx = tmp_path / "valid_empty.hwpx"
    with zipfile.ZipFile(empty_xml_hwpx, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("mimetype", "application/hwp+zip", compress_type=zipfile.ZIP_STORED)
        zf.writestr(
            "Contents/section0.xml",
            '<?xml version="1.0" encoding="UTF-8"?><hs:sec xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section"/>',
        )

    empty_doc = parse_file(empty_xml_hwpx)
    assert empty_doc.metadata.get("recovery_status") == "empty_document"
    assert "[빈 문서/손상 파일]" in empty_doc.content
    empty_summary = summarize_document(empty_doc)
    assert any("[빈 문서/손상 파일]" in line for line in empty_summary.three_line_summary)


def test_cp949_encoding_auto_detection():
    cp949_file = SAMPLE_DIR / "02_materials_warehouse_log.txt"
    doc = parse_file(cp949_file)
    assert doc.encoding.lower() in {"cp949", "euc-kr"}
    assert "자재 창고" in doc.title
    assert doc.category == "물자/운영"
    assert doc.date.endswith("-12-06")


def test_irregular_date_normalization():
    assert extract_date("작성일: 20261205")[0] == "2026-12-05"
    assert extract_date("작성일자: 12월 6일", default_year=2026)[0] == "2026-12-06"
    assert extract_date("일시: 2026. 12. 4.")[0] == "2026-12-04"
    assert extract_date("작성일: 2026년 12월 7일")[0] == "2026-12-07"
    assert extract_date("일시: 26/12/08")[0] == "2026-12-08"


def test_hwpx_and_xlsx_table_extraction():
    hwpx_doc = parse_file(SAMPLE_DIR / "09_network_server_tech_report.hwpx")
    assert hwpx_doc.category == "데이터/기술"
    assert hwpx_doc.date == "2026-12-07"
    assert len(hwpx_doc.tables) == 1
    assert hwpx_doc.tables[0].row_count == 4

    xlsx_doc = parse_file(SAMPLE_DIR / "07_equipment_inspection_checklist.xlsx")
    assert xlsx_doc.category == "설비/장비"
    assert len(xlsx_doc.tables) == 2
    assert xlsx_doc.tables[0].title == "장비점검현황"


def test_csv_parsing_and_summarization():
    csv_text = "장비명,위치,가동률(%),상태,비고\n보일러1호,기계실,96.5,정상,양호\n펌프2호,지하,72.0,불량,[이슈] 누수 발생\n"
    doc = parse_bytes("pump_log.csv", csv_text.encode("cp949"))
    assert doc.file_format == ".csv"
    assert doc.encoding.lower() in {"cp949", "euc-kr"}
    assert len(doc.tables) == 1
    summary = summarize_document(doc)
    assert len(summary.three_line_summary) == 3
    assert summary.counts_by_status["이슈"] >= 1


def test_corrupted_and_empty_files_handled_gracefully(tmp_path: Path):
    empty_txt = tmp_path / "empty.txt"
    empty_txt.write_bytes(b"")

    broken_xlsx = tmp_path / "broken.xlsx"
    broken_xlsx.write_bytes(b"not a valid zip file")

    broken_hwpx = tmp_path / "broken.hwpx"
    broken_hwpx.write_bytes(b"PK\x03\x04corrupted_payload")

    valid_txt = tmp_path / "valid.txt"
    valid_txt.write_text("테스트 점검 메모\n작성일: 2026-12-09\n[이슈] 센서 오류 점검 필요", encoding="utf-8")

    with pytest.raises(DocumentParseError):
        parse_file(empty_txt)
    with pytest.raises(DocumentParseError):
        parse_file(broken_xlsx)
    with pytest.raises(DocumentParseError):
        parse_file(broken_hwpx)

    docs, errors = parse_directory(tmp_path)
    assert len(docs) == 1
    assert len(errors) == 3


def test_summarizer_and_exporters_end_to_end(tmp_path: Path):
    docs, errors = parse_directory(SAMPLE_DIR)
    report = summarize_all(docs, parse_errors=errors)

    assert report.total_documents == len(docs)
    assert report.parse_errors == []
    assert report.status_counts["이슈"] > 0
    assert report.status_counts["진행중"] > 0
    assert report.status_counts["완료"] > 0
    assert len(report.executive_summary) >= 3
    assert len(report.top_keywords) >= 5
    assert len(report.top_metrics) >= 5

    for ds in report.document_summaries:
        assert 1 <= len(ds.three_line_summary) <= 3
        if ds.document.metadata.get("recovery_status") != "empty_document":
            assert len(ds.keywords) >= 2

    saved = export_report(report, output_dir=tmp_path, fmt="all", filename_prefix="test_report")
    assert len(saved) == 2

    md_path = tmp_path / "test_report.md"
    docx_path = tmp_path / "test_report.docx"
    assert md_path.exists() and md_path.stat().st_size > 500
    assert docx_path.exists() and docx_path.stat().st_size > 5000

    # Verify generated .docx opens cleanly and uses '맑은 고딕'
    word_doc = Document(docx_path)
    assert word_doc.styles["Normal"].font.name == "맑은 고딕"
    assert len(word_doc.tables) >= 4

    # Verify in-memory builders match
    assert "# 업무·기술 문서 통합 정리 및 요약 보고서" in build_markdown_str(report)
    assert len(build_docx_bytes(report)) > 5000


def test_cli_end_to_end(tmp_path: Path):
    exit_code = cli.main(
        ["--input", str(SAMPLE_DIR), "--output", str(tmp_path), "--format", "all"]
    )
    assert exit_code == 0
    assert (tmp_path / "integrated_summary_report.md").exists()
    assert (tmp_path / "integrated_summary_report.docx").exists()
