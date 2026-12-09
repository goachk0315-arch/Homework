"""Command-line interface for AutoDocSummarizer.

Example usage:
    python cli.py --input sample_docs --format all
    python cli.py --input sample_docs --format md --output output
    python cli.py --input sample_docs/01_facility_hvac_inspection.txt --format docx
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from src.exporter import export_report
from src.models import ParseErrorInfo, ParsedDocument
from src.parser import DocumentParseError, parse_directory, parse_file
from src.summarizer import summarize_all


def _configure_stdio() -> None:
    """Ensure UTF-8 console output on Windows terminals when supported."""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="AutoDocSummarizer",
        description="다중 포맷(.txt, .md, .xlsx, .csv, .hwpx) 업무·기술 문서 자동 정리 및 요약 CLI 도구",
    )
    parser.add_argument(
        "--input",
        "-i",
        required=True,
        help="분석할 입력 폴더 또는 단일 문서 경로 (예: sample_docs)",
    )
    parser.add_argument(
        "--output",
        "-o",
        default="output",
        help="결과 보고서를 저장할 폴더 경로 (기본값: output)",
    )
    parser.add_argument(
        "--format",
        "-f",
        choices=("md", "docx", "all"),
        default="all",
        help="출력 보고서 형식: md, docx, all (기본값: all)",
    )
    parser.add_argument(
        "--title",
        "-t",
        default="업무·기술 문서 통합 정리 및 요약 보고서",
        help="생성할 통합 보고서 제목",
    )
    parser.add_argument(
        "--filename",
        default="integrated_summary_report",
        help="출력 파일명 접두어 (확장자 제외, 기본값: integrated_summary_report)",
    )
    parser.add_argument(
        "--recursive",
        "-r",
        action="store_true",
        help="입력 폴더의 하위 디렉터리까지 재귀 탐색",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    _configure_stdio()
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"[오류] 입력 경로를 찾을 수 없습니다: {input_path}", file=sys.stderr)
        return 1

    docs: list[ParsedDocument] = []
    errors: list[ParseErrorInfo] = []

    if input_path.is_dir():
        docs, errors = parse_directory(input_path, recursive=args.recursive)
    else:
        try:
            docs.append(parse_file(input_path))
        except DocumentParseError as exc:
            errors.append(
                ParseErrorInfo(
                    file_name=input_path.name,
                    file_path=str(input_path),
                    reason=str(exc),
                )
            )

    print("=" * 72)
    print("  AutoDocSummarizer — 다중 포맷 업무·기술 문서 자동 정리 및 요약 도구")
    print("=" * 72)
    print(f"입력 경로 : {input_path.resolve()}")
    print(f"파싱 성공 : {len(docs)}건 | 파싱 오류/제외: {len(errors)}건")
    print("-" * 72)

    if docs:
        for idx, d in enumerate(docs, start=1):
            note_suffix = f" | 비고={d.metadata['parse_note']}" if d.metadata.get("parse_note") else ""
            print(
                f"  [{idx:02d}] {d.file_name} | {d.file_format:<5} | "
                f"{d.category:<6} | {d.date} | enc={d.encoding} | {d.title}{note_suffix}"
            )
    else:
        print("  (파싱된 유효 문서가 없습니다.)")

    if errors:
        print("-" * 72)
        print("[주의] 파싱 실패/제외 파일:")
        for err in errors:
            print(f"  - {err.file_name}: {err.reason}")

    if not docs:
        print("\n[종료] 요약할 문서가 없어 보고서를 생성하지 않았습니다.", file=sys.stderr)
        return 2

    report = summarize_all(docs, parse_errors=errors, report_title=args.title)
    saved_paths = export_report(
        report,
        output_dir=args.output,
        fmt=args.format,
        filename_prefix=args.filename,
    )

    total_actions = sum(report.status_counts.values())
    print("-" * 72)
    print(f"분석 기간   : {report.period_start} ~ {report.period_end}")
    print(
        f"액션 아이템 : 총 {total_actions}건 "
        f"(완료 {report.status_counts.get('완료', 0)} / "
        f"진행중 {report.status_counts.get('진행중', 0)} / "
        f"이슈·지연 {report.status_counts.get('이슈', 0)} | "
        f"완료율 {report.completion_rate:.1f}%)"
    )
    if report.top_keywords:
        print("핵심 키워드 : " + ", ".join(k for k, _ in report.top_keywords[:8]))
    print("-" * 72)
    print("생성된 보고서 파일:")
    for sp in saved_paths:
        size_kb = sp.stat().st_size / 1024
        print(f"  -> {sp.resolve()} ({size_kb:.1f} KB)")
    print("=" * 72)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
