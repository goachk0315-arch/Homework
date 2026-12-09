"""Streamlit web application for AutoDocSummarizer.

Run with:
    streamlit run app.py
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import streamlit as st

from src.exporter import build_docx_bytes, build_markdown_str, export_report
from src.models import ParseErrorInfo, ParsedDocument
from src.parser import DocumentParseError, SUPPORTED_EXTENSIONS, parse_bytes, parse_directory
from src.summarizer import summarize_all

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_SAMPLE_DIR = BASE_DIR / "sample_docs"
DEFAULT_OUTPUT_DIR = BASE_DIR / "output"

st.set_page_config(
    page_title="AutoDocSummarizer — 다중 포맷 문서 자동 정리·요약",
    page_icon="📑",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Subtle custom styling for KPI cards and badges
st.markdown(
    """
    <style>
    .kpi-card {
        background-color: #f8fafc;
        border: 1px solid #cbd5e1;
        border-top: 4px solid #1b365d;
        border-radius: 8px;
        padding: 14px 16px;
        text-align: center;
    }
    .kpi-card.issue { border-top-color: #c0392b; }
    .kpi-card.done  { border-top-color: #15803d; }
    .kpi-card.info  { border-top-color: #2b5b84; }
    .kpi-label { font-size: 0.85rem; color: #64748b; font-weight: 600; margin-bottom: 4px; }
    .kpi-value { font-size: 1.7rem; font-weight: 700; color: #1e293b; }
    .kw-pill {
        display: inline-block;
        background-color: #eef4fa;
        color: #1b365d;
        border: 1px solid #cbd5e1;
        border-radius: 14px;
        padding: 2px 10px;
        margin: 2px 4px 2px 0;
        font-size: 0.82rem;
        font-weight: 600;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def _render_kpi_cards(total_docs: int, total_actions: int, issue_cnt: int, completion_rate: float) -> None:
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(
            f'<div class="kpi-card"><div class="kpi-label">총 분석 문서</div>'
            f'<div class="kpi-value">{total_docs}건</div></div>',
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            f'<div class="kpi-card info"><div class="kpi-label">전체 액션 아이템</div>'
            f'<div class="kpi-value">{total_actions}건</div></div>',
            unsafe_allow_html=True,
        )
    with c3:
        st.markdown(
            f'<div class="kpi-card issue"><div class="kpi-label">이슈 / 지연</div>'
            f'<div class="kpi-value" style="color:#c0392b;">{issue_cnt}건</div></div>',
            unsafe_allow_html=True,
        )
    with c4:
        st.markdown(
            f'<div class="kpi-card done"><div class="kpi-label">액션 완료율</div>'
            f'<div class="kpi-value" style="color:#15803d;">{completion_rate:.1f}%</div></div>',
            unsafe_allow_html=True,
        )


def _load_from_folder(folder_path: Path) -> tuple[list[ParsedDocument], list[ParseErrorInfo]]:
    if not folder_path.exists() or not folder_path.is_dir():
        st.error(f"폴더를 찾을 수 없습니다: `{folder_path}`")
        return [], []
    return parse_directory(folder_path)


def _load_from_uploads(uploaded_files) -> tuple[list[ParsedDocument], list[ParseErrorInfo]]:
    docs: list[ParsedDocument] = []
    errors: list[ParseErrorInfo] = []
    for uf in uploaded_files:
        try:
            raw = uf.getvalue()
            docs.append(parse_bytes(uf.name, raw, file_path=uf.name))
        except DocumentParseError as exc:
            errors.append(ParseErrorInfo(file_name=uf.name, file_path=uf.name, reason=str(exc)))
        except Exception as exc:
            errors.append(
                ParseErrorInfo(file_name=uf.name, file_path=uf.name, reason=f"파싱 오류: {exc}")
            )
    return docs, errors


def main() -> None:
    st.title("📑 AutoDocSummarizer")
    st.caption(
        "외부 유료 API 없이 로컬에서 즉시 실행되는 다중 포맷(.txt, .md, .xlsx, .csv, .hwpx) "
        "업무·기술 문서 자동 정리 및 요약 도구"
    )

    # Sidebar controls
    with st.sidebar:
        st.header("1. 문서 입력 방식")
        input_mode = st.radio(
            "입력 소스 선택",
            options=["샘플 폴더 불러오기 (sample_docs)", "파일 직접 업로드 (드래그 앤 드롭)"],
            index=0,
        )

        report_title = st.text_input(
            "통합 보고서 제목",
            value="업무·기술 문서 통합 정리 및 요약 보고서",
        )

        docs: list[ParsedDocument] = []
        errors: list[ParseErrorInfo] = []

        if input_mode.startswith("샘플 폴더"):
            folder_str = st.text_input("로컬 폴더 경로", value=str(DEFAULT_SAMPLE_DIR))
            target_dir = Path(folder_str)
            if st.button("🔄 샘플 폴더 다시 불러오기", width="stretch"):
                st.rerun()
            docs, errors = _load_from_folder(target_dir)
        else:
            allowed_exts = [ext.lstrip(".") for ext in sorted(SUPPORTED_EXTENSIONS)]
            uploaded = st.file_uploader(
                "문서 파일 업로드 (.txt, .md, .xlsx, .csv, .hwpx)",
                type=allowed_exts,
                accept_multiple_files=True,
                help="여러 형식의 업무·기술 문서를 한 번에 드래그 앤 드롭할 수 있습니다.",
            )
            if uploaded:
                docs, errors = _load_from_uploads(uploaded)

        st.divider()
        st.header("2. 필터 옵션")
        if docs:
            all_cats = sorted({d.category for d in docs})
            selected_cats = st.multiselect("카테고리 필터", options=all_cats, default=all_cats)
            all_fmts = sorted({d.file_format for d in docs})
            selected_fmts = st.multiselect("파일 형식 필터", options=all_fmts, default=all_fmts)
            filtered_docs = [
                d for d in docs if d.category in selected_cats and d.file_format in selected_fmts
            ]
        else:
            filtered_docs = []

        st.divider()
        st.caption("지원 형식: `.txt` · `.md` · `.xlsx` · `.csv` · `.hwpx`\n인코딩: UTF-8 / CP949 자동 감지")

    if errors:
        with st.expander(f"⚠️ 파싱 제외 / 오류 파일 ({len(errors)}건)", expanded=False):
            for err in errors:
                st.warning(f"**{err.file_name}**: {err.reason}")

    if not filtered_docs:
        st.info(
            "좌측 사이드바에서 **샘플 폴더(sample_docs)** 를 불러오거나, "
            "**문서 파일(.txt, .md, .xlsx, .csv, .hwpx)** 을 업로드해 주세요."
        )
        return

    report = summarize_all(filtered_docs, parse_errors=errors, report_title=report_title)
    total_actions = sum(report.status_counts.values())

    # Top KPI strip
    _render_kpi_cards(
        total_docs=report.total_documents,
        total_actions=total_actions,
        issue_cnt=report.status_counts.get("이슈", 0),
        completion_rate=report.completion_rate,
    )
    st.markdown("")

    # Main content tabs
    tab_overview, tab_actions, tab_docs, tab_export = st.tabs(
        [
            "📊 통합 종합 보고서",
            "🚨 액션 아이템 & 이슈 트래커",
            "📄 문서별 상세 요약",
            "💾 보고서 다운로드 (.md / .docx)",
        ]
    )

    # --- Tab 1: Integrated Overview ---
    with tab_overview:
        st.subheader("전체 종합 요약 (Executive Summary)")
        for bullet in report.executive_summary:
            st.markdown(f"- {bullet}")

        if report.top_keywords:
            st.markdown("**핵심 키워드**")
            pills = "".join(
                f'<span class="kw-pill">#{kw}</span>' for kw, _ in report.top_keywords[:12]
            )
            st.markdown(pills, unsafe_allow_html=True)

        st.divider()
        col_left, col_right = st.columns([1.2, 1.0])

        with col_left:
            st.subheader("카테고리별 현황")
            if report.category_summaries:
                cat_df = pd.DataFrame(
                    [
                        {
                            "카테고리": cat,
                            "문서 수": info["doc_count"],
                            "완료": info["completed"],
                            "진행중": info["in_progress"],
                            "이슈/지연": info["issues"],
                            "주요 키워드": ", ".join(info["top_keywords"]),
                        }
                        for cat, info in report.category_summaries.items()
                    ]
                )
                st.dataframe(cat_df, width="stretch", hide_index=True)

        with col_right:
            st.subheader("카테고리별 액션 분포")
            if report.category_summaries:
                chart_df = pd.DataFrame(
                    {
                        "완료": [v["completed"] for v in report.category_summaries.values()],
                        "진행중": [v["in_progress"] for v in report.category_summaries.values()],
                        "이슈/지연": [v["issues"] for v in report.category_summaries.values()],
                    },
                    index=list(report.category_summaries.keys()),
                )
                st.bar_chart(chart_df, height=240)

        st.divider()
        st.subheader("주요 정량 수치 하이라이트")
        if report.top_metrics:
            for m in report.top_metrics:
                st.markdown(
                    f"- **[{m.category}] `{m.value}`** — {m.context} _(출처: {m.source_doc})_"
                )
        else:
            st.caption("추출된 정량 수치 하이라이트가 없습니다.")

    # --- Tab 2: Action Items & Issues ---
    with tab_actions:
        st.subheader("액션 아이템 및 이슈 트래커")
        status_choice = st.segmented_control(
            "상태 필터",
            options=["전체", "이슈", "진행중", "완료"],
            default="전체",
        )
        rows = []
        target_statuses = ["이슈", "진행중", "완료"] if status_choice in (None, "전체") else [status_choice]
        for st_key in target_statuses:
            for item in report.action_items_by_status.get(st_key, []):
                badge = "🔴 이슈/지연" if st_key == "이슈" else ("🔵 진행중" if st_key == "진행중" else "🟢 완료")
                rows.append(
                    {
                        "상태": badge,
                        "태그": item.tag,
                        "카테고리": item.category,
                        "내용": item.description,
                        "출처 문서": item.source_doc,
                        "작성일": item.date,
                    }
                )
        if rows:
            st.dataframe(pd.DataFrame(rows), width="stretch", hide_index=True)
        else:
            st.info("선택한 조건에 해당하는 액션 아이템이 없습니다.")

    # --- Tab 3: Document-by-Document Detail ---
    with tab_docs:
        st.subheader(f"문서별 3줄 핵심 요약 ({len(report.document_summaries)}건)")
        for idx, ds in enumerate(report.document_summaries, start=1):
            d = ds.document
            parse_note = d.metadata.get("parse_note")
            note_badge = f"  |  ⚠️ {parse_note}" if parse_note else ""
            header_label = (
                f"[{idx:02d}] {d.title}  |  {d.category}  |  {d.file_format}  |  {d.date}{note_badge}"
            )
            with st.expander(header_label, expanded=(idx <= 2)):
                if parse_note:
                    st.warning(f"파싱 상태 알림: **{parse_note}**")
                m1, m2, m3, m4 = st.columns(4)
                m1.caption(f"**파일명**: `{d.file_name}`")
                m2.caption(f"**인코딩**: `{d.encoding}`")
                m3.caption(f"**작성/담당**: {d.metadata.get('author') or '-'}")
                m4.caption(
                    f"**액션**: 완료 {ds.counts_by_status['완료']} / "
                    f"진행 {ds.counts_by_status['진행중']} / "
                    f"이슈 {ds.counts_by_status['이슈']}"
                )

                st.markdown("**3줄 핵심 요약**")
                for s_idx, sent in enumerate(ds.three_line_summary, start=1):
                    st.markdown(f"{s_idx}. {sent}")

                if ds.keywords:
                    pills = "".join(f'<span class="kw-pill">{kw}</span>' for kw in ds.keywords)
                    st.markdown("**키워드:** " + pills, unsafe_allow_html=True)

                if ds.metrics:
                    st.markdown("**정량 수치 하이라이트**")
                    for met in ds.metrics:
                        st.markdown(f"- `{met.value}` — {met.context}")

                if d.tables:
                    st.markdown(f"**추출된 표 데이터 ({len(d.tables)}개)**")
                    for tbl in d.tables:
                        st.caption(f"표: {tbl.title} ({tbl.row_count}행)")
                        if tbl.headers and tbl.rows:
                            df_tbl = pd.DataFrame(tbl.rows, columns=tbl.headers)
                            st.dataframe(df_tbl, width="stretch", hide_index=True)

                with st.popover("원문 텍스트 보기"):
                    st.text(d.content)

    # --- Tab 4: Preview & Download ---
    with tab_export:
        st.subheader("통합 보고서 미리보기 및 다운로드")
        md_content = build_markdown_str(report)
        docx_bytes = build_docx_bytes(report)

        dl1, dl2, dl3 = st.columns(3)
        with dl1:
            st.download_button(
                label="⬇️ Markdown (.md) 다운로드",
                data=md_content.encode("utf-8"),
                file_name="integrated_summary_report.md",
                mime="text/markdown",
                width="stretch",
                type="primary",
            )
        with dl2:
            st.download_button(
                label="⬇️ Word (.docx) 보고서 다운로드",
                data=docx_bytes,
                file_name="integrated_summary_report.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                width="stretch",
                type="primary",
            )
        with dl3:
            if st.button("💾 output/ 폴더에 즉시 저장 (.md & .docx)", width="stretch"):
                saved = export_report(report, output_dir=DEFAULT_OUTPUT_DIR, fmt="all")
                st.success("저장 완료: " + ", ".join(f"`{p.name}`" for p in saved))

        st.divider()
        st.markdown("### Markdown 보고서 미리보기")
        st.markdown(md_content)


if __name__ == "__main__":
    main()
