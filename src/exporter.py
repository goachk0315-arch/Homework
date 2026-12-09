"""Export summarized reports to structured Markdown (.md) and styled Word (.docx).

Word (.docx) styling highlights:
- Korean font ('맑은 고딕') applied consistently via styles & w:rFonts (eastAsia/ascii/hAnsi)
- Title header banner + metadata subtitle
- 4-column KPI summary box (핵심 지표 박스)
- Styled summary tables (navy header, zebra striping, subtle borders, cell padding)
- Bullet lists and color-coded status indicators (이슈/진행중/완료)
"""

from __future__ import annotations

import io
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from src.models import IntegratedReport

KOREAN_FONT = "맑은 고딕"

# Color palette (Professional Navy / Slate)
NAVY_HEX = "1B365D"
ACCENT_HEX = "2B5B84"
KPI_BG_HEX = "F0F4F8"
ZEBRA_HEX = "F8FAFC"
BORDER_HEX = "CBD5E1"
CALLOUT_BG_HEX = "EEF4FA"

NAVY_RGB = RGBColor(0x1B, 0x36, 0x5D)
ACCENT_RGB = RGBColor(0x2B, 0x5B, 0x84)
TEXT_RGB = RGBColor(0x1E, 0x29, 0x3B)
MUTED_RGB = RGBColor(0x64, 0x74, 0x8B)
ISSUE_RGB = RGBColor(0xC0, 0x39, 0x2B)
PROGRESS_RGB = RGBColor(0x1D, 0x4E, 0xD8)
DONE_RGB = RGBColor(0x15, 0x80, 0x3D)


def _md_escape(text: str) -> str:
    return text.replace("|", "\\|").replace("\n", " ").strip()


def build_markdown_str(report: IntegratedReport) -> str:
    """Render an IntegratedReport into a clean hierarchical Markdown string."""
    lines: list[str] = []
    total_actions = sum(report.status_counts.values())

    lines.append(f"# {report.report_title}")
    lines.append("")
    lines.append(f"> **생성 일시**: {report.generated_at}  ")
    lines.append(f"> **분석 대상 기간**: {report.period_start} ~ {report.period_end}  ")
    lines.append(
        f"> **분석 문서 수**: 총 {report.total_documents}건 "
        f"({', '.join(f'{k} {v}건' for k, v in report.format_counts.items()) or '없음'})"
    )
    lines.append("")

    # 1. KPI Summary Table
    lines.append("## 1. 핵심 지표 요약 (KPI)")
    lines.append("")
    lines.append("| 총 분석 문서 | 전체 액션 아이템 | 이슈 / 지연 | 진행중 | 완료 | 액션 완료율 |")
    lines.append("| :---: | :---: | :---: | :---: | :---: | :---: |")
    lines.append(
        f"| **{report.total_documents}건** | **{total_actions}건** | "
        f"**{report.status_counts.get('이슈', 0)}건** | "
        f"**{report.status_counts.get('진행중', 0)}건** | "
        f"**{report.status_counts.get('완료', 0)}건** | "
        f"**{report.completion_rate:.1f}%** |"
    )
    lines.append("")

    # 2. Executive Summary
    lines.append("## 2. 전체 종합 요약")
    lines.append("")
    for bullet in report.executive_summary:
        lines.append(f"- {bullet}")
    lines.append("")

    if report.top_keywords:
        kw_badges = " ".join(f"`{kw}`" for kw, _ in report.top_keywords[:10])
        lines.append(f"**핵심 키워드**: {kw_badges}")
        lines.append("")

    # 3. Category Breakdown
    lines.append("## 3. 카테고리별 현황")
    lines.append("")
    if report.category_summaries:
        lines.append("| 카테고리 | 문서 수 | 완료 | 진행중 | 이슈/지연 | 주요 키워드 |")
        lines.append("| :--- | :---: | :---: | :---: | :---: | :--- |")
        for cat, info in report.category_summaries.items():
            kws = ", ".join(info["top_keywords"])
            lines.append(
                f"| **{cat}** | {info['doc_count']}건 | {info['completed']}건 | "
                f"{info['in_progress']}건 | {info['issues']}건 | {_md_escape(kws)} |"
            )
    else:
        lines.append("_카테고리 집계 데이터가 없습니다._")
    lines.append("")

    # 4. Quantitative Highlights
    lines.append("## 4. 주요 정량 수치 하이라이트")
    lines.append("")
    if report.top_metrics:
        for m in report.top_metrics:
            lines.append(f"- **[{m.category}] `{m.value}`** — {m.context} _(출처: {m.source_doc})_")
    else:
        lines.append("_추출된 정량 지표가 없습니다._")
    lines.append("")

    # 5. Action Item & Issue Tracker
    lines.append("## 5. 액션 아이템 및 이슈 트래커")
    lines.append("")
    status_sections = [
        ("이슈", "### 5.1 이슈 및 지연 항목 (우선 조치 필요)"),
        ("진행중", "### 5.2 진행중 항목"),
        ("완료", "### 5.3 완료 항목"),
    ]
    for status_key, heading in status_sections:
        items = report.action_items_by_status.get(status_key, [])
        lines.append(f"{heading} ({len(items)}건)")
        lines.append("")
        if items:
            lines.append("| 태그 | 카테고리 | 내용 | 출처 문서 | 일자 |")
            lines.append("| :---: | :---: | :--- | :--- | :---: |")
            for item in items:
                lines.append(
                    f"| `{_md_escape(item.tag)}` | {_md_escape(item.category)} | "
                    f"{_md_escape(item.description)} | {_md_escape(item.source_doc)} | {item.date} |"
                )
        else:
            lines.append("_해당 항목 없음_")
        lines.append("")

    # 6. Document-by-Document 3-Line Summaries
    lines.append("## 6. 문서별 3줄 핵심 요약")
    lines.append("")
    for idx, ds in enumerate(report.document_summaries, start=1):
        doc = ds.document
        lines.append(f"### 6.{idx}. {doc.title}")
        lines.append("")
        meta_parts = [
            f"**파일명**: `{doc.file_name}`",
            f"**형식**: `{doc.file_format}`",
            f"**카테고리**: `{doc.category}`",
            f"**작성일**: `{doc.date}`",
            f"**인코딩**: `{doc.encoding}`",
        ]
        author = doc.metadata.get("author")
        if author:
            meta_parts.append(f"**작성/담당**: {author}")
        parse_note = doc.metadata.get("parse_note")
        if parse_note:
            meta_parts.append(f"**비고**: `{parse_note}`")
        lines.append("- " + " | ".join(meta_parts))
        if ds.keywords:
            lines.append("- **핵심 키워드**: " + ", ".join(f"`{k}`" for k in ds.keywords))
        lines.append(
            f"- **액션 현황**: 완료 {ds.counts_by_status['완료']}건 / "
            f"진행중 {ds.counts_by_status['진행중']}건 / "
            f"이슈·지연 {ds.counts_by_status['이슈']}건"
        )
        lines.append("")
        lines.append("**[3줄 핵심 요약]**")
        for s_idx, sent in enumerate(ds.three_line_summary, start=1):
            lines.append(f"{s_idx}. {sent}")
        lines.append("")
        if ds.metrics:
            lines.append("**[주요 수치]** " + " · ".join(f"`{m.value}`" for m in ds.metrics[:4]))
            lines.append("")

    # 7. Parse Errors (if any)
    if report.parse_errors:
        lines.append("## 7. 파싱 제외 / 오류 파일 내역")
        lines.append("")
        lines.append("| 파일명 | 오류 사유 |")
        lines.append("| :--- | :--- |")
        for err in report.parse_errors:
            lines.append(f"| `{_md_escape(err.file_name)}` | {_md_escape(err.reason)} |")
        lines.append("")

    return "\n".join(lines).strip() + "\n"


# ---------------------------------------------------------------------------
# Word (.docx) styling helpers
# ---------------------------------------------------------------------------

def _apply_run_font(
    run,
    size_pt: float = 10.0,
    bold: bool = False,
    color: RGBColor | None = None,
    font_name: str = KOREAN_FONT,
) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)
    rFonts.set(qn("w:cs"), font_name)


def _set_style_korean_font(style, font_name: str = KOREAN_FONT) -> None:
    style.font.name = font_name
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)
    rFonts.set(qn("w:cs"), font_name)


def _set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def _set_cell_margins(cell, top: int = 90, bottom: int = 90, left: int = 120, right: int = 120) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_table_borders(table, color_hex: str = BORDER_HEX) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
        f'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'  <w:left w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def _set_kpi_card_borders(cell, top_hex: str = ACCENT_HEX) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="18" w:space="0" w:color="{top_hex}"/>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'  <w:left w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)


def _add_section_heading(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    # Subtle bottom border under section title
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="3" w:color="{NAVY_HEX}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)
    run = p.add_run(title)
    _apply_run_font(run, size_pt=13, bold=True, color=NAVY_RGB)


def _add_bullet_item(doc: Document, text: str, bold_prefix: str = "", size_pt: float = 9.5) -> None:
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(1.5)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.line_spacing = 1.2
    if bold_prefix:
        r_pre = p.add_run(bold_prefix)
        _apply_run_font(r_pre, size_pt=size_pt, bold=True, color=NAVY_RGB)
    r_body = p.add_run(text)
    _apply_run_font(r_body, size_pt=size_pt, bold=False, color=TEXT_RGB)


def _add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths_cm: list[float] | None = None,
    status_col_idx: int | None = None,
) -> None:
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _set_table_borders(table)

    # Header row
    hdr_row = table.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))  # Repeat table header across pages

    for c_idx, h_text in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        if col_widths_cm and c_idx < len(col_widths_cm):
            cell.width = Cm(col_widths_cm[c_idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(cell, NAVY_HEX)
        _set_cell_margins(cell, top=100, bottom=100, left=100, right=100)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h_text)
        _apply_run_font(r, size_pt=9.0, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))

    # Data rows
    for r_idx, row_vals in enumerate(rows):
        row = table.rows[r_idx + 1]
        is_even = r_idx % 2 == 1
        for c_idx, val in enumerate(row_vals):
            cell = row.cells[c_idx]
            if col_widths_cm and c_idx < len(col_widths_cm):
                cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if is_even:
                _set_cell_shading(cell, ZEBRA_HEX)
            _set_cell_margins(cell, top=75, bottom=75, left=100, right=100)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15

            color = TEXT_RGB
            bold = False
            if status_col_idx is not None and c_idx == status_col_idx:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                bold = True
                if any(k in val for k in ("이슈", "지연", "불량", "긴급")):
                    color = ISSUE_RGB
                elif any(k in val for k in ("진행", "할일")):
                    color = PROGRESS_RGB
                elif "완료" in val:
                    color = DONE_RGB

            r = p.add_run(val)
            _apply_run_font(r, size_pt=8.8, bold=bold, color=color)


def build_docx_bytes(report: IntegratedReport) -> bytes:
    """Build a professionally styled Korean Word (.docx) report and return bytes."""
    doc = Document()

    # Page margins (A4 portrait with balanced margins -> usable width ~17.0 cm)
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)

        # Header & Footer
        hdr_p = section.header.paragraphs[0]
        hdr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hdr_r = hdr_p.add_run(f"AutoDocSummarizer | {report.report_title}")
        _apply_run_font(hdr_r, size_pt=8.0, color=MUTED_RGB)

        ftr_p = section.footer.paragraphs[0]
        ftr_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ftr_r = ftr_p.add_run(f"자동 생성 보고서 · 생성일시: {report.generated_at}")
        _apply_run_font(ftr_r, size_pt=8.0, color=MUTED_RGB)

    # Configure base styles with Korean font (맑은 고딕)
    for style_name in ("Normal", "List Bullet"):
        if style_name in doc.styles:
            _set_style_korean_font(doc.styles[style_name], KOREAN_FONT)
            doc.styles[style_name].font.size = Pt(9.5)

    # --- Title Banner ---
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner_tbl.autofit = False
    b_cell = banner_tbl.rows[0].cells[0]
    b_cell.width = Cm(17.0)
    _set_cell_shading(b_cell, NAVY_HEX)
    _set_cell_margins(b_cell, top=180, bottom=180, left=220, right=220)

    bp1 = b_cell.paragraphs[0]
    bp1.paragraph_format.space_before = Pt(0)
    bp1.paragraph_format.space_after = Pt(4)
    r_title = bp1.add_run(report.report_title)
    _apply_run_font(r_title, size_pt=16.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))

    bp2 = b_cell.add_paragraph()
    bp2.paragraph_format.space_before = Pt(0)
    bp2.paragraph_format.space_after = Pt(0)
    fmt_str = ", ".join(f"{k} {v}건" for k, v in report.format_counts.items()) or "없음"
    r_sub = bp2.add_run(
        f"대상 기간: {report.period_start} ~ {report.period_end}   |   "
        f"생성 일시: {report.generated_at}   |   포맷 구성: {fmt_str}"
    )
    _apply_run_font(r_sub, size_pt=8.8, color=RGBColor(0xDC, 0xE7, 0xF5))

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(4)
    spacer.paragraph_format.space_after = Pt(2)

    # --- 1. KPI Metric Box (핵심 지표 박스) ---
    total_actions = sum(report.status_counts.values())
    kpi_items = [
        ("총 분석 문서", f"{report.total_documents}건", NAVY_HEX, NAVY_RGB),
        ("전체 액션 아이템", f"{total_actions}건", ACCENT_HEX, ACCENT_RGB),
        ("이슈 / 지연 항목", f"{report.status_counts.get('이슈', 0)}건", "C0392B", ISSUE_RGB),
        ("액션 완료율", f"{report.completion_rate:.1f}%", "15803D", DONE_RGB),
    ]
    kpi_tbl = doc.add_table(rows=1, cols=4)
    kpi_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    kpi_tbl.autofit = False
    for idx, (label, value, border_hex, val_rgb) in enumerate(kpi_items):
        cell = kpi_tbl.rows[0].cells[idx]
        cell.width = Cm(4.25)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(cell, KPI_BG_HEX)
        _set_kpi_card_borders(cell, top_hex=border_hex)
        _set_cell_margins(cell, top=110, bottom=110, left=100, right=100)

        p_lbl = cell.paragraphs[0]
        p_lbl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_lbl.paragraph_format.space_before = Pt(0)
        p_lbl.paragraph_format.space_after = Pt(3)
        r_lbl = p_lbl.add_run(label)
        _apply_run_font(r_lbl, size_pt=8.5, bold=True, color=MUTED_RGB)

        p_val = cell.add_paragraph()
        p_val.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_val.paragraph_format.space_before = Pt(0)
        p_val.paragraph_format.space_after = Pt(0)
        r_val = p_val.add_run(value)
        _apply_run_font(r_val, size_pt=15.0, bold=True, color=val_rgb)

    # --- 2. Executive Summary ---
    _add_section_heading(doc, "1. 전체 종합 요약 (Executive Summary)")
    for bullet in report.executive_summary:
        _add_bullet_item(doc, bullet, size_pt=9.5)

    # --- 3. Category Summary Table ---
    _add_section_heading(doc, "2. 카테고리별 현황 요약")
    if report.category_summaries:
        cat_rows = [
            [
                cat,
                f"{info['doc_count']}건",
                f"{info['completed']}건",
                f"{info['in_progress']}건",
                f"{info['issues']}건",
                ", ".join(info["top_keywords"]),
            ]
            for cat, info in report.category_summaries.items()
        ]
        _add_styled_table(
            doc,
            headers=["카테고리", "문서 수", "완료", "진행중", "이슈/지연", "핵심 키워드"],
            rows=cat_rows,
            col_widths_cm=[2.6, 1.8, 1.6, 1.8, 2.0, 7.2],
        )

    # --- 4. Quantitative Highlights ---
    _add_section_heading(doc, "3. 주요 정량 수치 하이라이트")
    if report.top_metrics:
        for m in report.top_metrics[:10]:
            _add_bullet_item(
                doc,
                f"{m.context} (출처: {m.source_doc})",
                bold_prefix=f"[{m.category} · {m.value}] ",
                size_pt=9.2,
            )
    else:
        p = doc.add_paragraph()
        r = p.add_run("추출된 주요 정량 지표가 없습니다.")
        _apply_run_font(r, size_pt=9.5, color=MUTED_RGB)

    # --- 5. Action Item & Issue Tracker Table ---
    _add_section_heading(doc, "4. 액션 아이템 및 이슈 트래커")
    action_rows: list[list[str]] = []
    for status_key in ("이슈", "진행중", "완료"):
        for item in report.action_items_by_status.get(status_key, []):
            action_rows.append(
                [
                    f"{status_key} {item.tag}",
                    item.category,
                    item.description,
                    item.source_doc,
                    item.date,
                ]
            )
    if action_rows:
        _add_styled_table(
            doc,
            headers=["상태 / 태그", "카테고리", "액션 아이템 / 이슈 내용", "출처 문서", "작성일"],
            rows=action_rows,
            col_widths_cm=[2.5, 2.1, 6.7, 3.7, 2.0],
            status_col_idx=0,
        )
    else:
        p = doc.add_paragraph()
        r = p.add_run("추출된 액션 아이템이 없습니다.")
        _apply_run_font(r, size_pt=9.5, color=MUTED_RGB)

    # --- 6. Document-by-Document 3-Line Summaries ---
    _add_section_heading(doc, "5. 문서별 3줄 핵심 요약")

    # Quick document index table first
    if report.document_summaries:
        overview_rows = [
            [
                str(idx),
                ds.document.title,
                ds.document.category,
                ds.document.file_format,
                ds.document.date,
                f"완료 {ds.counts_by_status['완료']} / 진행 {ds.counts_by_status['진행중']} / 이슈 {ds.counts_by_status['이슈']}",
            ]
            for idx, ds in enumerate(report.document_summaries, start=1)
        ]
        _add_styled_table(
            doc,
            headers=["No", "문서 제목", "카테고리", "형식", "작성일", "액션 현황"],
            rows=overview_rows,
            col_widths_cm=[1.0, 5.8, 2.2, 1.5, 2.3, 4.2],
        )

    for idx, ds in enumerate(report.document_summaries, start=1):
        d = ds.document
        p_doc = doc.add_paragraph()
        p_doc.paragraph_format.space_before = Pt(10)
        p_doc.paragraph_format.space_after = Pt(2)
        p_doc.paragraph_format.keep_with_next = True
        r_idx = p_doc.add_run(f"5.{idx}. {d.title}")
        _apply_run_font(r_idx, size_pt=10.5, bold=True, color=ACCENT_RGB)

        p_meta = doc.add_paragraph()
        p_meta.paragraph_format.space_before = Pt(0)
        p_meta.paragraph_format.space_after = Pt(3)
        kw_str = ", ".join(ds.keywords[:5]) if ds.keywords else "-"
        parse_note = d.metadata.get("parse_note")
        note_part = f" | 비고: {parse_note}" if parse_note else ""
        r_meta = p_meta.add_run(
            f"파일: {d.file_name} ({d.file_format}, {d.encoding}) | "
            f"분류: {d.category} | 일자: {d.date} | 키워드: {kw_str}{note_part}"
        )
        _apply_run_font(r_meta, size_pt=8.3, color=MUTED_RGB)

        for line in ds.three_line_summary:
            _add_bullet_item(doc, line, size_pt=9.2)

    # --- 7. Parse Errors Section (if any) ---
    if report.parse_errors:
        _add_section_heading(doc, "6. 파싱 제외 / 오류 파일 내역")
        err_rows = [[e.file_name, e.reason] for e in report.parse_errors]
        _add_styled_table(
            doc,
            headers=["파일명", "오류 사유"],
            rows=err_rows,
            col_widths_cm=[5.0, 12.0],
        )

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def export_markdown(report: IntegratedReport, output_path: str | Path) -> Path:
    """Save Markdown summary report to disk."""
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    md_text = build_markdown_str(report)
    path.write_text(md_text, encoding="utf-8")
    return path


def export_docx(report: IntegratedReport, output_path: str | Path) -> Path:
    """Save Word (.docx) summary report to disk."""
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    docx_bytes = build_docx_bytes(report)
    path.write_bytes(docx_bytes)
    return path


def export_report(
    report: IntegratedReport,
    output_dir: str | Path = "output",
    fmt: str = "all",
    filename_prefix: str = "integrated_summary_report",
) -> list[Path]:
    """Export report in requested format ('md', 'docx', or 'all') into output_dir."""
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    fmt_low = fmt.lower()
    saved: list[Path] = []

    if fmt_low in {"md", "all"}:
        saved.append(export_markdown(report, out_dir / f"{filename_prefix}.md"))
    if fmt_low in {"docx", "all"}:
        saved.append(export_docx(report, out_dir / f"{filename_prefix}.docx"))

    if not saved:
        raise ValueError(f"지원하지 않는 출력 형식입니다: {fmt} (가능한 값: md, docx, all)")
    return saved
