"""Local rule-based & extractive summarization engine for AutoDocSummarizer.

Works 100% locally with zero external API keys:
- Keyword extraction (Korean/English technical terms with stopword & particle filtering)
- Action item classification (완료 / 진행중 / 이슈) from text, checkboxes, tags, and tables
- Quantitative metric highlighting (rates, counts, engineering measurements, table KPIs)
- 3-line extractive/synthesized summary per document
- Integrated weekly/overall executive report across multiple documents
"""

from __future__ import annotations

import math
import re
from collections import Counter
from datetime import datetime
from typing import Any

from src.models import (
    ActionItem,
    DocumentSummary,
    IntegratedReport,
    MetricHighlight,
    ParsedDocument,
    ParseErrorInfo,
    TableData,
)

# Common Korean particles to trim cautiously from longer words
_PARTICLE_SUFFIXES = (
    "에서는", "으로는", "까지의", "부터는", "에서의",
    "에서", "으로", "까지", "부터", "에게", "보다", "처럼", "하고",
    "은", "는", "이", "가", "을", "를", "의", "에", "로", "와", "과", "도", "만",
)

# Words that naturally end with particle-like characters and should NOT be stripped
_KEEP_EXACT = {
    "관리", "정비", "설비", "장비", "대비", "예비", "수리", "처리", "분리",
    "온도", "속도", "강도", "정도", "제도", "년도", "한도",
    "자료", "경로", "회로", "통로", "수로", "도로",
    "결과", "성과", "효과", "초과", "통과", "부과", "점검결과",
    "검토", "보고", "재고", "입고", "출고", "비고", "사고", "경고", "문서고",
    "조치", "설치", "배치", "위치", "수치", "목표치", "기준치",
    "회의", "품의", "협의", "의견", "주의", "심의",
    "지연", "관련", "안전", "보안", "개선", "운전", "점검", "현황", "내역",
    "데이터", "네트워크", "스토리지", "메모리", "배터리", "카메라", "센서",
    "보일러", "컴프레서", "스위치", "워커", "필터", "밸브", "펌프",
}

STOPWORDS: set[str] = {
    # Structural / metadata words
    "작성일", "작성일자", "작성자", "작성부서", "담당부서", "담당팀", "담당자",
    "문서제목", "문서번호", "기준일", "시행일", "회의", "일시", "장소", "참석자",
    "구분", "분류", "비고", "내용", "현황", "기준", "대상", "결과", "항목",
    "사항", "개요", "요약", "계획", "목적", "배경", "진행", "상태", "판정",
    "부서", "부서명", "시트", "테이블", "컬럼", "작업", "작업코드", "작업내용",
    # Generic Korean administrative/filler words
    "금일", "금주", "현재", "전체", "주요", "일부", "관련", "통해", "대한",
    "위해", "경우", "예정", "필요", "확인", "실시", "적용", "발생", "처리",
    "완료", "진행중", "이슈", "지연", "정상", "양호", "이상", "이하", "이내",
    "대비", "따라", "있으며", "하였으며", "기록", "메모", "보고서", "계획서",
    "점검표", "현황표", "일지", "내역", "추진", "관리", "지원", "검토", "대상으로",
    "목록", "조치필요목록", "차주", "후속", "세부", "핵심", "중점", "사전",
    "기존", "신규", "전반", "평균", "합계", "총", "건", "개", "명", "대", "회",
    "월", "일", "년", "주차", "분기", "상반기", "하반기", "원", "만원",
    "높음", "중간", "보통", "낮음", "우선순위", "목표기한", "담당", "주관",
    "측정", "개선전", "개선후", "변화율", "점검일", "설치위치", "카테고리",
    "장비명", "품목명", "발주번호", "요청수량", "입고수량", "단가", "배정건수",
    "점검결과", "작업", "id", "ID",
}

STATUS_COLUMN_HINTS = ("상태", "점검결과", "판정", "진행상태", "결과", "조치상태")
ISSUE_KEYWORDS = (
    "이슈", "지연", "불량", "점검필요", "긴급", "장애", "과열", "누수", "누락",
    "미달", "부족", "재고부족", "배송지연", "오류", "경고", "위험", "초과",
    "미이수", "미기재", "미실시", "실패", "차질", "고장", "교체 필요", "수리",
)
COMPLETE_KEYWORDS = ("완료", "입고완료", "합격", "처리완료", "배포 완료", "정산 완료")
IN_PROGRESS_KEYWORDS = ("진행중", "진행", "발주진행중", "수렴 중", "검토 중", "대기", "예정")


def _clean_markdown_inline(text: str) -> str:
    """Strip Markdown inline formatting (**bold**, `code`, links) for clean prose."""
    s = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    s = re.sub(r"__(.+?)__", r"\1", s)
    s = re.sub(r"`([^`]+)`", r"\1", s)
    s = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", s)
    s = re.sub(r"^#+\s*", "", s)
    return re.sub(r"\s+", " ", s).strip()


def _normalize_token(token: str) -> str:
    """Normalize a Korean/English candidate keyword token."""
    t = token.strip("-_.,:;()[]{}")
    if not t:
        return ""
    if re.fullmatch(r"\d+(\.\d+)?", t):
        return ""
    if t.lower() in {"req", "ms", "bar", "kg", "tb", "gb", "mb", "http", "https"}:
        return ""

    # Pure Hangul token: gently strip particles if word is long enough
    if re.fullmatch(r"[가-힣]+", t):
        if t in _KEEP_EXACT:
            return t
        for suffix in _PARTICLE_SUFFIXES:
            if t.endswith(suffix) and len(t) - len(suffix) >= 2:
                stem = t[: -len(suffix)]
                if stem not in STOPWORDS:
                    t = stem
                break
        if len(t) < 2:
            return ""
        return t

    # English / Alphanumeric technical tokens (e.g., AHU-04, API, PostgreSQL, TPS, IoT)
    if re.fullmatch(r"[A-Za-z][A-Za-z0-9\-_]{1,20}", t):
        # Skip pure ID prefixes like PM-1201, EQ-001, PO-2612-01 from top keywords
        if re.fullmatch(r"(PM|EQ|PO)-\d+(-\d+)?", t, re.IGNORECASE):
            return ""
        return t.upper() if len(t) <= 4 else t

    return ""


def _tokenize_for_keywords(text: str) -> list[str]:
    raw_tokens = re.findall(r"[가-힣]{2,}|[A-Za-z][A-Za-z0-9\-]{1,20}", text)
    tokens: list[str] = []
    for raw in raw_tokens:
        norm = _normalize_token(raw)
        if not norm or norm in STOPWORDS or norm.lower() in STOPWORDS:
            continue
        tokens.append(norm)
    return tokens


def extract_keywords(
    doc: ParsedDocument,
    top_n: int = 6,
    idf_map: dict[str, float] | None = None,
) -> list[str]:
    """Extract top keywords for a single document using title boost and optional IDF."""
    if doc.metadata.get("recovery_status") == "empty_document":
        return []
    title_tokens = _tokenize_for_keywords(doc.title)
    body_tokens = _tokenize_for_keywords(doc.content)

    table_tokens: list[str] = []
    for tbl in doc.tables:
        table_tokens.extend(_tokenize_for_keywords(tbl.title))
        for row in tbl.rows[:40]:
            for cell in row:
                table_tokens.extend(_tokenize_for_keywords(cell))

    scores: Counter[str] = Counter()
    for tok in title_tokens:
        scores[tok] += 3.5
    for tok in body_tokens:
        scores[tok] += 1.0
    for tok in table_tokens:
        scores[tok] += 0.6

    if idf_map:
        weighted = {
            tok: sc * idf_map.get(tok, 1.0)
            for tok, sc in scores.items()
        }
        ranked = sorted(weighted.items(), key=lambda x: (-x[1], x[0]))
    else:
        ranked = sorted(scores.items(), key=lambda x: (-x[1], x[0]))

    # Avoid near-duplicate substrings (e.g., keep "공조기" and avoid redundant prefix if already crowded)
    result: list[str] = []
    for tok, _ in ranked:
        if len(result) >= top_n:
            break
        result.append(tok)
    return result


def _strip_action_prefix(line: str) -> str:
    """Remove list markers, checkboxes, and leading [태그] prefixes from an action line."""
    s = _clean_markdown_inline(line)
    s = re.sub(r"^[-*•■▪]\s*", "", s)
    s = re.sub(r"^\[[ xX]\]\s*", "", s)
    s = re.sub(r"^(\[(?:완료|진행중|지연|이슈|긴급|미완료|장애|보류)\]\s*)+", "", s)
    return s.strip(" -:")


def _is_similar_text(a: str, b: str) -> bool:
    """Check if two action descriptions refer to essentially the same item."""
    na = re.sub(r"[^가-힣A-Za-z0-9]", "", a.lower())
    nb = re.sub(r"[^가-힣A-Za-z0-9]", "", b.lower())
    if not na or not nb:
        return False
    if na in nb or nb in na:
        return True
    toks_a = set(re.findall(r"[가-힣]{2,}|[A-Za-z0-9]{2,}", a.lower()))
    toks_b = set(re.findall(r"[가-힣]{2,}|[A-Za-z0-9]{2,}", b.lower()))
    if not toks_a or not toks_b:
        return False
    overlap = len(toks_a & toks_b) / min(len(toks_a), len(toks_b))
    return overlap >= 0.55


def _extract_table_action_items(doc: ParsedDocument) -> list[ActionItem]:
    """Extract action items from tables that contain a status column."""
    items: list[ActionItem] = []
    for tbl in doc.tables:
        if not tbl.headers or not tbl.rows:
            continue
        status_idx = -1
        for idx, h in enumerate(tbl.headers):
            if any(hint in h.replace(" ", "") for hint in STATUS_COLUMN_HINTS):
                status_idx = idx
                break
        if status_idx == -1:
            continue

        # Identify note/remark and primary label columns
        note_idx = next(
            (i for i, h in enumerate(tbl.headers) if any(k in h for k in ("비고", "이슈", "내용", "작업"))),
            -1,
        )
        for row in tbl.rows:
            if status_idx >= len(row):
                continue
            raw_status = row[status_idx].strip()
            row_joined = " ".join(row)
            status_val = ""
            tag = ""

            if any(k in raw_status for k in ("지연", "배송지연")):
                status_val, tag = "이슈", "[지연]"
            elif any(k in raw_status for k in ("이슈", "불량", "점검필요", "장애", "부족", "재고부족")):
                status_val, tag = "이슈", f"[{raw_status}]"
            elif any(k in raw_status for k in ("진행중", "발주진행중", "진행")):
                status_val, tag = "진행중", "[진행중]"
            elif any(k in raw_status for k in ("완료", "입고완료")):
                status_val, tag = "완료", "[완료]"
            elif "[이슈]" in row_joined or "[지연]" in row_joined:
                status_val = "이슈"
                tag = "[지연]" if "[지연]" in row_joined else "[이슈]"
            else:
                # Skip routine "정상" rows so action tracker stays focused on actionable items
                continue

            # Build readable description prioritizing item name + issue/note details
            desc_parts: list[str] = []
            for c_idx, cell in enumerate(row):
                if c_idx == status_idx or not cell:
                    continue
                h_name = tbl.headers[c_idx] if c_idx < len(tbl.headers) else ""
                if any(skip in h_name for skip in ("단가", "온도", "가동률", "요청수량", "입고수량", "설치위치", "점검일", "카테고리")):
                    continue
                cleaned_cell = re.sub(r"^\[(이슈|지연|완료|진행중)\]\s*", "", cell).strip()
                if cleaned_cell and cleaned_cell not in desc_parts:
                    desc_parts.append(cleaned_cell)

            if note_idx != -1 and note_idx < len(row) and row[note_idx]:
                cleaned_note = re.sub(r"^\[(이슈|지연|완료|진행중)\]\s*", "", row[note_idx]).strip()
                if cleaned_note and cleaned_note not in desc_parts:
                    desc_parts.append(cleaned_note)

            description = " — ".join(desc_parts[:3]) if len(desc_parts) > 1 else (desc_parts[0] if desc_parts else "")
            if not description:
                continue

            items.append(
                ActionItem(
                    status=status_val,
                    tag=tag,
                    description=description,
                    source_doc=doc.title,
                    source_file=doc.file_name,
                    category=doc.category,
                    date=doc.date,
                )
            )
    return items


def extract_action_items(doc: ParsedDocument) -> list[ActionItem]:
    """Extract and classify action items into 완료 / 진행중 / 이슈."""
    items: list[ActionItem] = []

    # 1. Text-based extraction (tags & checkboxes) — skip generated Excel/CSV dump lines to rely on clean table parser
    if doc.file_format not in {".xlsx", ".csv"}:
        for raw_line in doc.content.splitlines():
            line = raw_line.strip()
            if not line or line.startswith("|"):
                continue

            has_checked = bool(re.match(r"^[-*]\s*\[[xX]\]", line))
            has_unchecked = bool(re.match(r"^[-*]\s*\[\s\]", line))
            tag_match = re.search(r"\[(완료|진행중|지연|이슈|긴급|미완료|장애|보류)\]", line)

            if not (has_checked or has_unchecked or tag_match):
                continue

            # Determine classification
            if tag_match:
                raw_tag = tag_match.group(1)
                if raw_tag in {"지연", "이슈", "긴급", "장애", "보류"}:
                    status = "이슈"
                    tag = f"[{raw_tag}]"
                elif raw_tag == "완료":
                    status = "완료"
                    tag = "[완료]"
                else:
                    status = "진행중"
                    tag = f"[{raw_tag}]"
            elif has_checked:
                status = "완료"
                tag = "[완료]"
            else:
                # Unchecked task `- [ ]`: escalate to 이슈 if it explicitly mentions urgent/issue/delay terms
                if any(kw in line for kw in ("지연", "불량", "긴급", "장애", "과열", "누수", "시정 조치")):
                    status = "이슈"
                    tag = "[이슈]"
                else:
                    status = "진행중"
                    tag = "[할일]"

            desc = _strip_action_prefix(line)
            if len(desc) < 4:
                continue

            if not any(_is_similar_text(desc, existing.description) for existing in items):
                items.append(
                    ActionItem(
                        status=status,
                        tag=tag,
                        description=desc,
                        source_doc=doc.title,
                        source_file=doc.file_name,
                        category=doc.category,
                        date=doc.date,
                    )
                )

    # 2. Table-based extraction (deduplicated against text items)
    table_items = _extract_table_action_items(doc)
    for t_item in table_items:
        if not any(_is_similar_text(t_item.description, existing.description) for existing in items):
            items.append(t_item)

    # Sort within document: 이슈 -> 진행중 -> 완료
    order = {"이슈": 0, "진행중": 1, "완료": 2}
    items.sort(key=lambda x: order.get(x.status, 9))
    return items


def _compute_table_metrics(doc: ParsedDocument) -> list[MetricHighlight]:
    """Synthesize quantitative KPI highlights from Excel/CSV tables."""
    highlights: list[MetricHighlight] = []
    for tbl in doc.tables:
        if not tbl.headers or not tbl.rows:
            continue
        total = len(tbl.rows)
        status_idx = next(
            (i for i, h in enumerate(tbl.headers) if any(k in h.replace(" ", "") for k in STATUS_COLUMN_HINTS)),
            -1,
        )
        if status_idx != -1:
            normal_cnt = 0
            issue_cnt = 0
            prog_cnt = 0
            for row in tbl.rows:
                st = row[status_idx] if status_idx < len(row) else ""
                if any(k in st for k in ("정상", "완료", "입고완료", "합격")):
                    normal_cnt += 1
                elif any(k in st for k in ("불량", "이슈", "지연", "점검필요", "부족", "장애")):
                    issue_cnt += 1
                elif any(k in st for k in ("진행", "대기")):
                    prog_cnt += 1
            rate = (normal_cnt / total * 100) if total else 0.0
            highlights.append(
                MetricHighlight(
                    value=f"총 {total}건 (정상/완료 {normal_cnt}건, 이슈/지연 {issue_cnt}건, 정상률 {rate:.1f}%)",
                    context=f"[{tbl.title}] 시트 집계: 정상/완료 {normal_cnt}건, 진행중 {prog_cnt}건, 이슈/지연 {issue_cnt}건",
                    source_doc=doc.title,
                    category=doc.category,
                )
            )

        # Compute averages for percentage columns like 가동률(%), 충족률(%)
        for c_idx, h in enumerate(tbl.headers):
            if "%" in h or "율" in h or "률" in h:
                nums: list[float] = []
                for row in tbl.rows:
                    if c_idx < len(row):
                        m = re.search(r"-?\d+(?:\.\d+)?", row[c_idx].replace(",", ""))
                        if m:
                            nums.append(float(m.group(0)))
                if len(nums) >= 2:
                    avg_val = sum(nums) / len(nums)
                    min_val = min(nums)
                    max_val = max(nums)
                    clean_h = h.replace("(%)", "").strip()
                    highlights.append(
                        MetricHighlight(
                            value=f"평균 {clean_h} {avg_val:.1f}%",
                            context=f"[{tbl.title}] {clean_h} 평균 {avg_val:.1f}% (최저 {min_val:.1f}% ~ 최고 {max_val:.1f}%)",
                            source_doc=doc.title,
                            category=doc.category,
                        )
                    )

        # Sum requested vs received quantities if both columns exist
        req_idx = next((i for i, h in enumerate(tbl.headers) if "요청수량" in h), -1)
        rec_idx = next((i for i, h in enumerate(tbl.headers) if "입고수량" in h), -1)
        if req_idx != -1 and rec_idx != -1:
            req_sum = sum(
                int(float(r[req_idx])) for r in tbl.rows
                if req_idx < len(r) and re.fullmatch(r"\d+(\.\d+)?", r[req_idx])
            )
            rec_sum = sum(
                int(float(r[rec_idx])) for r in tbl.rows
                if rec_idx < len(r) and re.fullmatch(r"\d+(\.\d+)?", r[rec_idx])
            )
            if req_sum > 0:
                fulfill = rec_sum / req_sum * 100
                highlights.append(
                    MetricHighlight(
                        value=f"입고율 {fulfill:.1f}% ({rec_sum}/{req_sum}개)",
                        context=f"[{tbl.title}] 총 요청 {req_sum}개 중 {rec_sum}개 입고 완료 ({fulfill:.1f}%)",
                        source_doc=doc.title,
                        category=doc.category,
                    )
                )

    return highlights


_METRIC_PATTERNS: list[re.Pattern[str]] = [
    # Labeled Korean rate/percentage (e.g., 가동률 94.5%, 민원 처리율 91.7%, 예방정비 달성률 85.0%)
    re.compile(
        r"(?:[가-힣A-Za-z]{2,8}(?:\s+[가-힣A-Za-z]{2,8})?\s+)?[+-]?\d+(?:,\d{3})*(?:\.\d+)?\s*%p?"
    ),
    # Ratio counts like "18대 중 16대", "20건 중 17건", "125명 중 120명"
    re.compile(
        r"\d+(?:,\d{3})*\s*(?:대|건|명|개|종|회|부서|팀)\s*중\s*\d+(?:,\d{3})*\s*(?:대|건|명|개|종|회|부서|팀)"
    ),
    # Engineering measurements, durations, & budgets (avoid matching '4분기' as '4분')
    re.compile(
        r"(?:RTO\s*)?\d+(?:,\d{3})*(?:\.\d+)?\s*(?:°C|℃|bar|ms|req/s|MΩ|TB|GB|시간|분(?!기)|억\s*\d*(?:,\d{3})*\s*만\s*원|만\s*원|원)"
    ),
]


def _clean_metric_label(raw_val: str) -> str:
    """Tidy extracted metric string (remove stray leading particles or unbalanced brackets)."""
    val = raw_val.strip(" ,;:()[]{}")
    # Strip leading verb/connector fragments before the actual metric noun
    val = re.sub(r"^(?:처리하였으며|완료하여|대조\s*결과|피크\s*시간대|관리\s*기준|발생|현재|전체|최근\s*\d+일|평균)\s+", "", val)
    # Strip Korean topic/subject particles attached to the label right before the number
    val = re.sub(r"([가-힣]{2,})(?:은|는|이|가|을|를)\s+(?=[+-]?\d)", r"\1 ", val)
    # If still noisy or starts with a single-syllable fragment, keep only the final clean noun + number
    if re.search(r"[()]", val):
        m = re.search(r"([가-힣A-Za-z]{2,8}\s+)?[+-]?\d+(?:,\d{3})*(?:\.\d+)?\s*%p?", val)
        if m:
            val = m.group(0).strip()
    return val.strip()


def extract_metrics(doc: ParsedDocument, max_items: int = 5) -> list[MetricHighlight]:
    """Extract quantitative metric highlights from document text and tables."""
    highlights: list[MetricHighlight] = []
    seen_values: set[str] = set()

    # For spreadsheets/CSV, start with computed aggregate KPIs
    if doc.file_format in {".xlsx", ".csv"}:
        for h in _compute_table_metrics(doc):
            if h.value not in seen_values:
                seen_values.add(h.value)
                highlights.append(h)
        return highlights[:max_items]

    # For prose/mixed docs, scan meaningful sentences (skip metadata & table separator lines)
    for raw_line in doc.content.splitlines():
        line = _clean_markdown_inline(raw_line)
        if not line or line.startswith("|") or len(line) < 8:
            continue
        if re.match(r"^(작성일|작성일자|작성자|일시|장소|문서번호|구분|분류)\s*[:：]", line):
            continue

        # Clean bullet/checkbox prefix for readable context
        context = _strip_action_prefix(line)
        if len(context) > 130:
            context = context[:127].rstrip() + "..."

        matched_vals: list[str] = []
        for pat in _METRIC_PATTERNS:
            for m in pat.finditer(line):
                val = _clean_metric_label(m.group(0))
                if val and len(val) <= 28 and val not in matched_vals:
                    matched_vals.append(val)

        if matched_vals:
            primary = matched_vals[0]
            display_val = ", ".join(matched_vals[:2])
            if primary not in seen_values and display_val not in seen_values:
                seen_values.add(primary)
                seen_values.add(display_val)
                highlights.append(
                    MetricHighlight(
                        value=display_val,
                        context=context,
                        source_doc=doc.title,
                        category=doc.category,
                    )
                )
        if len(highlights) >= max_items:
            break

    return highlights[:max_items]


def _split_candidate_sentences(doc: ParsedDocument) -> list[str]:
    """Split prose document into clean candidate sentences for extractive summarization."""
    candidates: list[str] = []
    title_clean = _clean_markdown_inline(doc.title)

    for raw_line in doc.content.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        # Skip markdown headings, horizontal rules, markdown table rows
        if line.startswith("#") or line.startswith("|") or re.match(r"^[-=]{3,}$", line):
            continue
        cleaned = _clean_markdown_inline(line)
        if not cleaned or cleaned == title_clean:
            continue
        # Skip pure metadata lines
        if re.match(
            r"^(?:[-*]\s*)?(작성일|작성일자|작성자|작성부서|담당부서|담당팀|일시|회의 일시|장소|참석자|구분|분류|문서번호|시행일|작성)\s*[:：]",
            cleaned,
        ):
            continue
        # Skip short section titles like "1. 점검 개요", "■ 일일 입출고 요약"
        if re.match(r"^(?:\d+\.|[■▪•])\s*[가-힣A-Za-z0-9·\s]{2,26}$", cleaned) and not re.search(
            r"(함\.|됨\.|임\.|다\.|%|완료|지연|이슈|필요|예정)", cleaned
        ):
            continue

        # Split multi-sentence lines cleanly at Korean/English sentence boundaries
        # while avoiding splitting inside decimal numbers like "94.5%" or "3.2 bar"
        parts = re.split(r"(?<=[가-힣다요함됨임])\.\s+", cleaned)
        for part in parts:
            sent = re.sub(r"^[-*•■▪]\s*", "", part).strip()
            sent = re.sub(r"^\[[ xX]\]\s*", "", sent).strip()
            sent = re.sub(r"^\d+\.\s+", "", sent).strip()
            if 15 <= len(sent) <= 220:
                candidates.append(sent)

    return candidates


def _synthesize_table_summary(
    doc: ParsedDocument,
    action_items: list[ActionItem],
    metrics: list[MetricHighlight],
) -> list[str]:
    """Generate a crisp 3-line executive summary for spreadsheet/CSV documents."""
    lines: list[str] = []
    sheet_names = ", ".join(t.title for t in doc.tables[:3])
    total_rows = sum(t.row_count for t in doc.tables)

    # Line 1: Scope & key quantitative metric
    if metrics:
        lines.append(f"'{doc.title}'은(는) {len(doc.tables)}개 시트({sheet_names}, 총 {total_rows}건)로 구성되며, {metrics[0].context}.")
    else:
        lines.append(f"'{doc.title}'은(는) {len(doc.tables)}개 시트({sheet_names}) 기준 총 {total_rows}건의 데이터를 포함합니다.")

    # Line 2: Secondary quantitative metric or completion status
    if len(metrics) >= 2:
        lines.append(f"핵심 정량 지표로 {metrics[1].context} 수준을 기록하였습니다.")
    else:
        done_cnt = sum(1 for a in action_items if a.status == "완료")
        prog_cnt = sum(1 for a in action_items if a.status == "진행중")
        lines.append(f"세부 항목 중 완료 {done_cnt}건, 진행중 {prog_cnt}건이 확인되었습니다.")

    # Line 3: Issues / delays requiring follow-up
    issues = [a for a in action_items if a.status == "이슈"]
    if issues:
        issue_preview = "; ".join(f"{a.tag} {a.description}" for a in issues[:2])
        extra = f" 외 {len(issues) - 2}건" if len(issues) > 2 else ""
        lines.append(f"즉시 확인이 필요한 이슈/지연 항목은 총 {len(issues)}건({issue_preview}{extra})입니다.")
    else:
        lines.append("특이 이슈나 지연 항목 없이 전반적으로 정상 운영 중입니다.")

    return lines[:3]


def generate_three_line_summary(
    doc: ParsedDocument,
    keywords: list[str],
    action_items: list[ActionItem],
    metrics: list[MetricHighlight],
) -> list[str]:
    """Produce a 3-line key summary for a document."""
    recovery_status = doc.metadata.get("recovery_status")
    if recovery_status == "empty_document":
        note = doc.metadata.get("parse_note") or "[빈 문서/손상 파일]"
        return [f"{note} — 추출 가능한 본문 텍스트 또는 표가 없습니다."]

    if doc.file_format in {".xlsx", ".csv"}:
        return _synthesize_table_summary(doc, action_items, metrics)

    candidates = _split_candidate_sentences(doc)
    if not candidates:
        if recovery_status == "xml_partial_recovered" and doc.content.strip():
            fallback_lines = [ln.strip() for ln in doc.content.splitlines() if ln.strip()][:3]
            fallback_lines[0] = f"[XML 부분 복구됨] {fallback_lines[0]}"
            return fallback_lines
        return [f"'{doc.title}' 문서에서 요약 가능한 본문 문장이 확인되지 않았습니다."]

    kw_set = {k.lower() for k in keywords}
    scored: list[tuple[int, float, str]] = []

    for idx, sent in enumerate(candidates):
        score = 0.0
        sent_low = sent.lower()

        # 1. Keyword overlap
        kw_hits = sum(1 for k in kw_set if k in sent_low)
        score += kw_hits * 1.4

        # 2. Quantitative metric presence
        if re.search(r"\d+(?:\.\d+)?\s*(?:%|건|대|명|시간|분|ms|bar|°C|원|TB|req/s)", sent):
            score += 2.2

        # 3. Issue / delay / conclusion signal
        if any(sig in sent for sig in ("[이슈]", "[지연]", "이슈", "지연", "과열", "불량", "위험", "필요", "의결", "확정", "단축", "향상")):
            score += 1.6

        # 4. Early overview sentence bonus
        if idx <= 2:
            score += 1.8
        elif idx <= 5:
            score += 0.6

        # 5. Mild penalty for very short raw action bullets so overview/summary sentences rank well
        if re.match(r"^\[(완료|진행중)\]", sent) and len(sent) < 45:
            score -= 0.4

        scored.append((idx, score, sent))

    # Select top 3 with diversity (avoid near-duplicate sentences)
    scored.sort(key=lambda x: (-x[1], x[0]))
    selected: list[tuple[int, str]] = []

    for idx, _, sent in scored:
        if len(selected) >= 3:
            break
        if any(_is_similar_text(sent, existing) for _, existing in selected):
            continue
        selected.append((idx, sent))

    # Restore original logical document order
    selected.sort(key=lambda x: x[0])
    result = [s if s.endswith((".", "다", "함", "됨", "임", "요")) else s for _, s in selected]
    if recovery_status == "xml_partial_recovered" and result:
        if not result[0].startswith("[XML 부분 복구됨]"):
            result[0] = f"[XML 부분 복구됨] {result[0]}"
    return result[:3]


def summarize_document(
    doc: ParsedDocument,
    idf_map: dict[str, float] | None = None,
) -> DocumentSummary:
    """Summarize an individual ParsedDocument."""
    keywords = extract_keywords(doc, top_n=6, idf_map=idf_map)
    action_items = extract_action_items(doc)
    metrics = extract_metrics(doc, max_items=5)
    three_lines = generate_three_line_summary(doc, keywords, action_items, metrics)

    counts = {
        "완료": sum(1 for a in action_items if a.status == "완료"),
        "진행중": sum(1 for a in action_items if a.status == "진행중"),
        "이슈": sum(1 for a in action_items if a.status == "이슈"),
    }

    return DocumentSummary(
        document=doc,
        three_line_summary=three_lines,
        keywords=keywords,
        action_items=action_items,
        metrics=metrics,
        counts_by_status=counts,
    )


def _compute_idf(docs: list[ParsedDocument]) -> dict[str, float]:
    """Compute smoothed IDF across all documents for sharper keyword ranking."""
    n = len(docs)
    if n <= 1:
        return {}
    df: Counter[str] = Counter()
    for doc in docs:
        unique_toks = set(_tokenize_for_keywords(doc.title + "\n" + doc.content))
        for tok in unique_toks:
            df[tok] += 1
    return {tok: math.log((n + 1) / (freq + 1)) + 1.0 for tok, freq in df.items()}


def summarize_all(
    docs: list[ParsedDocument],
    parse_errors: list[ParseErrorInfo] | None = None,
    report_title: str = "업무·기술 문서 통합 정리 및 요약 보고서",
) -> IntegratedReport:
    """Generate an integrated weekly/overall summary report across parsed documents."""
    errors = parse_errors or []
    generated_at = datetime.now().strftime("%Y-%m-%d %H:%M")

    # Sort documents by date (known dates first) then filename
    sorted_docs = sorted(
        docs,
        key=lambda d: (d.date == "날짜 미상", d.date, d.file_name.lower()),
    )

    idf_map = _compute_idf(sorted_docs)
    doc_summaries = [summarize_document(doc, idf_map=idf_map) for doc in sorted_docs]

    # Period range
    valid_dates = sorted(d.date for d in sorted_docs if re.fullmatch(r"\d{4}-\d{2}-\d{2}", d.date))
    period_start = valid_dates[0] if valid_dates else "미상"
    period_end = valid_dates[-1] if valid_dates else "미상"

    # Format & Category distribution
    format_counts = dict(sorted(Counter(d.file_format for d in sorted_docs).items()))
    category_counts = dict(Counter(d.category for d in sorted_docs).most_common())

    # Aggregate action items across all documents
    all_actions: list[ActionItem] = []
    for ds in doc_summaries:
        all_actions.extend(ds.action_items)

    actions_by_status: dict[str, list[ActionItem]] = {
        "이슈": [a for a in all_actions if a.status == "이슈"],
        "진행중": [a for a in all_actions if a.status == "진행중"],
        "완료": [a for a in all_actions if a.status == "완료"],
    }
    status_counts = {k: len(v) for k, v in actions_by_status.items()}
    total_actions = sum(status_counts.values())
    completion_rate = (status_counts["완료"] / total_actions * 100.0) if total_actions else 0.0

    # Global top keywords (weighted frequency across docs)
    global_kw_counter: Counter[str] = Counter()
    for ds in doc_summaries:
        for rank, kw in enumerate(ds.keywords):
            global_kw_counter[kw] += max(1, 6 - rank)
    top_keywords = global_kw_counter.most_common(12)

    # Top metrics (pick up to 1~2 strongest metrics per document, max 12 overall)
    top_metrics: list[MetricHighlight] = []
    seen_metric_ctx: set[str] = set()
    for ds in doc_summaries:
        added_for_doc = 0
        for m in ds.metrics:
            if m.context not in seen_metric_ctx:
                seen_metric_ctx.add(m.context)
                top_metrics.append(m)
                added_for_doc += 1
            if added_for_doc >= 2:
                break
    top_metrics = top_metrics[:12]

    # Category-level breakdown
    category_summaries: dict[str, dict[str, Any]] = {}
    for cat in ("설비/장비", "물자/운영", "데이터/기술", "행정/기타"):
        cat_docs = [ds for ds in doc_summaries if ds.document.category == cat]
        if not cat_docs:
            continue
        cat_kw: Counter[str] = Counter()
        for ds in cat_docs:
            cat_kw.update(ds.keywords[:4])
        category_summaries[cat] = {
            "doc_count": len(cat_docs),
            "doc_titles": [ds.document.title for ds in cat_docs],
            "completed": sum(ds.counts_by_status["완료"] for ds in cat_docs),
            "in_progress": sum(ds.counts_by_status["진행중"] for ds in cat_docs),
            "issues": sum(ds.counts_by_status["이슈"] for ds in cat_docs),
            "top_keywords": [k for k, _ in cat_kw.most_common(5)],
        }

    # Executive summary bullets (4~5 crisp synthesis statements)
    exec_summary: list[str] = []
    if sorted_docs:
        fmt_desc = ", ".join(f"{fmt} {cnt}건" for fmt, cnt in format_counts.items())
        cat_desc = ", ".join(f"{cat} {cnt}건" for cat, cnt in category_counts.items())
        exec_summary.append(
            f"대상 기간({period_start} ~ {period_end}) 동안 총 {len(sorted_docs)}건의 다중 포맷 문서({fmt_desc})를 자동 분석하였으며, 카테고리별 분포는 {cat_desc}입니다."
        )
        exec_summary.append(
            f"전체 추출 액션 아이템 {total_actions}건 중 완료 {status_counts['완료']}건({completion_rate:.1f}%), 진행중 {status_counts['진행중']}건, 이슈/지연 {status_counts['이슈']}건으로 집계되었습니다."
        )
        if actions_by_status["이슈"]:
            urgent_samples = [
                f"[{a.category}] {a.description}"
                for a in actions_by_status["이슈"][:3]
            ]
            exec_summary.append(
                "우선 대응이 필요한 핵심 이슈/지연 사항: " + " / ".join(urgent_samples)
            )
        if top_metrics:
            metric_samples = [f"{m.source_doc}({m.value})" for m in top_metrics[:3]]
            exec_summary.append(
                "주요 정량 성과 및 점검 지표: " + ", ".join(metric_samples)
            )
        if top_keywords:
            kw_str = ", ".join(k for k, _ in top_keywords[:7])
            exec_summary.append(f"전체 문서 핵심 키워드: {kw_str}")
    else:
        exec_summary.append("분석 가능한 유효 문서가 없습니다. 입력 파일 경로 및 형식을 확인해 주세요.")

    return IntegratedReport(
        report_title=report_title,
        generated_at=generated_at,
        period_start=period_start,
        period_end=period_end,
        total_documents=len(sorted_docs),
        format_counts=format_counts,
        category_counts=category_counts,
        status_counts=status_counts,
        completion_rate=round(completion_rate, 1),
        executive_summary=exec_summary,
        top_keywords=top_keywords,
        top_metrics=top_metrics,
        action_items_by_status=actions_by_status,
        category_summaries=category_summaries,
        document_summaries=doc_summaries,
        parse_errors=errors,
    )
