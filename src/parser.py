"""Unified multi-format document parser (.txt, .md, .xlsx, .csv, .hwpx).

Features:
- Automatic character encoding detection (UTF-8, UTF-8-SIG, CP949, EUC-KR, UTF-16)
- Resilient error handling for corrupted, empty, or malformed files
- Irregular Korean/numeric date normalization to YYYY-MM-DD
- Automatic rule-based category classification:
  설비/장비, 물자/운영, 데이터/기술, 행정/기타
- Structured extraction of title, date, category, body text, and table data
"""

from __future__ import annotations

import csv
import html
import io
import re
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from charset_normalizer import from_bytes
from openpyxl import load_workbook

from src.models import ParsedDocument, ParseErrorInfo, TableData

SUPPORTED_EXTENSIONS: set[str] = {".txt", ".md", ".xlsx", ".csv", ".hwpx"}

CATEGORIES: tuple[str, ...] = (
    "설비/장비",
    "물자/운영",
    "데이터/기술",
    "행정/기타",
)

CATEGORY_KEYWORDS: dict[str, list[str]] = {
    "설비/장비": [
        "설비", "장비", "공조기", "보일러", "예방정비", "발전기", "냉각탑",
        "수배전반", "컴프레서", "베어링", "펌프", "밸브", "압력", "진동",
        "열화상", "기계실", "유틸리티", "정비", "시운전", "점검표", "점검 일지",
        "가동률", "송풍기", "AHU", "UPS", "MTTR", "PM-", "EQ-",
    ],
    "물자/운영": [
        "자재", "창고", "입출고", "재고", "안전재고", "발주", "소모품",
        "물자", "입고", "불출", "단가", "협력사", "납품", "공급",
        "바코드", "물류", "예비품", "조달", "충족률", "배정", "PO-",
    ],
    "데이터/기술": [
        "데이터", "파이프라인", "API", "서버", "네트워크", "백업", "데이터베이스",
        "센서", "IoT", "응답시간", "TPS", "메모리", "워커", "프로파일링",
        "스위치", "VPN", "RAID", "펌웨어", "스토리지", "벤치마크", "기술 검토",
        "PostgreSQL", "RTO", "스트리밍", "인덱스", "트래픽", "대역폭", "DB",
    ],
    "행정/기타": [
        "행정", "총무", "감사", "회의록", "인수인계", "보안", "출입증",
        "민원", "순찰", "규정", "결재", "품의", "안전교육", "예산",
        "서약서", "문서관리", "회의실", "대관", "시정 조치", "체크리스트",
        "자가진단", "정례 회의", "당직", "청사",
    ],
}

DATE_LINE_HINTS = (
    "작성일", "작성일자", "기준일", "시행일", "일시", "회의 일시",
    "점검일", "보고일", "일자", "날짜",
)


class DocumentParseError(Exception):
    """Raised when a document cannot be parsed due to corruption or invalid format."""


def _local_name(tag: str) -> str:
    """Return XML local tag name without namespace prefix."""
    return tag.split("}", 1)[-1] if "}" in tag else tag


def detect_and_decode(raw_bytes: bytes) -> tuple[str, str]:
    """Automatically detect text encoding (UTF-8/CP949/EUC-KR/UTF-16) and decode bytes."""
    if not raw_bytes:
        raise DocumentParseError("빈 파일입니다 (0 bytes).")

    # Check if binary/corrupted content (e.g., ZIP/PNG/EXE renamed to .txt)
    if raw_bytes.startswith(b"\x89PNG") or raw_bytes.startswith(b"%PDF") or raw_bytes.startswith(b"PK\x03\x04"):
        raise DocumentParseError("텍스트 파일이 아닌 바이너리 헤더가 감지되었습니다.")

    # NUL byte heuristic (ignore if valid UTF-16 BOM)
    has_utf16_bom = raw_bytes.startswith((b"\xff\xfe", b"\xfe\xff"))
    if not has_utf16_bom and b"\x00" in raw_bytes[:4096]:
        raise DocumentParseError("바이너리 또는 손상된 바이트(NUL)가 포함되어 있습니다.")

    # 1. Try UTF-8-SIG / UTF-8 first (most reliable for modern files)
    for enc in ("utf-8-sig", "utf-8"):
        try:
            text = raw_bytes.decode(enc)
            return text, enc
        except UnicodeDecodeError:
            pass

    # 2. Try CP949 / EUC-KR explicitly (common on Windows Korean systems)
    for enc in ("cp949", "euc-kr"):
        try:
            text = raw_bytes.decode(enc)
            # Sanity check: ensure decoded text has readable characters
            if _looks_readable_text(text):
                return text, enc
        except UnicodeDecodeError:
            pass

    # 3. Try charset-normalizer detection
    best = from_bytes(raw_bytes).best()
    if best is not None:
        detected_enc = best.encoding or "utf-8"
        text = str(best)
        if _looks_readable_text(text):
            return text, detected_enc

    # 4. Try UTF-16 as last resort
    if has_utf16_bom:
        try:
            text = raw_bytes.decode("utf-16")
            return text, "utf-16"
        except UnicodeDecodeError:
            pass

    raise DocumentParseError("지원되는 문자 인코딩(UTF-8/CP949/EUC-KR)으로 디코딩할 수 없습니다.")


def _looks_readable_text(text: str) -> bool:
    """Heuristic to reject garbled binary streams decoded as arbitrary single-byte encodings."""
    if not text.strip():
        return False
    sample = text[:2000]
    control_chars = sum(1 for ch in sample if ord(ch) < 32 and ch not in "\r\n\t")
    if len(sample) > 0 and (control_chars / len(sample)) > 0.05:
        return False
    return True


def clean_text(text: str) -> str:
    """Normalize line endings and collapse excessive blank lines."""
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    lines = [line.rstrip() for line in normalized.split("\n")]
    collapsed = "\n".join(lines)
    collapsed = re.sub(r"\n{3,}", "\n\n", collapsed)
    return collapsed.strip()


def _validate_date(year: int, month: int, day: int) -> str | None:
    try:
        dt = datetime(year, month, day)
        if 2000 <= dt.year <= 2099:
            return dt.strftime("%Y-%m-%d")
    except ValueError:
        return None
    return None


def _find_date_in_str(text: str, inferred_year: int) -> tuple[str, str] | None:
    """Search a string for standard or irregular Korean/numeric dates."""
    # Pattern 1: YYYY-MM-DD, YYYY.MM.DD, YYYY. M. D., YYYY/MM/DD, YYYY년 M월 D일
    m = re.search(
        r"(?<!\d)(20\d{2})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*[일.]?(?!\d)",
        text,
    )
    if m:
        norm = _validate_date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if norm:
            return norm, m.group(0).strip()

    # Pattern 2: Compact 8-digit YYYYMMDD (e.g., 20261205)
    for m in re.finditer(r"(?<!\d)(20\d{2})(\d{2})(\d{2})(?!\d)", text):
        norm = _validate_date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if norm:
            return norm, m.group(0)

    # Pattern 3: 2-digit year YY-MM-DD / YY.MM.DD / YY/MM/DD
    m = re.search(r"(?<!\d)(\d{2})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})(?!\d)", text)
    if m:
        yr = 2000 + int(m.group(1))
        norm = _validate_date(yr, int(m.group(2)), int(m.group(3)))
        if norm:
            return norm, m.group(0).strip()

    # Pattern 4: Korean month-day without year (e.g., 12월 6일)
    m = re.search(r"(?<!\d)(\d{1,2})\s*월\s*(\d{1,2})\s*일", text)
    if m:
        norm = _validate_date(inferred_year, int(m.group(1)), int(m.group(2)))
        if norm:
            return norm, m.group(0).strip()

    return None


def extract_date(text: str, filename: str = "", default_year: int | None = None) -> tuple[str, str]:
    """Extract and normalize document date to YYYY-MM-DD.

    Returns:
        (normalized_date, raw_date_string)
    """
    if default_year is None:
        default_year = datetime.now().year

    # Infer contextual 4-digit year from the document text if present (e.g., "2026년")
    year_match = re.search(r"(20\d{2})\s*년", text)
    if not year_match:
        year_match = re.search(r"(?<!\d)(20\d{2})[-./]\d{1,2}", text)
    inferred_year = int(year_match.group(1)) if year_match else default_year

    # Priority 1: Lines explicitly mentioning date labels (작성일, 일시, 기준일, etc.)
    for line in text.splitlines()[:30]:
        if any(hint in line for hint in DATE_LINE_HINTS):
            found = _find_date_in_str(line, inferred_year)
            if found:
                return found

    # Priority 2: First 20 lines of document
    top_chunk = "\n".join(text.splitlines()[:20])
    found = _find_date_in_str(top_chunk, inferred_year)
    if found:
        return found

    # Priority 3: Anywhere in text or filename
    found = _find_date_in_str(text, inferred_year)
    if found:
        return found

    found = _find_date_in_str(filename, inferred_year)
    if found:
        return found

    return "날짜 미상", ""


def extract_author_or_dept(text: str) -> str:
    """Extract author or department label if present in header lines."""
    patterns = [
        r"(?:작성자|작성부서|담당부서|담당팀|주관|부서|작성)\s*[:：]\s*([^\n|]+)",
    ]
    for line in text.splitlines()[:20]:
        cleaned = re.sub(r"[*`#>-]+", "", line).strip()
        for pat in patterns:
            m = re.search(pat, cleaned)
            if m:
                val = m.group(1).strip()
                if val and len(val) <= 60:
                    return val
    return ""


def classify_category(title: str, content: str, tables: list[TableData]) -> str:
    """Classify document into one of 4 standardized categories using weighted keyword matching."""
    table_text_parts: list[str] = []
    for tbl in tables:
        table_text_parts.append(tbl.title)
        table_text_parts.extend(tbl.headers)
        for row in tbl.rows[:30]:
            table_text_parts.extend(row)
    table_text = " ".join(table_text_parts)

    title_lower = title.lower()
    body_lower = (content + "\n" + table_text).lower()

    scores: dict[str, int] = {cat: 0 for cat in CATEGORIES}
    for cat, keywords in CATEGORY_KEYWORDS.items():
        for kw in keywords:
            kw_low = kw.lower()
            if kw_low in title_lower:
                scores[cat] += 4
            occurrences = body_lower.count(kw_low)
            if occurrences > 0:
                # Cap per-keyword body contribution to avoid single-word skew
                scores[cat] += min(occurrences, 4)

    best_cat = max(CATEGORIES, key=lambda c: scores[c])
    if scores[best_cat] == 0:
        return "행정/기타"
    return best_cat


def _parse_markdown_tables(text: str) -> list[TableData]:
    """Extract GitHub-Flavored Markdown pipe tables from text."""
    lines = text.splitlines()
    tables: list[TableData] = []
    i = 0
    table_idx = 1

    while i < len(lines) - 1:
        line = lines[i].strip()
        next_line = lines[i + 1].strip()
        if "|" in line and re.match(r"^\|?[\s:-]+\|[\s|:-]*$", next_line):
            headers = [cell.strip() for cell in line.strip("|").split("|")]
            rows: list[list[str]] = []
            i += 2
            while i < len(lines) and "|" in lines[i].strip() and lines[i].strip():
                row_cells = [cell.strip() for cell in lines[i].strip().strip("|").split("|")]
                # Pad or trim to match header count
                if len(row_cells) < len(headers):
                    row_cells.extend([""] * (len(headers) - len(row_cells)))
                rows.append(row_cells[: len(headers)])
                i += 1
            if headers and rows:
                tables.append(TableData(title=f"표 {table_idx}", headers=headers, rows=rows))
                table_idx += 1
        else:
            i += 1

    return tables


def _extract_title_from_text(text: str, filename: str, is_markdown: bool = False) -> str:
    """Extract document title from Markdown heading or first meaningful line."""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    if is_markdown:
        for ln in lines[:10]:
            if ln.startswith("#"):
                heading = re.sub(r"^#+\s*", "", ln).strip()
                if heading:
                    return heading
    if lines:
        first = re.sub(r"^#+\s*", "", lines[0]).strip()
        if 2 <= len(first) <= 120:
            return first
    return Path(filename).stem


def _parse_txt_bytes(filename: str, file_path: str, raw_bytes: bytes) -> ParsedDocument:
    decoded, enc = detect_and_decode(raw_bytes)
    cleaned = clean_text(decoded)
    if not cleaned:
        raise DocumentParseError("문서에 유효한 텍스트 내용이 없습니다.")

    title = _extract_title_from_text(cleaned, filename, is_markdown=False)
    norm_date, raw_date = extract_date(cleaned, filename)
    tables = _parse_markdown_tables(cleaned)
    category = classify_category(title, cleaned, tables)

    return ParsedDocument(
        file_name=filename,
        file_path=file_path,
        file_format=".txt",
        title=title,
        date=norm_date,
        raw_date=raw_date,
        category=category,
        content=cleaned,
        tables=tables,
        encoding=enc,
        metadata={
            "author": extract_author_or_dept(cleaned),
            "char_count": len(cleaned),
            "line_count": len(cleaned.splitlines()),
            "table_count": len(tables),
        },
    )


def _parse_md_bytes(filename: str, file_path: str, raw_bytes: bytes) -> ParsedDocument:
    decoded, enc = detect_and_decode(raw_bytes)
    cleaned = clean_text(decoded)
    if not cleaned:
        raise DocumentParseError("마크다운 문서에 유효한 내용이 없습니다.")

    title = _extract_title_from_text(cleaned, filename, is_markdown=True)
    norm_date, raw_date = extract_date(cleaned, filename)
    tables = _parse_markdown_tables(cleaned)
    category = classify_category(title, cleaned, tables)

    return ParsedDocument(
        file_name=filename,
        file_path=file_path,
        file_format=".md",
        title=title,
        date=norm_date,
        raw_date=raw_date,
        category=category,
        content=cleaned,
        tables=tables,
        encoding=enc,
        metadata={
            "author": extract_author_or_dept(cleaned),
            "char_count": len(cleaned),
            "line_count": len(cleaned.splitlines()),
            "table_count": len(tables),
        },
    )


def _parse_csv_bytes(filename: str, file_path: str, raw_bytes: bytes) -> ParsedDocument:
    decoded, enc = detect_and_decode(raw_bytes)
    cleaned = clean_text(decoded)
    if not cleaned:
        raise DocumentParseError("CSV 파일에 데이터가 없습니다.")

    try:
        reader = csv.reader(io.StringIO(cleaned))
        all_rows = [[cell.strip() for cell in row] for row in reader if any(c.strip() for c in row)]
    except csv.Error as exc:
        raise DocumentParseError(f"CSV 구문 파싱 실패: {exc}") from exc

    if not all_rows:
        raise DocumentParseError("CSV 파일에서 유효한 행을 찾을 수 없습니다.")

    headers = all_rows[0]
    data_rows = all_rows[1:]
    table = TableData(title=Path(filename).stem, headers=headers, rows=data_rows)

    text_lines = [f"[CSV 테이블] {Path(filename).stem}"]
    text_lines.append("컬럼: " + ", ".join(headers))
    for row in data_rows:
        pairs = [f"{h}={v}" for h, v in zip(headers, row) if v]
        text_lines.append(" | ".join(pairs))
    content = "\n".join(text_lines)

    title = Path(filename).stem.replace("_", " ")
    norm_date, raw_date = extract_date(content, filename)
    category = classify_category(title, content, [table])

    return ParsedDocument(
        file_name=filename,
        file_path=file_path,
        file_format=".csv",
        title=title,
        date=norm_date,
        raw_date=raw_date,
        category=category,
        content=content,
        tables=[table],
        encoding=enc,
        metadata={
            "author": "",
            "char_count": len(content),
            "line_count": len(text_lines),
            "table_count": 1,
            "row_count": len(data_rows),
        },
    )


def _format_cell_value(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return f"{val:.2f}".rstrip("0").rstrip(".")
    return str(val).strip()


def _parse_xlsx_bytes(filename: str, file_path: str, raw_bytes: bytes) -> ParsedDocument:
    if not raw_bytes:
        raise DocumentParseError("빈 Excel 파일입니다.")
    try:
        wb = load_workbook(io.BytesIO(raw_bytes), data_only=True, read_only=True)
    except Exception as exc:
        raise DocumentParseError(f"손상되었거나 유효하지 않은 Excel(.xlsx) 파일입니다: {exc}") from exc

    tables: list[TableData] = []
    meta_title = ""
    meta_date_hint = ""
    meta_author = ""
    text_lines: list[str] = []

    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            raw_rows: list[list[str]] = []
            for row in ws.iter_rows(values_only=True):
                formatted = [_format_cell_value(v) for v in row]
                if any(formatted):
                    raw_rows.append(formatted)

            if not raw_rows:
                continue

            # Detect optional metadata header row (e.g., ["문서제목", "...", "작성일", "...", "부서", "..."])
            data_start_idx = 0
            first_row = raw_rows[0]
            if len(first_row) >= 2 and any(k in first_row[0] for k in ("문서제목", "제목", "보고서명")):
                meta_title = meta_title or first_row[1]
                for idx in range(0, len(first_row) - 1, 2):
                    key, val = first_row[idx], first_row[idx + 1]
                    if any(d in key for d in ("작성일", "기준일", "일자", "날짜")) and val:
                        meta_date_hint = f"{key}: {val}"
                    if any(a in key for a in ("부서", "담당팀", "작성자")) and val:
                        meta_author = meta_author or val
                data_start_idx = 1

            sheet_rows = raw_rows[data_start_idx:]
            if not sheet_rows:
                continue

            # Trim trailing empty columns based on header length
            headers = [h for h in sheet_rows[0]]
            while headers and not headers[-1]:
                headers.pop()
            col_len = len(headers) if headers else max(len(r) for r in sheet_rows)

            body_rows: list[list[str]] = []
            for r in sheet_rows[1:]:
                trimmed = r[:col_len]
                if len(trimmed) < col_len:
                    trimmed.extend([""] * (col_len - len(trimmed)))
                if any(trimmed):
                    body_rows.append(trimmed)

            tables.append(TableData(title=sheet_name, headers=headers, rows=body_rows))

            text_lines.append(f"[시트: {sheet_name}] ({len(body_rows)}건)")
            if headers:
                text_lines.append("항목: " + ", ".join(headers))
            for r in body_rows:
                kv = [f"{h}: {v}" for h, v in zip(headers, r) if h and v]
                if kv:
                    text_lines.append("- " + " | ".join(kv))
            text_lines.append("")
    finally:
        wb.close()

    if not tables:
        raise DocumentParseError("Excel 파일에서 추출할 수 있는 시트/표 데이터가 없습니다.")

    if meta_date_hint:
        text_lines.insert(0, meta_date_hint)
    if meta_title:
        text_lines.insert(0, meta_title)

    content = clean_text("\n".join(text_lines))
    title = meta_title or Path(filename).stem.replace("_", " ")
    norm_date, raw_date = extract_date(content, filename)
    category = classify_category(title, content, tables)

    return ParsedDocument(
        file_name=filename,
        file_path=file_path,
        file_format=".xlsx",
        title=title,
        date=norm_date,
        raw_date=raw_date,
        category=category,
        content=content,
        tables=tables,
        encoding="utf-8",
        metadata={
            "author": meta_author,
            "sheets": [t.title for t in tables],
            "char_count": len(content),
            "line_count": len(content.splitlines()),
            "table_count": len(tables),
            "total_rows": sum(t.row_count for t in tables),
        },
    )


def _extract_text_from_element(elem: ET.Element) -> str:
    """Recursively concatenate all <t> (text run) contents inside an XML element."""
    chunks: list[str] = []
    for node in elem.iter():
        if _local_name(node.tag) == "t" and node.text:
            chunks.append(node.text)
    return "".join(chunks).strip()


def _parse_hwpx_table(tbl_elem: ET.Element, idx: int) -> TableData | None:
    """Parse an OWPML <hp:tbl> element into TableData."""
    rows: list[list[str]] = []
    for child in tbl_elem:
        if _local_name(child.tag) == "tr":
            row_cells: list[str] = []
            for tc in child:
                if _local_name(tc.tag) == "tc":
                    # Join paragraphs inside each cell with space
                    cell_paras: list[str] = []
                    for sub in tc.iter():
                        if _local_name(sub.tag) == "p":
                            p_txt = _extract_text_from_element(sub)
                            if p_txt:
                                cell_paras.append(p_txt)
                    row_cells.append(" ".join(cell_paras).strip())
            if any(row_cells):
                rows.append(row_cells)

    if not rows:
        return None
    headers = rows[0]
    body = rows[1:] if len(rows) > 1 else []
    return TableData(title=f"한글 표 {idx}", headers=headers, rows=body)


def _recover_hwpx_text_with_regex(raw_xml_bytes: bytes) -> list[str]:
    """Fallback stage-2 extractor: decode raw XML as UTF-8(ignore) and extract text between tags."""
    raw_xml = raw_xml_bytes.decode("utf-8", errors="ignore")

    # Extract all non-whitespace text segments between XML tags (>...<)
    chunks = re.findall(r">([^<>]+)<", raw_xml)
    # Also capture any trailing text if the XML file was truncated after the last '>'
    trailing = re.search(r">([^<>]+)$", raw_xml)
    if trailing:
        chunks.append(trailing.group(1))

    recovered_lines: list[str] = []
    for raw_piece in chunks:
        cleaned = html.unescape(raw_piece).strip()
        if cleaned:
            recovered_lines.append(cleaned)

    return recovered_lines


def _parse_hwpx_bytes(filename: str, file_path: str, raw_bytes: bytes) -> ParsedDocument:
    """Parse OWPML standard XML .hwpx document with 3-stage fallback recovery.

    Stage 1: Standard ElementTree XML parsing of Contents/section*.xml
    Stage 2: On ET.ParseError, decode raw XML bytes with UTF-8 (errors='ignore') and extract
             text via regex, marking the document with '[XML 부분 복구됨]'
    Stage 3: If no text/tables can be extracted, safely include as '[빈 문서/손상 파일]'
             (never adding to parse error exclusions)
    """
    if not raw_bytes:
        raise DocumentParseError("빈 HWPX 파일입니다.")

    try:
        zf = zipfile.ZipFile(io.BytesIO(raw_bytes), "r")
    except zipfile.BadZipFile as exc:
        raise DocumentParseError(f"손상되었거나 유효한 ZIP(HWPX) 구조가 아닙니다: {exc}") from exc

    paragraphs: list[str] = []
    tables: list[TableData] = []
    meta_title = ""
    xml_fallback_triggered = False
    xml_partially_recovered = False

    with zf:
        names = zf.namelist()

        # Optional metadata title from Contents/content.hpf
        if "Contents/content.hpf" in names:
            try:
                hpf_root = ET.fromstring(zf.read("Contents/content.hpf"))
                for elem in hpf_root.iter():
                    if _local_name(elem.tag) == "title" and elem.text and elem.text.strip():
                        meta_title = elem.text.strip()
                        break
            except ET.ParseError:
                pass

        section_files = sorted(
            [n for n in names if re.match(r"^Contents/section\d+\.xml$", n, re.IGNORECASE)]
        )
        if not section_files:
            # Check if it looks like an HWPX package (has mimetype or Contents/) with missing sections
            if "mimetype" in names or any(n.startswith("Contents/") for n in names):
                section_files = []
            else:
                raise DocumentParseError("HWPX 패키지 내부에 Contents/section*.xml 본문이 없습니다.")

        table_counter = 1
        for sec_file in section_files:
            sec_bytes = zf.read(sec_file)
            # Stage 1: Standard ElementTree XML parse
            try:
                sec_root = ET.fromstring(sec_bytes)
            except ET.ParseError:
                # Stage 2: UTF-8 (errors='ignore') + regex text recovery from incomplete XML
                xml_fallback_triggered = True
                recovered = _recover_hwpx_text_with_regex(sec_bytes)
                if recovered:
                    paragraphs.extend(recovered)
                    xml_partially_recovered = True
                continue

            # Walk top-level paragraphs in section so table cells aren't duplicated as loose paragraphs
            for elem in sec_root:
                if _local_name(elem.tag) != "p":
                    continue

                # Check for nested tables inside this paragraph
                nested_tables = [n for n in elem.iter() if _local_name(n.tag) == "tbl"]
                if nested_tables:
                    for tbl_elem in nested_tables:
                        parsed_tbl = _parse_hwpx_table(tbl_elem, table_counter)
                        if parsed_tbl:
                            tables.append(parsed_tbl)
                            table_counter += 1
                    # Also extract any direct text runs outside the table if present
                    direct_chunks: list[str] = []
                    for run in elem:
                        if _local_name(run.tag) == "run":
                            for run_child in run:
                                if _local_name(run_child.tag) == "t" and run_child.text:
                                    direct_chunks.append(run_child.text)
                    direct_text = "".join(direct_chunks).strip()
                    if direct_text:
                        paragraphs.append(direct_text)
                else:
                    p_text = _extract_text_from_element(elem)
                    paragraphs.append(p_text)

    content = clean_text("\n".join(paragraphs))

    # Stage 3: Completely empty extracted text -> safely include as '[빈 문서/손상 파일]'
    if not content and not tables:
        base_title = meta_title or Path(filename).stem
        return ParsedDocument(
            file_name=filename,
            file_path=file_path,
            file_format=".hwpx",
            title=f"{base_title} [빈 문서/손상 파일]",
            date="날짜 미상",
            raw_date="",
            category="행정/기타",
            content="[빈 문서/손상 파일]",
            tables=[],
            encoding="utf-8",
            metadata={
                "author": "",
                "char_count": 0,
                "line_count": 0,
                "table_count": 0,
                "recovery_status": "empty_document",
                "xml_fallback_used": xml_fallback_triggered,
                "parse_note": "[빈 문서/손상 파일]",
            },
        )

    base_title = meta_title or _extract_title_from_text(content, filename, is_markdown=False)
    title = f"[XML 부분 복구됨] {base_title}" if xml_partially_recovered else base_title
    norm_date, raw_date = extract_date(content, filename)
    category = classify_category(base_title, content, tables)

    metadata: dict[str, Any] = {
        "author": extract_author_or_dept(content),
        "char_count": len(content),
        "line_count": len(content.splitlines()),
        "table_count": len(tables),
        "xml_fallback_used": xml_fallback_triggered,
    }
    if xml_partially_recovered:
        metadata["recovery_status"] = "xml_partial_recovered"
        metadata["parse_note"] = "[XML 부분 복구됨]"
    else:
        metadata["recovery_status"] = "normal"

    return ParsedDocument(
        file_name=filename,
        file_path=file_path,
        file_format=".hwpx",
        title=title,
        date=norm_date,
        raw_date=raw_date,
        category=category,
        content=content,
        tables=tables,
        encoding="utf-8",
        metadata=metadata,
    )


def parse_bytes(filename: str, raw_bytes: bytes, file_path: str = "") -> ParsedDocument:
    """Parse a single document from raw bytes based on its filename extension."""
    ext = Path(filename).suffix.lower()
    if ext not in SUPPORTED_EXTENSIONS:
        raise DocumentParseError(
            f"지원하지 않는 파일 형식입니다 ({ext or '확장자 없음'}). "
            f"지원 형식: {', '.join(sorted(SUPPORTED_EXTENSIONS))}"
        )

    resolved_path = file_path or filename
    if ext == ".txt":
        return _parse_txt_bytes(filename, resolved_path, raw_bytes)
    if ext == ".md":
        return _parse_md_bytes(filename, resolved_path, raw_bytes)
    if ext == ".csv":
        return _parse_csv_bytes(filename, resolved_path, raw_bytes)
    if ext == ".xlsx":
        return _parse_xlsx_bytes(filename, resolved_path, raw_bytes)
    if ext == ".hwpx":
        return _parse_hwpx_bytes(filename, resolved_path, raw_bytes)

    raise DocumentParseError(f"지원하지 않는 확장자: {ext}")


def parse_file(path: str | Path) -> ParsedDocument:
    """Parse a single file from disk."""
    file_path = Path(path)
    if not file_path.exists():
        raise DocumentParseError(f"파일을 찾을 수 없습니다: {file_path}")
    if not file_path.is_file():
        raise DocumentParseError(f"파일이 아닙니다: {file_path}")

    try:
        raw_bytes = file_path.read_bytes()
    except OSError as exc:
        raise DocumentParseError(f"파일 읽기 오류: {exc}") from exc

    return parse_bytes(file_path.name, raw_bytes, file_path=str(file_path))


def parse_directory(
    dir_path: str | Path,
    recursive: bool = False,
) -> tuple[list[ParsedDocument], list[ParseErrorInfo]]:
    """Parse all supported files in a directory, isolating per-file errors."""
    root = Path(dir_path)
    if not root.exists() or not root.is_dir():
        raise FileNotFoundError(f"입력 폴더를 찾을 수 없습니다: {root}")

    iterator = root.rglob("*") if recursive else root.iterdir()
    candidate_files = sorted(
        [
            p
            for p in iterator
            if p.is_file()
            and not p.name.startswith("~$")  # Skip Excel/Word temporary lock files
            and p.suffix.lower() in SUPPORTED_EXTENSIONS
        ],
        key=lambda p: p.name.lower(),
    )

    parsed_docs: list[ParsedDocument] = []
    errors: list[ParseErrorInfo] = []

    for fpath in candidate_files:
        try:
            parsed_docs.append(parse_file(fpath))
        except DocumentParseError as exc:
            errors.append(ParseErrorInfo(file_name=fpath.name, file_path=str(fpath), reason=str(exc)))
        except Exception as exc:  # Defensive catch-all for unexpected corrupted payloads
            errors.append(
                ParseErrorInfo(
                    file_name=fpath.name,
                    file_path=str(fpath),
                    reason=f"예기치 못한 파싱 오류: {exc}",
                )
            )

    return parsed_docs, errors
