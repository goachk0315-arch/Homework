"""Generate 10 realistic multi-format sample engineering & administrative documents.

Formats generated in sample_docs/:
- 3 plain text files (.txt) — including 1 CP949-encoded file for encoding detection tests
- 3 Markdown files (.md) — with tables, checkboxes, irregular dates, and status tags
- 2 Excel workbooks (.xlsx) — multi-sheet operational & equipment inspection records
- 2 HWPX files (.hwpx) — valid OWPML ZIP/XML documents with paragraphs and tables

Run directly:
    python generate_samples.py
"""

from __future__ import annotations

import os
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

BASE_DIR = Path(__file__).resolve().parent
SAMPLE_DIR = BASE_DIR / "sample_docs"


def _write_txt_samples(output_dir: Path) -> list[Path]:
    created: list[Path] = []

    # 1. UTF-8: Equipment/Facility HVAC & Boiler Inspection Log
    txt1 = output_dir / "01_facility_hvac_inspection.txt"
    txt1_content = """[설비 점검 일지] 제2연구동 공조기(AHU) 및 보일러실 일일 점검 기록
작성일: 20261205
작성자: 시설관리팀 박진수 대리
구분: 설비/장비 점검


1. 점검 개요
금일 제2연구동 중앙 공조기 12대 및 증기 보일러 6대 등 총 18대 설비를 대상으로 운전 상태와 안전 밸브를 점검함.
전체 설비 가동률은 94.5%로 양호하나, 동절기 부하 증가로 일부 노후 밸브에서 미세 누수 징후가 확인됨.


2. 주요 점검 결과
- 전체 점검 대상: 18대 중 16대 정상 가동, 2대 점검 필요 (합격률 88.9%)
- 보일러 2호기 운전 압력: 3.2 bar (정상 범위 2.8~3.5 bar)
- 공조기 AHU-04 송풍기 베어링 온도: 68.5°C (기준치 60°C 초과)


3. 조치 및 추적 사항
[완료] 보일러 1호기 및 3호기 수위 센서 영점 교정 완료
[이슈] 공조기 AHU-04 송풍기 베어링 과열(68.5°C) 및 이상 진동 발생 — 긴급 베어링 교체 필요
[지연] 지하 기계실 2번 순환펌프 패킹 교체 작업 — 예비 부품 납품 지연으로 12월 10일 순연
- [ ] AHU-04 송풍기 벨트 장력 재점검 및 진동 재측정
- [ ] 보일러실 비상 차단 밸브 월간 동작 테스트 기록지 제출
"""
    txt1.write_text(txt1_content, encoding="utf-8")
    created.append(txt1)

    # 2. CP949: Materials / Warehouse Inventory & Supply Log (tests CP949 auto-detection)
    txt2 = output_dir / "02_materials_warehouse_log.txt"
    txt2_content = """자재 창고 입출고 및 안전재고 점검 메모
작성일자: 12월 6일
담당부서: 물자운영팀 이서연 주임


■ 일일 입출고 요약
금주 중앙 자재창고 총 입고 42건, 불출 37건을 처리하였으며 전체 재고 충족률은 88.2%로 집계됨.
전산 재고와 실물 재고 대조 결과 오차율은 0.4% 이내로 관리 기준(1.0%)을 충족함.


■ 주요 물자 현황 및 특이사항
- 안전재고 미달 품목: 3종 (방진 필터 F-200, 절연 테이프, 고압 호스 커플링)
- 긴급 발주 요청 금액: 총 4,850,000원 (승인 대기)


■ 후속 조치 항목
[진행중] 12월 정기 소모품 통합 발주서 작성 및 협력사 단가 비교 (진척률 70%)
[지연] 방진 필터 F-200 150개 입고 일정 - 제조사 물류 차질로 4일 지연 예상
[이슈] B구역 적재 랙 바코드 스캐너 2대 배터리 불량으로 수기 입력 병행 중
- [ ] 고압 호스 커플링 대체 공급처 견적서 2건 확보
- [x] 11월 말 기준 폐기 자재 12건 반출 정산 완료
"""
    txt2.write_text(txt2_content, encoding="cp949")
    created.append(txt2)

    # 3. UTF-8: Administrative Security & Shift Handover Memo
    txt3 = output_dir / "03_admin_shift_handover.txt"
    txt3_content = """주말·야간 청사 보안 및 행정 지원 인수인계 메모
일시: 2026. 12. 4.
작성: 총무행정팀 최민호 선임


1. 근무 요약
금주 야간 및 주말 당직 기간 동안 외부 방문객 출입증 발급 14건, 시설 관련 행정 민원 12건 중 11건 처리(민원 처리율 91.7%) 완료함.
전 층 보안 순찰 6회 실시 결과 출입문 시건 불량 1건(3층 문서고)을 즉시 시정 조치함.


2. 전달 및 확인 사항
[완료] 12월 방문객 출입 관리 대장 전산 백업 및 결재 상신 완료
[완료] 본관 1층 안내 데스크 비상 연락망 최신화 (내선 번호 8개 수정)
[이슈] 3층 문서고 자동 도어락 카드 리더기 간헐적 인식 오류 발생 (총무팀 수리 접수 필요)
[진행중] 2027년 상반기 회의실 대관 규정 개정안 부서 의견 수렴 중
- [ ] 12월 11일까지 동절기 제설 용품(염화칼슘 20포) 배치 위치 확정
- [ ] 신규 입사자 5명 보안 서약서 원본 취합
"""
    txt3.write_text(txt3_content, encoding="utf-8")
    created.append(txt3)

    return created


def _write_md_samples(output_dir: Path) -> list[Path]:
    created: list[Path] = []

    # 4. Markdown: Weekly Equipment Maintenance Progress
    md1 = output_dir / "04_weekly_engineering_progress.md"
    md1_content = """# 2026년 12월 1주차 설비 유지보수 주간 업무 추진 내역

- **작성일**: 2026-12-07
- **작성부서**: 설비기술팀 (팀장 김도현)
- **분류**: 설비/장비 주간보고

## 1. 주간 핵심 실적
금주 계획된 예방정비(PM) 총 20건 중 17건을 완료하여 **예방정비 달성률 85.0%**를 기록하였습니다.
돌발 고장 3건에 대한 평균 복구시간(MTTR)은 **1.8시간**으로 목표치(2.5시간 이내)를 달성했습니다.

## 2. 세부 작업 추진 현황

| 작업코드 | 대상 설비 | 작업 내용 | 담당자 | 상태 | 비고 |
| --- | --- | --- | --- | --- | --- |
| PM-1201 | 비상 발전기 1호기 | 무부하 시운전 및 연료 필터 점검 | 정우성 | 완료 | 정상 가동 |
| PM-1202 | 냉각탑 2호기 | 동결 방지 히터 절연 저항 측정 | 박진수 | 완료 | 120 MΩ 정상 |
| PM-1203 | 고압 수배전반 | 열화상 카메라 과열 부위 진단 | 김도현 | 진행중 | 2개 패널 잔여 |
| PM-1204 | 압축공기 컴프레서 | 오일 세퍼레이터 교체 | 한지훈 | 지연 | 부품 수급 대기 |
| PM-1205 | 공조기 AHU-04 | 송풍기 베어링 이상 소음 긴급 정비 | 박진수 | 이슈 | 진동 기준 초과 |

## 3. 액션 아이템 및 차주 계획
- [x] [완료] 비상 발전기 1호기 30분 시운전 및 부하 로그 저장
- [x] [완료] 냉각탑 2호기 동파 방지 열선 자동 제어 테스트
- [ ] [진행중] 고압 수배전반 잔여 2개 패널 열화상 측정 (12월 9일 완료 예정)
- [ ] [지연] 압축공기 컴프레서 오일 세퍼레이터 부품 입고 독촉 및 교체
- [ ] [이슈] 공조기 AHU-04 베어링 긴급 발주 및 야간 정비 일정 협의
"""
    md1.write_text(md1_content, encoding="utf-8")
    created.append(md1)

    # 5. Markdown: Data Pipeline & API Performance Technical Review Memo
    md2 = output_dir / "05_data_pipeline_tech_review.md"
    md2_content = """# 센서 데이터 수집 파이프라인 및 API 서버 성능 기술 검토 메모

작성일: 20261206
작성자: 데이터플랫폼팀 윤하늘 선임연구원

## 1. 검토 배경
IoT 설비 센서(총 320개 노드)에서 유입되는 실시간 시계열 데이터의 적재 지연 현상을 분석하고, API 조회 병목 구간을 개선하기 위한 성능 테스트를 수행함.

## 2. 성능 벤치마크 비교

| 측정 항목 | 개선 전 | 개선 후 | 변화율 | 판정 |
| --- | --- | --- | --- | --- |
| API 평균 응답시간 | 420 ms | 135 ms | -67.9% | 완료 |
| 초당 처리량 (TPS) | 680 req/s | 1,250 req/s | +83.8% | 완료 |
| 배치 적재 오류율 | 2.4% | 0.8% | -1.6%p | 진행중 |
| 워커 메모리 사용률 | 92.0% | 89.0% | -3.0%p | 이슈 |

## 3. 핵심 기술 소견
1. 복합 인덱스 재설계 및 커넥션 풀 튜닝 적용으로 API 평균 응답시간이 420ms에서 135ms로 **67.9% 단축**됨.
2. 대용량 CSV/JSON 파싱 워커 프로세스의 메모리 점유율이 피크 시간대 **89.0%**까지 상승하여 OOM 위험이 잔존함.
3. 야간 배치 구간에서 센서 패킷 누락이 간헐적으로 발생(오류율 0.8%)하여 재시도 큐(Dead Letter Queue) 도입이 필요함.

## 4. 후속 기술 과제
- [x] [완료] PostgreSQL 시계열 파티션 테이블 및 복합 인덱스 배포
- [ ] [진행중] 데이터 수집 오류율 0.5% 이하 달성을 위한 재시도 큐 모듈 구현
- [ ] [이슈] 파싱 워커 메모리 누수(89.0% 피크) 원인 프로파일링 및 스트리밍 처리 전환
- [ ] [지연] 외부 기상 API 연동 장애 대응 문서 업데이트 (담당자 일정 중복으로 지연)
"""
    md2.write_text(md2_content, encoding="utf-8")
    created.append(md2)

    # 6. Markdown: Operations & Safety Regular Meeting Minutes
    md3 = output_dir / "06_ops_weekly_meeting_minutes.md"
    md3_content = """# 2026년 12월 운영·안전 관리 정례 회의록

- **회의 일시**: 12월 8일 10:00 ~ 11:30
- **장소**: 본관 4층 대회의실
- **참석자**: 운영본부장 외 12명 (설비기술팀, 물자운영팀, 데이터플랫폼팀, 총무행정팀)

## 1. 주요 안건 요약
1. **4분기 운영 예산 집행 현황 점검**: 전체 예산 1억 2,000만 원 중 현재 집행률 **78.4%**이며, 연말 정산 전 잔여 예산 2,592만 원의 우선 집행 계획을 확정함.
2. **동절기 안전 교육 및 점검 결과**: 전 직원 법정 안전교육 이수율은 **96.0%**(125명 중 120명 이수)로 미이수자 5명은 금주 내 보충 교육을 완료하기로 함.
3. **자재 조달 리드타임 단축 방안**: 최근 핵심 예비품 납품 지연이 3건 누적됨에 따라 복수 공급사 등록 제도를 도입하기로 의결함.

## 2. 결정 사항 및 액션 아이템
- [x] [완료] 동절기 비상 대응 매뉴얼 개정본 전 부서 배포 완료
- [ ] [진행중] 미이수 인원 5명 대상 온라인 안전교육 이수 독려 (기한: 12월 11일)
- [ ] [지연] 노후 소화기 18대 일괄 교체 발주 (행정 품의 지연으로 긴급 결재 요청)
- [ ] [이슈] 4분기 예비품 납품 지연 3건에 대한 협력사 패널티 및 대체 조달처 확보 검토
- [ ] 차기 회의(12월 15일)까지 부서별 2027년 연간 점검 예산안 초안 제출
"""
    md3.write_text(md3_content, encoding="utf-8")
    created.append(md3)

    return created


def _style_header_row(ws, row_idx: int = 1) -> None:
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
    for cell in ws[row_idx]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")


def _write_xlsx_samples(output_dir: Path) -> list[Path]:
    created: list[Path] = []

    # 7. Excel: Equipment Regular Inspection Checklist
    xlsx1 = output_dir / "07_equipment_inspection_checklist.xlsx"
    wb1 = Workbook()
    ws1 = wb1.active
    ws1.title = "장비점검현황"
    ws1.append(["문서제목", "2026년 12월 주요 생산·유틸리티 장비 정기 점검표", "작성일", "2026-12-05", "부서", "설비기술팀"])
    ws1.append([])
    ws1.append(["장비ID", "장비명", "설치위치", "점검일", "온도(°C)", "가동률(%)", "점검결과", "비고"])
    rows1 = [
        ["EQ-001", "중앙 공조기 AHU-01", "제1연구동 옥상", "2026-12-03", 41.2, 98.5, "정상", "필터 청결 양호"],
        ["EQ-002", "중앙 공조기 AHU-04", "제2연구동 기계실", "20261205", 68.5, 81.0, "불량", "[이슈] 송풍기 베어링 과열 및 진동 초과"],
        ["EQ-003", "증기 보일러 1호기", "제2연구동 보일러실", "2026-12-04", 112.0, 96.0, "정상", "압력 3.1 bar 정상"],
        ["EQ-004", "증기 보일러 2호기", "제2연구동 보일러실", "2026-12-05", 114.5, 95.2, "정상", "안전밸브 점검 완료"],
        ["EQ-005", "압축공기 컴프레서 2호", "유틸리티동 1층", "2026-12-05", 74.0, 88.4, "점검필요", "[지연] 오일 세퍼레이터 부품 입고 대기"],
        ["EQ-006", "비상 발전기 1호기", "발전기실", "2026-12-03", 52.0, 100.0, "완료", "무부하 시운전 정상 완료"],
        ["EQ-007", "UPS 무정전전원장치", "전산실 B1", "2026-12-06", 26.8, 99.9, "정상", "배터리 잔량 98%"],
        ["EQ-008", "냉각탑 2호기", "제1연구동 옥상", "2026-12-06", 18.5, 93.0, "진행중", "동파 방지 열선 점검 진행중"],
    ]
    for r in rows1:
        ws1.append(r)
    _style_header_row(ws1, row_idx=3)

    ws1_issues = wb1.create_sheet(title="조치필요목록")
    ws1_issues.append(["장비ID", "이슈내용", "우선순위", "담당자", "목표기한", "상태"])
    ws1_issues.append(["EQ-002", "송풍기 베어링 교체 및 축 정렬", "높음", "박진수", "2026-12-10", "이슈"])
    ws1_issues.append(["EQ-005", "오일 세퍼레이터 교체 작업", "중간", "한지훈", "2026-12-12", "지연"])
    ws1_issues.append(["EQ-008", "동결 방지 히터 온도센서 교정", "보통", "정우성", "2026-12-09", "진행중"])
    _style_header_row(ws1_issues, row_idx=1)

    wb1.save(xlsx1)
    created.append(xlsx1)

    # 8. Excel: Inventory & Materials Order Operations Status
    xlsx2 = output_dir / "08_inventory_operations_status.xlsx"
    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "물자발주현황"
    ws2.append(["문서제목", "2026년 4분기 소모품·물자 발주 및 운영 현황표", "기준일", "2026-12-08", "담당팀", "물자운영팀"])
    ws2.append([])
    ws2.append(["발주번호", "품목명", "카테고리", "요청수량", "입고수량", "단가(원)", "상태", "비고"])
    rows2 = [
        ["PO-2612-01", "방진 필터 F-200", "설비소모품", 150, 0, 18000, "지연", "[지연] 제조사 출고 4일 지연"],
        ["PO-2612-02", "고압 호스 커플링", "유지보수자재", 40, 25, 32000, "진행중", "15개 분할 납품 예정"],
        ["PO-2612-03", "절연 안전장갑 (특고압)", "안전물자", 60, 60, 24000, "완료", "검수 합격 및 창고 입고 완료"],
        ["PO-2612-04", "바코드 스캐너 배터리팩", "물류장비", 10, 0, 45000, "이슈", "[이슈] 기존 재고 2대 불량 긴급발주"],
        ["PO-2612-05", "염화칼슘 25kg", "동절기운영", 30, 30, 15000, "완료", "제설 창고 배치 완료"],
        ["PO-2612-06", "열화상 점검용 교정타겟", "계측자재", 5, 5, 110000, "완료", "설비기술팀 불출 완료"],
    ]
    for r in rows2:
        ws2.append(r)
    _style_header_row(ws2, row_idx=3)

    ws2_dept = wb2.create_sheet(title="부서별배정")
    ws2_dept.append(["부서명", "배정건수", "충족률(%)", "잔여예산(만원)", "비고"])
    ws2_dept.append(["설비기술팀", 24, 87.5, 820, "필터 입고 지연 영향"])
    ws2_dept.append(["물자운영팀", 18, 94.4, 410, "바코드 스캐너 교체 필요"])
    ws2_dept.append(["데이터플랫폼팀", 9, 100.0, 350, "정상 집행"])
    ws2_dept.append(["총무행정팀", 15, 93.3, 1012, "소화기 교체 품의 진행중"])
    _style_header_row(ws2_dept, row_idx=1)

    wb2.save(xlsx2)
    created.append(xlsx2)

    return created


def _build_hwpx_xml(paragraphs: list[str], tables: list[list[list[str]]]) -> str:
    """Build valid OWPML Contents/section0.xml with paragraphs and tables."""
    parts: list[str] = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<hs:sec xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" '
        'xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" '
        'xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core">',
    ]

    for idx, text in enumerate(paragraphs):
        safe_text = escape(text)
        parts.append(
            f'  <hp:p id="{idx + 1}" paraPrIDRef="0" styleIDRef="0">'
            f'<hp:run charPrIDRef="0"><hp:t>{safe_text}</hp:t></hp:run>'
            f'</hp:p>'
        )

    for tbl_idx, table in enumerate(tables):
        row_cnt = len(table)
        col_cnt = max((len(r) for r in table), default=0)
        parts.append(f'  <hp:p id="{len(paragraphs) + tbl_idx + 1}" paraPrIDRef="0" styleIDRef="0">')
        parts.append('    <hp:run charPrIDRef="0">')
        parts.append(f'      <hp:tbl id="{tbl_idx + 100}" rowCnt="{row_cnt}" colCnt="{col_cnt}">')
        for r_idx, row in enumerate(table):
            parts.append("        <hp:tr>")
            for c_idx, cell_val in enumerate(row):
                safe_cell = escape(cell_val)
                parts.append(
                    f'          <hp:tc name="" header="{1 if r_idx == 0 else 0}">'
                    f'<hp:subList><hp:p id="{r_idx * 100 + c_idx}" paraPrIDRef="0" styleIDRef="0">'
                    f'<hp:run charPrIDRef="0"><hp:t>{safe_cell}</hp:t></hp:run>'
                    f'</hp:p></hp:subList></hp:tc>'
                )
            parts.append("        </hp:tr>")
        parts.append("      </hp:tbl>")
        parts.append("    </hp:run>")
        parts.append("  </hp:p>")

    parts.append("</hs:sec>")
    return "\n".join(parts)


def _create_hwpx_file(
    path: Path,
    title: str,
    paragraphs: list[str],
    tables: list[list[list[str]]],
) -> None:
    """Create a standards-compliant OWPML .hwpx ZIP package."""
    container_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<ocf:container xmlns:ocf="urn:oasis:names:tc:opendocument:xmlns:container">
  <ocf:rootfiles>
    <ocf:rootfile full-path="Contents/content.hpf" media-type="application/hwpml-package+xml"/>
  </ocf:rootfiles>
</ocf:container>
"""
    content_hpf = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<opf:package xmlns:opf="http://www.idpf.org/2007/opf/" version="" unique-identifier="" id="">
  <opf:metadata>
    <opf:title>{escape(title)}</opf:title>
    <opf:language>ko</opf:language>
  </opf:metadata>
  <opf:manifest>
    <opf:item id="header" href="Contents/header.xml" media-type="application/xml"/>
    <opf:item id="section0" href="Contents/section0.xml" media-type="application/xml"/>
  </opf:manifest>
  <opf:spine>
    <opf:itemref idref="header" linear="yes"/>
    <opf:itemref idref="section0" linear="yes"/>
  </opf:spine>
</opf:package>
"""
    header_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<hh:head xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" version="1.4" secCnt="1"/>
"""
    section0_xml = _build_hwpx_xml(paragraphs, tables)

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("mimetype", "application/hwp+zip", compress_type=zipfile.ZIP_STORED)
        zf.writestr("META-INF/container.xml", container_xml)
        zf.writestr("Contents/content.hpf", content_hpf)
        zf.writestr("Contents/header.xml", header_xml)
        zf.writestr("Contents/section0.xml", section0_xml)


def _write_hwpx_samples(output_dir: Path) -> list[Path]:
    created: list[Path] = []

    # 9. HWPX: Network & Backup Server Redundancy Technical Report
    hwpx1 = output_dir / "09_network_server_tech_report.hwpx"
    _create_hwpx_file(
        path=hwpx1,
        title="사내 네트워크 및 백업 서버 이중화 기술 검토 보고서",
        paragraphs=[
            "사내 네트워크 및 백업 서버 이중화 기술 검토 보고서",
            "작성일: 2026년 12월 7일 | 작성부서: 데이터플랫폼팀 인프라파트",
            "",
            "1. 검토 목적 및 현황",
            "핵심 업무 서버 14대 및 백업 스토리지(총 48TB)의 장애 대응 능력을 점검한 결과, 최근 30일 백업 성공률은 98.5%로 측정됨.",
            "다만 주간 피크 시간대 코어 스위치 대역폭 사용률이 74.0%에 도달하여 이중화 회선 절체 테스트가 시급함.",
            "",
            "2. 주요 점검 및 조치 항목",
            "[완료] DB 주 서버 스냅샷 자동화 스크립트 배포 및 복구 검증(RTO 24분 달성)",
            "[진행중] 원격지 백업 스토리지 증설 16TB 구성 및 동기화 테스트",
            "[이슈] 백업 서버 2호기 RAID 컨트롤러 펌웨어 경고 발생 — 무중단 패치 일정 조율 필요",
            "[지연] 외부 VPN 게이트웨이 이중화 절체 모의훈련 (보안팀 일정 조율로 12월 14일 연기)",
            "- [ ] 코어 스위치 포트 미러링 로그 보관 주기 90일 확대 적용",
        ],
        tables=[
            [
                ["구분", "대상 시스템", "현재 지표", "목표 기준", "상태"],
                ["백업 안정성", "백업 서버 1·2호기", "성공률 98.5%", "99.5% 이상", "이슈"],
                ["장애 복구", "업무 DB 클러스터", "RTO 24분", "30분 이내", "완료"],
                ["네트워크", "코어 스위치 백본", "사용률 74.0%", "70% 이하 권장", "진행중"],
                ["원격 보안", "VPN 게이트웨이", "모의훈련 미실시", "분기 1회", "지연"],
            ]
        ],
    )
    created.append(hwpx1)

    # 10. HWPX: Q4 Internal Administrative & Document Audit Plan
    hwpx2 = output_dir / "10_admin_q4_audit_plan.hwpx"
    _create_hwpx_file(
        path=hwpx2,
        title="2026년 4분기 내부 행정·문서관리 정기 감사 추진 계획서",
        paragraphs=[
            "2026년 4분기 내부 행정·문서관리 정기 감사 추진 계획서",
            "문서번호: 행감-2026-412 | 시행일: 12월 9일 | 주관: 총무행정팀",
            "",
            "1. 감사 개요",
            "전사 8개 부서를 대상으로 2026년 4분기 결재 문서 표준화 준수 여부 및 개인정보·보안 문서 보관 실태를 점검함.",
            "사전 자가진단 결과 평균 문서 표준화 준수율은 91.0%이며, 이전 분기 대비 4.2%p 향상됨.",
            "",
            "2. 중점 점검 사항 및 후속 과제",
            "[완료] 8개 대상 부서 사전 체크리스트 배포 및 자가진단 결과 회수(회수율 100%)",
            "[진행중] 설비기술팀·물자운영팀 현장 서류함 및 전자결재 대장 대조 점검",
            "[이슈] 일부 부서(2개 팀)에서 구버전 품의 양식 사용 및 보존연한 미기재 사례 4건 확인",
            "- [ ] 12월 18일까지 4건 시정 조치 결과 보고서 취합",
            "- [ ] 2027년 전자문서 자동 분류·요약 시스템 시범 도입 검토안 상신",
        ],
        tables=[
            [
                ["점검단계", "추진일정", "대상", "진척률", "상태"],
                ["사전 자가진단", "12월 1일 ~ 12월 5일", "전사 8개 부서", "100%", "완료"],
                ["현장 표본 감사", "12월 8일 ~ 12월 12일", "4개 핵심 부서", "60%", "진행중"],
                ["시정 조치 확인", "12월 15일 ~ 12월 18일", "지적 사항 4건", "0%", "이슈"],
                ["최종 결과 보고", "12월 22일", "경영진 보고", "0%", "진행중"],
            ]
        ],
    )
    created.append(hwpx2)

    return created


def generate_all_samples(output_dir: Path = SAMPLE_DIR) -> list[Path]:
    """Create sample_docs/ directory and populate it with 10 sample documents."""
    output_dir.mkdir(parents=True, exist_ok=True)
    created: list[Path] = []
    created.extend(_write_txt_samples(output_dir))
    created.extend(_write_md_samples(output_dir))
    created.extend(_write_xlsx_samples(output_dir))
    created.extend(_write_hwpx_samples(output_dir))
    return created


if __name__ == "__main__":
    files = generate_all_samples()
    print(f"[AutoDocSummarizer] 샘플 문서 {len(files)}개 생성 완료 ({SAMPLE_DIR}):")
    for f in files:
        size_kb = os.path.getsize(f) / 1024
        print(f"  - {f.name} ({size_kb:.1f} KB)")
