# AutoDocSummarizer — 다중 포맷 업무·기술 문서 자동 정리 및 요약 도구

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-Web%20Dashboard-FF4B4B?logo=streamlit&logoColor=white)
![Zero-API](https://img.shields.io/badge/External%20API-None%20(100%25%20Local)-15803D)
![Tests](https://img.shields.io/badge/Pytest-9%20Passed-2B5B84)

> **대학원 기말 프로젝트 최종 제출물**  
> 외부 유료 API 키나 인터넷 연결 없이 로컬·보안(폐쇄망) 환경에서 즉시 실행 가능한 Python 기반 다중 포맷(`.txt`, `.md`, `.xlsx`, `.csv`, `.hwpx`) 업무·기술 문서 자동 파싱·분류·요약·보고서 생성 도구입니다.

---

## 1. 프로젝트 개요 (Project Overview)

### 프로젝트명
**AutoDocSummarizer (다중 포맷 업무·기술 문서 자동 정리 및 요약 도구)**

### 기획 의도 및 배경
현업 엔지니어링·시설관리·행정 조직에서는 일일 설비 점검 일지(`.txt`), 주간 업무 추진 내역·기술 검토 메모·회의록(`.md`), 장비 점검표·물자 발주 현황(`.xlsx`/`.csv`), 한글 표준 공문서(`.hwpx`) 등 **서로 다른 포맷의 비정형 문서가 혼재**되어 생산됩니다.

기존에는 담당자가 문서를 일일이 열어 인코딩 깨짐을 수동 복구하고, 불규칙한 날짜·표·이슈 태그를 복사해 주간 보고서를 재작성하는 **수작업 병목 현상**이 반복되었습니다. 또한 사내 보안 규정상 외부 클라우드 LLM API로 내부 문서를 전송하기 어려운 환경도 많습니다.

**AutoDocSummarizer**는 이러한 실무 제약을 해결하기 위해 다음 목표를 중심으로 설계되었습니다.
- **Zero-API 로컬 완결성**: 외부 유료 API 키 없이 `git clone` 후 즉시 실행 및 재현 가능
- **비정형·손상 문서 복원력**: 구형 CP949 인코딩, 상단 빈 행·병합 셀 엑셀, XML 태그가 깨진 `.hwpx` 파일까지 중단 없이 안전하게 처리
- **의사결정 중심 보고서 자동화**: 4대 카테고리 자동 분류, 액션 아이템(`완료`/`진행중`/`이슈`) 트래커, 정량 성과 하이라이트를 Markdown(`.md`) 및 Word(`.docx`) 보고서로 원클릭 출력

---

## 2. 주요 기능 (Key Features)

### 2.1 다중 포맷 통합 파싱 (`src/parser.py`)
- **5종 문서 포맷 지원**: `.txt`, `.md`, `.xlsx`, `.csv`, `.hwpx`(OWPML 표준 XML) 통합 파싱 및 파일 경로/바이트 스트림 동시 지원
- **인코딩 자동 감지**: `UTF-8-SIG` → `UTF-8` → `CP949` → `EUC-KR` → `charset-normalizer` 순차 감지로 윈도우 구형 한글 텍스트 파일 깨짐 방지
- **불규칙 데이터 정규화**:
  - 비정형 날짜(`20261205`, `12월 6일`, `2026. 12. 4.`, `2026.12.09(수)`, `2026년 12월 7일` 등)를 `YYYY-MM-DD` 표준 형식으로 자동 변환
  - 엑셀 상단 빈 행, 병합 셀, 혼합 문자열 실적치(`완료(100%)`, `-`) 및 메타데이터 행 자동 식별·표 추출
- **손상된 HWPX 다단계 복구(Fallback) 파싱**:
  - **1단계**: `xml.etree.ElementTree`로 `Contents/section*.xml` 문단 및 `<hp:tbl>` 표 정상 추출
  - **2단계**: `ET.ParseError` 발생 시 오류로 즉시 제외하지 않고 원본 XML 바이트를 `UTF-8(errors="ignore")`로 디코딩한 뒤 정규식(`re.findall(r">([^<>]+)<", raw_xml)`)으로 태그 사이 본문 텍스트를 강제 복구하며 `[XML 부분 복구됨]` 태그 부여
  - **3단계**: 복구 후에도 텍스트가 전혀 없는 완전 빈/손상 파일은 파싱 오류 목록이 아닌 `[빈 문서/손상 파일]` 상태로 안전하게 요약 목록에 포함

### 2.2 성과 중심 요약 및 분류 (`src/summarizer.py`)
- **4대 업무 카테고리 자동 분류**: 제목(가중치 4x)·본문·표 키워드 스코어링을 통해 `설비/장비`, `물자/운영`, `데이터/기술`, `행정/기타`로 자동 분류
- **액션 아이템 상태 집계**: `[완료]`, `[진행중]`, `[지연]`, `[이슈]`, `- [x]`, `- [ ]` 및 표 상태 컬럼(`불량`, `점검필요`, `배송지연` 등)을 파싱해 `완료` / `진행중` / `이슈`로 자동 분류 및 중복 제거
- **정량 지표(KPI) 자동 추출**: 가동률·달성률·충족률·응답시간·온도·압력·예산 등 핵심 수치를 문맥과 함께 추출하고, 엑셀/CSV 시트는 정상률·평균 가동률·입고율을 자동 집계
- **핵심 키워드 및 3줄 요약**: TF-IDF 및 위치·정량·이슈 가중치 기반 추출 요약으로 문서별 3줄 핵심 요약과 전체 통합 요약(Executive Summary) 생성

### 2.3 다중 포맷 보고서 출력 (`src/exporter.py`)
- **Markdown(`.md`) 종합 요약본**: KPI 요약 테이블, 전체 종합 요약, 카테고리별 현황, 정량 수치 하이라이트, 액션 아이템 트래커, 문서별 3줄 요약 및 파싱 비고란을 계층형 구조로 출력
- **Word(`.docx`) 보고서**: 한글 폰트(**맑은 고딕**, `w:eastAsia` 포함) 일괄 적용, 네이비 배너 타이틀, 4분할 **핵심 지표(KPI) 박스**, 헤더 고정·줄무늬(Zebra) 요약 표, 글머리 기호, 상태별 색상 강조(이슈 적색 / 진행중 청색 / 완료 녹색)

### 2.4 듀얼 실행 인터페이스
- **CLI 배치 도구 (`cli.py`)**: 폴더 또는 단일 파일을 지정해 `output/` 폴더에 `.md` / `.docx` 보고서를 즉시 일괄 생성
- **Streamlit 웹 대시보드 (`app.py`)**: `sample_docs/` 원클릭 불러오기 및 다중 파일 드래그 앤 드롭 업로드, 카테고리·형식 필터링, 4개 탭(통합 보고서 / 액션 트래커 / 문서별 상세 / 다운로드) 실시간 미리보기 제공

---

## 3. 디렉토리 구조 (Project Structure)

```text
Homework/
├── .gitignore                                 # Git 제외 설정 (__pycache__, .pytest_cache 등)
├── README.md                                  # 프로젝트 최종 설명서 및 개발·디버깅 기록
├── requirements.txt                           # Python 패키지 의존성 목록
├── pytest.ini                                 # Pytest 실행 설정 (pythonpath, testpaths)
├── generate_samples.py                        # 기본 샘플 문서 10종 자동 생성 스크립트
├── cli.py                                     # CLI 일괄 분석·보고서 생성 진입점
├── app.py                                     # Streamlit 웹 대시보드 애플리케이션
├── src/
│   ├── __init__.py                            # 핵심 API 패키지 내보내기
│   ├── models.py                              # 공통 데이터 모델 (ParsedDocument, IntegratedReport 등)
│   ├── parser.py                              # 다중 포맷 통합 파서 및 HWPX 3단계 복구 엔진
│   ├── summarizer.py                          # 카테고리 분류·키워드·액션아이템·정량지표·요약 엔진
│   └── exporter.py                            # Markdown(.md) 및 Word(.docx) 보고서 생성기
├── sample_docs/                               # 즉시 테스트 가능한 기본 샘플 10종 + 예외 테스트 5종
│   ├── 01_facility_hvac_inspection.txt        # [TXT/UTF-8] 공조기·보일러 설비 점검 일지
│   ├── 02_materials_warehouse_log.txt         # [TXT/CP949] 자재 창고 입출고 및 안전재고 메모
│   ├── 03_admin_shift_handover.txt            # [TXT/UTF-8] 야간·주말 보안 및 행정 인수인계 메모
│   ├── 04_weekly_engineering_progress.md      # [MD] 설비 유지보수 주간 업무 추진 내역
│   ├── 05_data_pipeline_tech_review.md        # [MD] 센서 데이터 파이프라인·API 성능 기술 검토
│   ├── 06_ops_weekly_meeting_minutes.md       # [MD] 운영·안전 관리 정례 회의록
│   ├── 07_equipment_inspection_checklist.xlsx # [XLSX] 주요 장비 정기 점검표 (2개 시트)
│   ├── 08_inventory_operations_status.xlsx    # [XLSX] 소모품·물자 발주 및 부서별 배정 현황표
│   ├── 09_network_server_tech_report.hwpx     # [HWPX] 네트워크·백업 서버 이중화 기술 보고서
│   ├── 10_admin_q4_audit_plan.hwpx            # [HWPX] 4분기 내부 행정·문서관리 감사 계획서
│   ├── edge_cp949.txt                         # [예외 테스트] 구형 CP949 인코딩 설비 이슈 메모
│   ├── edge_no_structure.md                   # [예외 테스트] 제목·날짜·태그 없는 비정형 줄글
│   ├── edge_messy.xlsx                        # [예외 테스트] 상단 빈 행·요일 날짜·혼합 실적치·병합 셀
│   ├── edge_empty_corrupt.hwpx                # [예외 테스트] 닫는 태그 누락·빈 XML 손상 HWPX
│   └── test_weird.txt                         # [예외 테스트] 단일 단문 비정형 업무 메모
├── output/                                    # CLI / 웹 앱으로 자동 생성된 최종 보고서
│   ├── integrated_summary_report.md           # 생성된 Markdown 종합 요약본
│   └── integrated_summary_report.docx         # 생성된 Word 보고서 (맑은 고딕 스타일)
└── tests/
    └── test_autodoc.py                        # 파서·복구·요약·익스포터·CLI 자동화 테스트 (9건)
```

---

## 4. 설치 및 실행 방법 (Installation & Quick Start)

> **권장 환경**: Python 3.10 이상 (Windows / macOS / Linux 지원)

### 1) 저장소 클론 및 의존성 설치

```bash
git clone <repository-url>
cd Homework
pip install -r requirements.txt
```

### 2) CLI로 샘플 데이터 즉시 실행 (`sample_docs/` → `output/`)

```bash
python cli.py --input sample_docs --format all
```

실행 결과로 `output/` 폴더에 두 보고서가 자동 생성됩니다.
- `output/integrated_summary_report.md`
- `output/integrated_summary_report.docx`

**주요 CLI 옵션 예시**
```bash
# Markdown만 출력
python cli.py --input sample_docs --format md --output output

# Word(.docx)만 출력 + 보고서 제목 지정
python cli.py --input sample_docs --format docx --title "2026년 12월 1주차 통합 업무 보고서"

# 단일 파일만 개별 분석
python cli.py --input sample_docs/05_data_pipeline_tech_review.md --format all
```

### 3) Streamlit 웹 대시보드 실행

```bash
streamlit run app.py
```

브라우저가 열리면 좌측 사이드바에서 **① 샘플 폴더 불러오기(`sample_docs`)** 또는 **② 파일 직접 업로드(드래그 앤 드롭)** 를 선택하여 통합 요약, 이슈 트래커, 문서별 3줄 요약을 확인하고 `.md` / `.docx` 파일로 즉시 다운로드할 수 있습니다.

### 4) 자동화 테스트 및 샘플 재생성

```bash
# 전체 단위·통합 테스트 실행 (9개 테스트 케이스)
pytest -v

# 기본 샘플 10종 초기화/재생성 (선택)
python generate_samples.py
```

---

## 5. LLM 코딩 에이전트 활용 및 트러블슈팅 기록 (Development & Debugging Log)

### 사용 도구
- **Google Antigravity** (에이전틱 코딩 워크스페이스 기반 설계·구현·테스트·디버깅)

### 핵심 프롬프트 전략 요약

| 단계 | 프롬프트 전략 | 핵심 내용 및 산출물 |
| :--- | :--- | :--- |
| **1단계: 초기 아키텍처 스캐폴딩** | **요구사항·모듈·제약조건 일괄 명세** | 외부 유료 API 배제, 4종 포맷 샘플 10개 자동 생성(`generate_samples.py`), `src/` 계층 분리(`models` → `parser` → `summarizer` → `exporter`), 듀얼 인터페이스(`cli.py`, `app.py`) 및 `pytest` 검증 체계를 한 번에 구조화하여 초기 프로토타입을 신속히 구축 |
| **2단계: 예외 케이스 스트레스 테스트 & 고도화** | **적대적 엣지 케이스 주입 후 점진적 개선** | 기존 코드를 건드리지 않고 먼저 까다로운 예외 파일 4종(`edge_cp949.txt`, `edge_no_structure.md`, `edge_messy.xlsx`, `edge_empty_corrupt.hwpx`)을 생성해 파서·요약기의 실제 한계를 노출시킨 뒤, 관측된 오류 로그(`ET.ParseError` 등)를 근거로 정규식 기반 다단계 복구(Fallback) 로직을 반복 검증하며 고도화 |

### 주요 문제 해결(디버깅) 사례

| 번호 | 문제 상황 (대상 파일) | 원인 분석 | 해결 방안 및 검증 결과 |
| :---: | :--- | :--- | :--- |
| **1** | **구형 CP949 인코딩 깨짐 및 비정형 서술문 누락** (`edge_cp949.txt`, `edge_no_structure.md`) | 윈도우 구형 CP949 문서를 UTF-8로 고정 디코딩 시 `UnicodeDecodeError`가 발생하며, 제목(`#`)·날짜·태그가 없는 순수 줄글(`edge_no_structure.md`)은 정형 규칙 기반 추출에서 제목·날짜 메타데이터가 비거나 빈 결과로 누락될 위험이 존재 | `detect_and_decode()`에 `UTF-8-SIG` → `UTF-8` → `CP949` → `EUC-KR` → `charset-normalizer` 순차 감지 체인을 적용하고, CP949 비호환 문자(`—`) 검증 및 파일명/첫 문장 폴백 제목·`날짜 미상` 안전 기본값 처리를 적용해 100% 정상 파싱 확인 |
| **2** | **엑셀 상단 빈 행·요일 날짜·혼합 문자열 실적치·병합 셀 파싱 오류** (`edge_messy.xlsx`) | 1~2행이 비어 있고 3행에 헤더가 위치하며, 병합 셀(`A4:A5`, `A6:A7`, `A8:F8`)로 인해 일부 셀이 `None`으로 읽힘. 또한 `'2026.12.09(수)'` 요일 표기와 `'완료(100%)'`, `'-'` 같은 혼합 문자열이 수치 집계 시 형변환 오류를 유발할 수 있음 | `_parse_xlsx_bytes()`에서 공백 행을 자동 스킵해 실제 헤더 행을 동적 탐지하고, `_format_cell_value()`로 `None`/혼합 문자열을 안전하게 정규화. 날짜 정규식(`YYYY.MM.DD`)이 괄호 요일을 무시하고 `2026-12-09`로 정규화하며, 수치 집계 시 숫자 패턴이 매칭되는 셀만 선별 계산해 예외 없이 5행·이슈 2건 정상 집계 확인 |
| **3** | **손상된 HWPX의 `ET.ParseError (no element found)`로 인한 파싱 제외** (`edge_empty_corrupt.hwpx`) | `Contents/section0.xml` 내부 닫는 태그가 누락된 불완전 XML을 `ET.fromstring()`으로만 파싱할 경우 `ET.ParseError: no element found: line 1, column 183` 예외가 발생해 파일 전체가 파싱 제외/오류 목록으로 분류됨 | `src/parser.py`의 `_parse_hwpx_bytes()`에 **3단계 Fallback 복구**를 구현: `ET.ParseError` 포착 시 원본 바이트를 `decode("utf-8", errors="ignore")` 후 `re.findall(r">([^<>]+)<", raw_xml)`로 본문 텍스트를 강제 복구(`"[XML 부분 복구됨]"` 표시). 텍스트가 완전히 비어 있으면 오류 목록 대신 `"[빈 문서/손상 파일]"` 상태로 정상 요약 목록에 포함시켜 **15건 전체 파싱 성공 / 오류 0건** 및 `pytest` **9/9 통과** 달성 |

> **운영 팁 (Streamlit 모듈 캐시)**: `src/parser.py` 등 하위 모듈 수정 후 기존에 떠 있던 `streamlit run app.py` 세션이 이전 모듈을 메모리에 유지하는 경우가 있으므로, 코드 수정 반영 시 Streamlit 프로세스를 재시작하면 즉시 최신 파싱 결과가 UI에 반영됩니다.

---

## 6. 기술 스택 (Tech Stack)

- **Core**: Python 3.10+ (`re`, `zipfile`, `xml.etree.ElementTree`, `csv`, `dataclasses`)
- **Document & Data**: `openpyxl`, `python-docx`, `pandas`, `charset-normalizer`
- **Web Dashboard**: `streamlit`
- **Testing**: `pytest`
