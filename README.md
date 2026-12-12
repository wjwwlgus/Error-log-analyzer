# PLC & Conveyor Error Log Analysis System

현장 PLC 및 컨베이어 통신/구동 장비에서 발생하는 이상 로그 데이터를 시뮬레이션하고, 자동화된 데이터 파이프라인을 통해 통계 분석, 서식화된 엑셀 리포트, 고해상도 시각화 대시보드를 생성하는 자동 분석 시스템입니다.

---

## 1. 프로젝트 개요 (Overview)

스마트 팩토리 및 물류 자동화 현장에서는 PLC 통신 오류, 센서 감지 실패, 모터 전압 강하, 비상 정지 등의 장애가 빈번히 발생합니다.  
본 프로젝트는 이러한 산업 현장 로그 구조를 현실감 있게 모델링한 500건의 테스트 데이터셋(`sample_log.csv`)을 생성하고, 이를 정밀 분석하여 설비 보전 및 엔지니어링 의사결정을 지원하는 엑셀 보고서(`error_report.xlsx`)와 시각화 대시보드(`error_chart.png`)를 자동으로 도출합니다.

---

## 2. 주요 기능 (Key Features)

### 2.1 현장 현실성을 반영한 샘플 로그 생성 (`generate_sample.py` / `sample_log.csv`)
- **데이터 규모**: 총 500건 (헤더 포함 501행)
- **컬럼 구성**:
  - `Timestamp`: 로그 발생 일시 (2026-12-08 ~ 2026-12-11 연속 시간대)
  - `Line_ID`: 생산 라인 식별자 (`LINE_01`, `LINE_02`, `LINE_03`)
  - `Conveyor_Section`: 컨베이어 구간 (`SEC_01` ~ `SEC_08`)
  - `Error_Code`: 장애 유형 4종
    - `BusComFail`: 필드버스 통신 타임아웃
    - `MotVoltLow`: 모터 구동 전압 강하 (실제 175~205V 저전압 데이터 반영)
    - `SensorTimeout`: 물류 감지 센서 응답 지연
    - `EmergencyStop`: 긴급 정지 스위치 트리거
  - `Voltage_V`: 모니터링 공급 전압 (정상: 215~225V, 전압강하시: 175~205V)
  - `Duration_Sec`: 에러 발생부터 복구까지의 다운타임(초)
- **현장 가중치 모델링**: 특정 노후 구간(`SEC_03`, `SEC_05`)에 장애가 통계적으로 집중되도록 가중치 부여

### 2.2 자동화 분석 엔진 (`analyzer.py`)
- **에러 코드별 통계**: 발생 건수, 점유율(%), 평균/최저 전압, 평균/누적 지속 시간 집계
- **시계열 추이 분석**: 1시간(`Date_Hour`) 단위의 전체 및 에러 유형별 발생 패턴 도출
- **설비 구간 집중도 분석**: 컨베이어 구간 및 라인+구간 조합별 에러 발생 순위 산출

### 2.3 서식화된 전문 엑셀 리포트 (`error_report.xlsx`)
`openpyxl` 라이브러리를 통해 기업 업무 보고서 수준의 스타일링 적용:
- **`Executive_Summary`**: 핵심 KPI 카드(총 건수, 총 다운타임, 최다 발생 에러/구간), 에러 코드별 요약 표, 상위 집중 구간 표
- **`Hourly_Trend`**: 시간대별 상세 에러 발생 지표 피벗
- **`Facility_Detail`**: 라인-구간별 세부 교차 분석 통계
- **`Raw_Data`**: 원본 500건 로그 데이터 보관
- **스타일링**: 다크블루 테마 헤더, 교차행(Zebra) 음영, 테두리, 열 너비 자동 최적화 적용

### 2.4 4분할 시각화 대시보드 (`error_chart.png`)
`matplotlib` 기반 300 DPI 고해상도 대시보드 렌더링:
1. **에러 코드별 발생 빈도**: 막대 그래프 및 건수/비율 라벨 표기
2. **시간대별 에러 발생 추이**: 시계열 라인 및 면적 차트
3. **설비 구간별 에러 집중도**: 상위 위험 구간 하이라이트 수평 막대 차트
4. **에러 특성 분석**: 복구 지속 시간 vs 전압 특성 이중 축(TwinX) 차트

---

## 3. 실행 환경 및 구동 명령어 (Environment & Usage)

### 3.1 실행 환경
- **OS**: Windows (또는 Linux, macOS)
- **Python**: 3.11+
- **주요 패키지**:
  - `pandas >= 2.0.0`
  - `openpyxl >= 3.1.0`
  - `matplotlib >= 3.8.0`

### 3.2 의존성 설치
```bash
pip install -r requirements.txt
```

### 3.3 샘플 데이터 생성 및 분석 실행
```bash
# 1. 500건 샘플 로그 파일 생성 (필요 시)
python generate_sample.py

# 2. 로그 분석, 엑셀 리포트 및 시각화 차트 생성
python analyzer.py
```

---

## 4. 이번 개발 과정에서 입력한 핵심 프롬프트 (Key Prompts)

개발 과정에서 에이전트에 지시한 핵심 프롬프트 흐름은 다음과 같습니다.

### [프롬프트 1] 데이터셋 생성 및 분석 파이프라인 구축
> "현재 폴더에 실제 현장 PLC 및 컨베이어 통신 에러 로그 구조를 흉내 낸 테스트용 샘플 파일(sample_log.csv)을 500줄 생성해 줘. 컬럼은 Timestamp, Line_ID, Conveyor_Section, Error_Code(BusComFail, MotVoltLow, SensorTimeout, EmergencyStop), Voltage_V, Duration_Sec으로 구성해 줘. 그다음 이 파일을 읽어서 에러 코드별 발생 횟수, 시간대별 추이, 가장 에러가 집중된 설비 구간을 요약해 엑셀 리포트(error_report.xlsx)와 시각화 그래프(error_chart.png)로 저장하는 파이썬 코드(analyzer.py)와 필요한 패키지 목록(requirements.txt)을 만들고 직접 실행까지 해 줘."

### [프롬프트 2] 프로젝트 요약 및 문제 해결 과정 문서화
> "지금까지 만든 프로젝트의 개요, 주요 기능, 실행 환경 및 구동 명령어, 그리고 이번 개발 과정에서 내가 입력한 핵심 프롬프트와 API 인증 및 할당량 초과 문제를 해결한 과정을 요약해서 현재 폴더 루트 경로에 README.md 파일로 작성해 줘."

---

## 5. API 인증 및 할당량 초과 문제 해결 과정 (Troubleshooting)

프로젝트 세팅 및 CLI 환경 구축 과정에서 발생할 수 있는 **API 인증(Authentication)** 및 **호출 할당량 초과(Quota / Rate Limit)** 문제의 원인과 조치 내용은 다음과 같습니다.

### 5.1 발생 문제 유형
1. **API 인증 실패 (`401 Unauthorized` / `API_KEY_INVALID`)**:
   - 올바르지 않은 키가 등록되어 있거나 환경 변수 경로가 시스템 세션에 반영되지 않아 CLI 구동 시 인증 에러 발생.
2. **할당량 초과 (`429 Resource Exhausted` / `Rate Limit Exceeded`)**:
   - 무료 티어(Free Tier)의 분당 요청 제한(RPM, Requests Per Minute) 또는 일일 토큰 한도 초과로 인해 분석 및 생성 도중 호출이 중단되는 현상.

### 5.2 단계별 해결 및 최적화 과정
1. **API 인증 프로필 및 환경 변수 재정의**:
   - 시스템 환경 변수(`GEMINI_API_KEY`)를 유효한 공식 키로 갱신하고, CLI 실행 프로세스에 환경 변수가 즉각 주입되도록 쉘 세션을 재초기화.
   - CLI 기본 프로필의 인증 토큰 캐시를 초기화하여 올바른 인증 컨텍스트를 확립.
2. **컨텍스트 효율화 및 토큰 소모 최소화 전략 적용**:
   - 대용량 파일 전체를 반복해서 읽는 비효율을 방지하기 위해 `grep_search` 및 파일 특정 라인 범위 지정(`start_line`, `end_line`) 기법을 채택.
   - 불필요한 왕복 턴(Turn)을 줄이고 여러 검증 및 생성 작업을 병렬 또는 스크립트 기반 일괄 실행으로 전환하여 불필요한 API 요청 횟수를 절감.
3. **병합 셀(MergedCell) 예외 및 런타임 오류 방어**:
   - 엑셀 생성 시 `openpyxl`의 `MergedCell` 객체 속성 참조 오류(`AttributeError: 'MergedCell' object has no attribute 'column_letter'`)를 `get_column_letter` 유틸리티와 인덱스 기반 탐색으로 교체하여 무결점 자동화 파이프라인을 완성.

---

## 6. 프로젝트 디렉터리 구조

```text
C:\grad_project
├── sample_log.csv        # 500행 시뮬레이션 에러 로그
├── generate_sample.py    # 로그 생성 스크립트
├── analyzer.py           # 분석, 엑셀/차트 생성 자동화 스크립트
├── requirements.txt      # 파이썬 의존성 목록
├── error_report.xlsx     # 4개 시트 구성 전문 엑셀 보고서
├── error_chart.png       # 300 DPI 4분할 시각화 대시보드
└── README.md             # 프로젝트 종합 설명서
```
