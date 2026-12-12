# PLC & Conveyor Error Log Analysis System

PLC랑 컨베이어 라인에서 나오는 에러 로그(CSV)를 파이썬으로 읽어서, 에러 유형별·시간대별·구간별 통계를 엑셀 파일(`error_report.xlsx`)과 4분할 그래프(`error_chart.png`)로 뽑아주는 분석 코드입니다.

---

## 1. 만든 이유

시운전이나 설비 보전 업무를 하다 보면 PLC 통신 에러, 센서 응답 지연, 모터 전압 강하, 비상 정지 같은 로그가 CSV로 수백~수천 줄씩 쌓입니다. 이걸 매번 엑셀로 열어서 필터 걸고 건수 세다 보면 어느 구간에서 문제가 집중되는지, 몇 시쯤 많이 터지는지 한눈에 보기 번거롭습니다.

실제 현장에서 흔히 나오는 에러 로그 양식대로 500줄짜리 샘플 데이터(`sample_log.csv`)를 만들고, 코드 한 번 실행하면 요약 엑셀 보고서랑 그래프가 바로 나오도록 구성했습니다.

---

## 2. 주요 기능

### 2.1 테스트 샘플 로그 생성 (`generate_sample.py` / `sample_log.csv`)
- **데이터 크기**: 총 500건 (헤더 포함 501줄)
- **컬럼 설명**:
  - `Timestamp`: 에러 발생 시간 (2026-12-08 ~ 2026-12-11 연속 데이터)
  - `Line_ID`: 생산 라인 구분 (`LINE_01`, `LINE_02`, `LINE_03`)
  - `Conveyor_Section`: 컨베이어 구간 (`SEC_01` ~ `SEC_08`)
  - `Error_Code`: 에러 코드 4종
    - `BusComFail`: 필드버스 통신 타임아웃
    - `MotVoltLow`: 모터 구동 전압 강하 (175-205V 저전압 구간 반영)
    - `SensorTimeout`: 물류 감지 센서 응답 지연
    - `EmergencyStop`: 비상 정지 스위치 동작
  - `Voltage_V`: 공급 전압 (정상: 215-225V, 전압 강하 시: 175-205V)
  - `Duration_Sec`: 에러 발생 후 복구까지 걸린 시간(초)
- **구간별 빈도 차이 반영**: 특정 구간(`SEC_03`, `SEC_05`)에서 에러가 더 자주 발생하도록 비율을 높게 잡았습니다.

### 2.2 로그 분석 및 리포트 생성 (`analyzer.py`)
- **에러 코드별 집계**: 발생 건수, 전체 대비 비율(%), 평균·최저 전압, 평균·누적 복구 시간 계산
- **시간대별 추이**: 1시간(`Date_Hour`) 단위로 끊어서 전체 및 에러 코드별 발생 건수 정리
- **구간별 집중도**: 컨베이어 구간별, 라인-구간 조합별 에러 발생 건수 순위 산출

### 2.3 엑셀 보고서 출력 (`error_report.xlsx`)
`openpyxl`을 써서 시트 4개짜리 엑셀 파일로 저장합니다.
- **`Executive_Summary`**: 전체 건수, 총 다운타임, 최다 발생 에러·구간 요약, 에러 코드별 통계표, 상위 집중 구간표
- **`Hourly_Trend`**: 1시간 단위 상세 에러 발생 건수 피벗 테이블
- **`Facility_Detail`**: 라인 및 컨베이어 구간별 교차 분석 통계
- **`Raw_Data`**: 원본 500건 로그 데이터 그대로 첨부
- **서식 처리**: 첫 행 헤더 색상 강조, 줄무늬(교차 행) 음영, 테두리 및 열 너비 자동 맞춤

### 2.4 4분할 요약 차트 출력 (`error_chart.png`)
`matplotlib`으로 핵심 결과 4가지를 한 장의 이미지로 저장합니다.
1. **에러 코드별 발생 빈도**: 막대 그래프 (건수·비율 함께 표시)
2. **시간대별 에러 발생 추이**: 시간대별 발생 건수 변화 추이선
3. **설비 구간별 에러 집중도**: 에러가 몰린 구간(`SEC_05`, `SEC_03`)을 강조한 가로 막대 그래프
4. **에러 특성 비교**: 에러 유형별 평균 복구 시간(초)과 평균 전압(V) 이중 축(TwinX) 막대 그래프

---

## 3. 실행 환경 및 방법

### 3.1 실행 환경
- **OS**: Windows (Linux, macOS에서도 동일하게 돌아갑니다)
- **Python**: 3.11 이상
- **필요한 라이브러리**:
  - `pandas >= 2.0.0`
  - `openpyxl >= 3.1.0`
  - `matplotlib >= 3.8.0`

### 3.2 라이브러리 설치
```bash
pip install -r requirements.txt
```

### 3.3 코드 실행
```bash
# 1. 500건 샘플 로그 생성 (sample_log.csv 새로 만들 때만 실행)
python generate_sample.py

# 2. 로그 분석 후 엑셀 리포트 및 차트 이미지 생성
python analyzer.py
```

---

## 4. 작업할 때 입력한 주요 프롬프트

Gemini CLI 에이전트에 작업을 시킬 때 사용한 핵심 프롬프트입니다.

### [프롬프트 1] 샘플 로그 생성 및 분석 코드 작성
> "현재 폴더에 실제 현장 PLC 및 컨베이어 통신 에러 로그 구조를 반영한 테스트용 샘플 파일(sample_log.csv)을 500줄 생성해 줘. 컬럼은 Timestamp, Line_ID, Conveyor_Section, Error_Code(BusComFail, MotVoltLow, SensorTimeout, EmergencyStop), Voltage_V, Duration_Sec으로 구성해 줘. 그다음 이 파일을 읽어서 에러 코드별 발생 횟수, 시간대별 추이, 가장 에러가 집중된 설비 구간을 요약해 엑셀 리포트(error_report.xlsx)와 시각화 그래프(error_chart.png)로 저장하는 파이썬 코드(analyzer.py)와 필요한 패키지 목록(requirements.txt)을 만들고 직접 실행까지 해 줘."

### [프롬프트 2] README 정리
> "지금까지 만든 프로젝트의 개요, 주요 기능, 실행 환경 및 구동 명령어, 그리고 이번 개발 과정에서 내가 입력한 핵심 프롬프트와 API 인증 및 할당량 초과 문제를 해결한 과정을 요약해서 현재 폴더 루트 경로에 README.md 파일로 작성해 줘."

---

## 5. 진행하면서 겪은 오류 및 해결 과정

1. **Google OAuth 로그인 오류**
   - 처음에 CLI를 켰을 때 기존 Google OAuth 로그인 지원이 종료되어 인증 에러가 났습니다. Google AI Studio에서 무료 API 키를 발급받아 Windows 환경 변수(`GEMINI_API_KEY`)에 넣고 터미널을 다시 열어서 해결했습니다.
2. **무료 모델 호출 한도(Rate Limit) 초과**
   - 한 번에 긴 프롬프트로 여러 파일을 동시에 만들라고 시켰더니 무료 티어 호출 제한에 걸려 중간에 멈췄습니다. 데이터 생성이랑 분석 코드 작성을 단계별로 끊어서 지시하고, 한도가 다 찼을 때는 다른 모델(`/model`)로 바꿔가며 마무리했습니다.
3. **엑셀 병합 셀(MergedCell) 열 너비 오류**
   - `openpyxl`로 요약 시트 열 너비를 자동으로 맞추는 코드에서 제목 줄 병합 셀 때문에 `AttributeError: 'MergedCell' object has no attribute 'column_letter'` 에러가 발생했습니다. `get_column_letter`를 쓰고 열 번호(인덱스) 기준으로 너비를 계산하도록 고쳐서 해결했습니다.

---

## 6. 폴더 안 파일 목록

```text
Error-log-analyzer/
├── analyzer.py           # 로그 분석, 엑셀 및 차트 생성 메인 코드
├── generate_sample.py    # 500건 샘플 로그 생성 코드
├── make_ppt.py           # 발표자료 초안 생성 코드
├── sample_log.csv        # 500줄 샘플 에러 로그 데이터
├── requirements.txt      # 설치할 파이썬 패키지 목록
├── error_report.xlsx     # 4개 시트로 구성된 분석 엑셀 파일
├── error_chart.png       # 4분할 요약 그래프 이미지
├── presentation.pptx     # 프로젝트 발표 자료 (6슬라이드)
└── README.md             # 프로젝트 설명서
```