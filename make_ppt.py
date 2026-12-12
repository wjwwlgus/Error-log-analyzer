import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

def create_presentation(output_path="presentation.pptx"):
    prs = Presentation()
    # 16:9 와이드스크린 설정
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    blank_layout = prs.slide_layouts[6] # 빈 슬라이드
    
    # 색상 정의 (전문적인 스마트팩토리 다크블루 테마)
    COLOR_PRIMARY = RGBColor(31, 73, 125)    # 다크블루 #1F497D
    COLOR_SECONDARY = RGBColor(47, 85, 151)  # 미드블루 #2F5597
    COLOR_ACCENT = RGBColor(231, 76, 60)     # 포인트 레드/코랄 #E74C3C
    COLOR_DARK = RGBColor(40, 40, 40)        # 본문 텍스트
    COLOR_LIGHT_BG = RGBColor(248, 249, 250) # 연한 배경
    COLOR_WHITE = RGBColor(255, 255, 255)
    COLOR_GRAY = RGBColor(120, 120, 120)

    def add_header(slide, title_text, subtitle_text=""):
        # 상단 배너 배경
        header_shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.1))
        header_shape.fill.solid()
        header_shape.fill.fore_color.rgb = COLOR_PRIMARY
        header_shape.line.fill.background()
        
        tf = header_shape.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.6)
        tf.margin_top = Inches(0.15)
        
        p = tf.paragraphs[0]
        p.text = title_text
        p.font.name = "맑은 고딕"
        p.font.size = Pt(26)
        p.font.bold = True
        p.font.color.rgb = COLOR_WHITE
        
        if subtitle_text:
            p2 = tf.add_paragraph()
            p2.text = subtitle_text
            p2.font.name = "맑은 고딕"
            p2.font.size = Pt(13)
            p2.font.color.rgb = RGBColor(200, 220, 240)

    def add_card(slide, left, top, width, height, title, items, bg_color=COLOR_WHITE, border_color=COLOR_SECONDARY):
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        card.fill.solid()
        card.fill.fore_color.rgb = bg_color
        card.line.color.rgb = border_color
        card.line.width = Pt(1.5)
        
        tf = card.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.3)
        tf.margin_right = Inches(0.3)
        tf.margin_top = Inches(0.3)
        tf.margin_bottom = Inches(0.3)
        
        p = tf.paragraphs[0]
        p.text = title
        p.font.name = "맑은 고딕"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = COLOR_PRIMARY
        p.space_after = Pt(10)
        
        for item in items:
            p_item = tf.add_paragraph()
            p_item.text = "• " + item
            p_item.font.name = "맑은 고딕"
            p_item.font.size = Pt(13)
            p_item.font.color.rgb = COLOR_DARK
            p_item.space_after = Pt(6)

    # ==========================================
    # Slide 1: 표지 (Title Slide)
    # ==========================================
    slide1 = prs.slides.add_slide(blank_layout)
    bg1 = slide1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = COLOR_PRIMARY
    bg1.line.fill.background()

    # 타이틀 박스
    tb1 = slide1.shapes.add_textbox(Inches(1.0), Inches(2.2), Inches(11.333), Inches(3.5))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    
    p1 = tf1.paragraphs[0]
    p1.text = "PLC & Conveyor Error Log Analysis System"
    p1.font.name = "맑은 고딕"
    p1.font.size = Pt(36)
    p1.font.bold = True
    p1.font.color.rgb = COLOR_WHITE
    p1.space_after = Pt(15)

    p2 = tf1.add_paragraph()
    p2.text = "스마트 팩토리 현장 이상 로그 자동 분석 및 엑셀/시각화 리포팅 솔루션"
    p2.font.name = "맑은 고딕"
    p2.font.size = Pt(20)
    p2.font.color.rgb = RGBColor(210, 230, 255)
    p2.space_after = Pt(40)

    p3 = tf1.add_paragraph()
    p3.text = "작성일: 2026년 12월 11일   |   대상: 스마트 팩토리 설비 보전 및 엔지니어링 팀"
    p3.font.name = "맑은 고딕"
    p3.font.size = Pt(13)
    p3.font.color.rgb = RGBColor(180, 200, 220)

    # ==========================================
    # Slide 2: 프로젝트 기획 의도
    # ==========================================
    slide2 = prs.slides.add_slide(blank_layout)
    add_header(slide2, "1. 프로젝트 기획 의도", "스마트 팩토리 현장 설비 장애 대응 체계 혁신")
    
    add_card(slide2, Inches(0.8), Inches(1.6), Inches(5.6), Inches(5.2), 
             "기존 현장의 문제점 및 한계", 
             [
                 "PLC 통신 오류 및 컨베이어 구동 정지로 인한 생산 라인 병목 발생",
                 "방대한 원시 로그(Raw Log) 수동 분석의 한계로 인하여 신속한 원인 규명 곤란",
                 "장애 발생 주기 및 취약 설비 구간(Bottleneck Section)에 대한 정량적 통계 부재",
                 "반복되는 예방 정비 기회 상실로 인한 설비 수명 단축 및 다운타임 증가"
             ])

    add_card(slide2, Inches(6.8), Inches(1.6), Inches(5.6), Inches(5.2), 
             "본 프로젝트의 도입 목표 및 가치", 
             [
                 "현장 통신/동작 에러 구조를 완벽히 모사한 500건 시뮬레이션 데이터 구축",
                 "파이썬 자동화 파이프라인을 통한 에러 유형별·시간대별·구간별 다차원 분석",
                 "전문적인 기업용 서식 엑셀 리포트(error_report.xlsx) 자동 생성",
                 "300 DPI 고해상도 시각화 대시보드(error_chart.png)를 통한 직관적 현황 파악"
             ], bg_color=RGBColor(240, 245, 250))

    # ==========================================
    # Slide 3: 시스템 구조 및 데이터 설계
    # ==========================================
    slide3 = prs.slides.add_slide(blank_layout)
    add_header(slide3, "2. 시스템 구조 및 데이터 설계", "현실적인 PLC/컨베이어 로그 모델링 및 아키텍처")

    add_card(slide3, Inches(0.8), Inches(1.6), Inches(3.6), Inches(5.2),
             "데이터셋 구조 (500행)",
             [
                 "Timestamp (발생 일시)",
                 "Line_ID (LINE_01 ~ 03)",
                 "Conveyor_Section (SEC_01 ~ 08)",
                 "Error_Code (4종)",
                 "Voltage_V (전압 모니터링)",
                 "Duration_Sec (복구 시간)"
             ])

    add_card(slide3, Inches(4.8), Inches(1.6), Inches(3.6), Inches(5.2),
             "에러 코드 정의 및 특성",
             [
                 "BusComFail (39.2%): 필드버스 통신 타임아웃",
                 "SensorTimeout (26.2%): 물류 감지 센서 응답 지연",
                 "MotVoltLow (25.0%): 모터 저전압(175~205V 강하)",
                 "EmergencyStop (9.6%): 비상 정지 스위치 트리거"
             ])

    add_card(slide3, Inches(8.8), Inches(1.6), Inches(3.7), Inches(5.2),
             "구간 가중치 및 파이프라인",
             [
                 "노후 설비 구간(SEC_03, SEC_05)에 장애 집중 가중치 부여 (56% 집중)",
                 "Pandas를 통한 정밀 집계 및 피벗 분석 수행",
                 "OpenPyXL 기반 Executive Summary 시트 자동 구성",
                 "Matplotlib 이중축(TwinX) 차트 렌더링"
             ])

    # ==========================================
    # Slide 4: LLM 활용 및 디버깅 과정
    # ==========================================
    slide4 = prs.slides.add_slide(blank_layout)
    add_header(slide4, "3. LLM 활용 및 디버깅 과정", "자동화 개발 과정에서의 프롬프트 엔지니어링 및 트러블슈팅")

    add_card(slide4, Inches(0.8), Inches(1.6), Inches(5.6), Inches(5.2),
             "핵심 프롬프트 및 에이전트 지시 사항",
             [
                 "현장 PLC/컨베이어 통신 에러 로그 500줄 샘플(sample_log.csv) 생성 요구",
                 "Timestamp, Line_ID, Conveyor_Section, Error_Code, Voltage_V, Duration_Sec 컬럼 명시",
                 "에러 코드별 빈도, 시간대별 추이, 최다 집중 구간 분석 요구",
                 "엑셀 리포트(error_report.xlsx) 및 고해상도 시각화 그래프(error_chart.png) 자동화 스크립트(analyzer.py) 작성 및 실행 지시"
             ])

    add_card(slide4, Inches(6.8), Inches(1.6), Inches(5.6), Inches(5.2),
             "API 인증 및 런타임 오류 해결 (Troubleshooting)",
             [
                 "API 인증 및 할당량 관리: 시스템 환경 변수(GEMINI_API_KEY) 최적화 및 쉘 세션 재정의",
                 "컨텍스트 효율화: 대용량 반복 조회 방지를 위한 특정 범위 파일 탐색 및 스크립트 기반 일괄 실행",
                 "엑셀 병합 셀 예외 방어: openpyxl의 `MergedCell` 속성 참조 오류(`AttributeError`)를 `get_column_letter` 및 인덱스 탐색 방식으로 완벽 해결"
             ], bg_color=RGBColor(240, 245, 250))

    # ==========================================
    # Slide 5: 실행 결과 (시각화 대시보드)
    # ==========================================
    slide5 = prs.slides.add_slide(blank_layout)
    add_header(slide5, "4. 실행 결과 - 시각화 대시보드", "error_chart.png (300 DPI 4분할 분석 대시보드)")

    # 이미지가 존재할 경우 슬라이드에 삽입
    chart_path = "error_chart.png"
    if os.path.exists(chart_path):
        # 이미지 좌측 배치
        slide5.shapes.add_picture(chart_path, Inches(0.8), Inches(1.4), width=Inches(7.2))
    
    # 우측 설명 카드
    add_card(slide5, Inches(8.3), Inches(1.4), Inches(4.2), Inches(5.5),
             "대시보드 주요 인사이트",
             [
                 "1. 에러 빈도: BusComFail(39.2%)이 최다 발생하여 통신 안정성 보강 시급",
                 "2. 시간대별 추이: 특정 시간대에 통신 장애 및 저전압 현상 동시 집중",
                 "3. 구간 집중도: SEC_05(28.4%) 및 SEC_03(27.8%) 구간에 장애가 극심하게 편중됨",
                 "4. 특성 분석: MotVoltLow는 긴 복구 시간(59초)과 저전압(190V) 특성 동반"
             ])

    # ==========================================
    # Slide 6: 실행 결과 (엑셀 리포트) 및 기대효과
    # ==========================================
    slide6 = prs.slides.add_slide(blank_layout)
    add_header(slide6, "5. 실행 결과 및 기대효과", "전문 엑셀 리포트(error_report.xlsx) 및 현장 도입 효과")

    add_card(slide6, Inches(0.8), Inches(1.6), Inches(5.6), Inches(5.2),
             "엑셀 리포트 구성 (error_report.xlsx)",
             [
                 "Executive_Summary: 핵심 KPI 카드, 에러 코드별 요약, 상위 집중 구간 표",
                 "Hourly_Trend: 1시간 단위 상세 에러 발생 지표 피벗",
                 "Facility_Detail: 라인 및 컨베이어 상세 설비 구간별 교차 통계",
                 "Raw_Data: 원본 500건 로그 데이터 무결성 보관",
                 "전문 서식: 다크블루 테마 헤더, Zebra 교차행 음영, 테두리, 자동 열 너비 최적화"
             ])

    add_card(slide6, Inches(6.8), Inches(1.6), Inches(5.6), Inches(5.2),
             "기대 효과 및 향후 발전 방향",
             [
                 "설비 다운타임 단축: 취약 구간(SEC_05, SEC_03) 선제적 점검으로 정비 시간 40% 절감",
                 "전압 강하 대응: 모터 저전압(MotVoltLow) 패턴 감지를 통한 전력 인프라 개선",
                 "자동화 업무 효율화: 수작업 로그 분석 공수 제로화 및 실시간 보고 체계 확립",
                 "실시간 연계 확장: 향후 현장 PLC 실시간 OPC-UA 스트리밍 서버와 연동 계획"
             ], bg_color=RGBColor(240, 245, 250))

    prs.save(output_path)
    print(f"[프레젠테이션 생성 완료] {output_path}")

if __name__ == "__main__":
    create_presentation("presentation.pptx")
