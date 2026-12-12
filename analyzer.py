import os
import sys
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

# Matplotlib 한글 폰트 설정 (Windows 환경)
plt.rcParams['font.family'] = 'Malgun Gothic'
plt.rcParams['axes.unicode_minus'] = False

def load_and_preprocess(file_path="sample_log.csv"):
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"'{file_path}' 파일을 찾을 수 없습니다.")

    df = pd.read_csv(file_path)
    df['Timestamp'] = pd.to_datetime(df['Timestamp'])
    df['Date'] = df['Timestamp'].dt.date
    df['Hour'] = df['Timestamp'].dt.hour
    df['Date_Hour'] = df['Timestamp'].dt.floor('h')
    df['Facility_Section'] = df['Line_ID'] + " - " + df['Conveyor_Section']
    return df

def analyze_data(df):
    total_logs = len(df)
    
    # 1. 에러 코드별 발생 횟수 및 요약
    error_summary = df.groupby('Error_Code').agg(
        Count=('Error_Code', 'count'),
        Avg_Voltage_V=('Voltage_V', 'mean'),
        Min_Voltage_V=('Voltage_V', 'min'),
        Avg_Duration_Sec=('Duration_Sec', 'mean'),
        Total_Duration_Sec=('Duration_Sec', 'sum')
    ).reset_index()
    error_summary['Percentage(%)'] = (error_summary['Count'] / total_logs * 100).round(2)
    error_summary['Avg_Voltage_V'] = error_summary['Avg_Voltage_V'].round(1)
    error_summary['Avg_Duration_Sec'] = error_summary['Avg_Duration_Sec'].round(1)
    error_summary = error_summary.sort_values(by='Count', ascending=False)

    # 2. 시간대별 추이 (시간 단위 집계)
    hourly_trend = df.groupby('Date_Hour').agg(
        Total_Errors=('Error_Code', 'count'),
        BusComFail=('Error_Code', lambda x: (x == 'BusComFail').sum()),
        MotVoltLow=('Error_Code', lambda x: (x == 'MotVoltLow').sum()),
        SensorTimeout=('Error_Code', lambda x: (x == 'SensorTimeout').sum()),
        EmergencyStop=('Error_Code', lambda x: (x == 'EmergencyStop').sum()),
        Avg_Voltage=('Voltage_V', 'mean'),
        Total_Downtime_Sec=('Duration_Sec', 'sum')
    ).reset_index()
    hourly_trend['Avg_Voltage'] = hourly_trend['Avg_Voltage'].round(1)
    hourly_trend = hourly_trend.sort_values(by='Date_Hour')

    # 3. 설비 구간별 집중도 분석 (Conveyor_Section 기준)
    section_summary = df.groupby('Conveyor_Section').agg(
        Count=('Error_Code', 'count'),
        Top_Error_Code=('Error_Code', lambda x: x.mode()[0] if not x.empty else 'N/A'),
        Avg_Duration_Sec=('Duration_Sec', 'mean'),
        Total_Duration_Sec=('Duration_Sec', 'sum')
    ).reset_index()
    section_summary['Percentage(%)'] = (section_summary['Count'] / total_logs * 100).round(2)
    section_summary['Avg_Duration_Sec'] = section_summary['Avg_Duration_Sec'].round(1)
    section_summary = section_summary.sort_values(by='Count', ascending=False)

    # 4. 라인 + 구간 상세 조합별 집중도 분석
    facility_summary = df.groupby(['Line_ID', 'Conveyor_Section', 'Facility_Section']).agg(
        Count=('Error_Code', 'count'),
        Top_Error=('Error_Code', lambda x: x.mode()[0] if not x.empty else 'N/A'),
        Total_Duration_Sec=('Duration_Sec', 'sum')
    ).reset_index().sort_values(by='Count', ascending=False)
    facility_summary['Percentage(%)'] = (facility_summary['Count'] / total_logs * 100).round(2)

    top_section = section_summary.iloc[0]
    top_facility = facility_summary.iloc[0]

    kpis = {
        'total_logs': total_logs,
        'total_downtime_sec': df['Duration_Sec'].sum(),
        'top_error_code': error_summary.iloc[0]['Error_Code'],
        'top_error_count': error_summary.iloc[0]['Count'],
        'top_section': top_section['Conveyor_Section'],
        'top_section_count': top_section['Count'],
        'top_section_pct': top_section['Percentage(%)'],
        'top_facility': top_facility['Facility_Section'],
        'top_facility_count': top_facility['Count']
    }

    return {
        'kpis': kpis,
        'error_summary': error_summary,
        'hourly_trend': hourly_trend,
        'section_summary': section_summary,
        'facility_summary': facility_summary
    }

def generate_excel_report(df, analysis_results, output_path="error_report.xlsx"):
    wb = Workbook()
    # 기본 생성 시트 제거
    default_sheet = wb.active
    wb.remove(default_sheet)

    header_font = Font(name="맑은 고딕", size=11, bold=True, color="FFFFFF")
    title_font = Font(name="맑은 고딕", size=14, bold=True, color="1F497D")
    kpi_title_font = Font(name="맑은 고딕", size=10, bold=True, color="595959")
    kpi_value_font = Font(name="맑은 고딕", size=14, bold=True, color="002060")
    data_font = Font(name="맑은 고딕", size=10)

    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    sub_header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    kpi_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    zebra_fill = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")

    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    align_center = Alignment(horizontal="center", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    def apply_table_style(ws, start_row, df_data, fill_color=header_fill):
        headers = list(df_data.columns)
        for col_idx, header in enumerate(headers, start=1):
            cell = ws.cell(row=start_row, column=col_idx, value=header)
            cell.font = header_font
            cell.fill = fill_color
            cell.alignment = align_center
            cell.border = thin_border
        
        current_row = start_row + 1
        for _, row in df_data.iterrows():
            for col_idx, val in enumerate(row, start=1):
                cell = ws.cell(row=current_row, column=col_idx, value=val)
                cell.font = data_font
                cell.border = thin_border
                if current_row % 2 == 0:
                    cell.fill = zebra_fill
                if isinstance(val, (int, float)):
                    cell.alignment = align_right
                else:
                    cell.alignment = align_center
            current_row += 1
        return current_row

    # ==========================
    # Sheet 1: Executive_Summary
    # ==========================
    ws_summary = wb.create_sheet(title="Executive_Summary")
    ws_summary.views.sheetView[0].showGridLines = True

    # Title
    ws_summary.merge_cells("A1:G1")
    title_cell = ws_summary["A1"]
    title_cell.value = "PLC 및 컨베이어 시스템 에러 로그 종합 분석 리포트"
    title_cell.font = title_font
    title_cell.alignment = align_left

    kpis = analysis_results['kpis']
    kpi_boxes = [
        ("총 발생 에러 건수", f"{kpis['total_logs']:,} 건"),
        ("총 다운타임(누적)", f"{kpis['total_downtime_sec']:,} 초 ({round(kpis['total_downtime_sec']/60, 1)} 분)"),
        ("최다 발생 에러 코드", f"{kpis['top_error_code']} ({kpis['top_error_count']} 건)"),
        ("최대 집중 설비 구간", f"{kpis['top_section']} ({kpis['top_section_pct']}% 비중)"),
        ("최대 위험 설비 (Line+구간)", f"{kpis['top_facility']} ({kpis['top_facility_count']} 건)")
    ]

    for i, (title, val) in enumerate(kpi_boxes, start=1):
        ws_summary.cell(row=3, column=i, value=title).font = kpi_title_font
        ws_summary.cell(row=3, column=i).fill = kpi_fill
        ws_summary.cell(row=3, column=i).alignment = align_center
        ws_summary.cell(row=3, column=i).border = thin_border

        val_cell = ws_summary.cell(row=4, column=i, value=val)
        val_cell.font = kpi_value_font
        val_cell.fill = kpi_fill
        val_cell.alignment = align_center
        val_cell.border = thin_border

    # Section 1: 에러 코드별 요약
    ws_summary.cell(row=6, column=1, value="1. 에러 코드별 발생 현황 및 특성").font = Font(name="맑은 고딕", size=12, bold=True)
    next_row = apply_table_style(ws_summary, 7, analysis_results['error_summary'], header_fill)

    # Section 2: 설비 구간별 집중도 요약
    ws_summary.cell(row=next_row + 1, column=1, value="2. 컨베이어 구간별 에러 집중도 분석").font = Font(name="맑은 고딕", size=12, bold=True)
    apply_table_style(ws_summary, next_row + 2, analysis_results['section_summary'], sub_header_fill)

    # ==========================
    # Sheet 2: Hourly_Trend
    # ==========================
    ws_hourly = wb.create_sheet(title="Hourly_Trend")
    ws_hourly.views.sheetView[0].showGridLines = True
    ws_hourly.cell(row=1, column=1, value="시간대별(1시간 단위) 에러 발생 추이 및 주요 지표").font = Font(name="맑은 고딕", size=12, bold=True)
    
    hourly_df = analysis_results['hourly_trend'].copy()
    hourly_df['Date_Hour'] = hourly_df['Date_Hour'].dt.strftime('%Y-%m-%d %H:%M')
    apply_table_style(ws_hourly, 3, hourly_df, header_fill)

    # ==========================
    # Sheet 3: Facility_Detail
    # ==========================
    ws_fac = wb.create_sheet(title="Facility_Detail")
    ws_fac.views.sheetView[0].showGridLines = True
    ws_fac.cell(row=1, column=1, value="라인 및 컨베이어 상세 설비 구간별 에러 통계").font = Font(name="맑은 고딕", size=12, bold=True)
    apply_table_style(ws_fac, 3, analysis_results['facility_summary'], sub_header_fill)

    # ==========================
    # Sheet 4: Raw_Data
    # ==========================
    ws_raw = wb.create_sheet(title="Raw_Data")
    ws_raw.views.sheetView[0].showGridLines = True
    raw_export = df[['Timestamp', 'Line_ID', 'Conveyor_Section', 'Error_Code', 'Voltage_V', 'Duration_Sec']].copy()
    raw_export['Timestamp'] = raw_export['Timestamp'].dt.strftime('%Y-%m-%d %H:%M:%S')
    apply_table_style(ws_raw, 1, raw_export, header_fill)

    # 모든 시트 컬럼 너비 자동 조정
    for ws in wb.worksheets:
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for row_idx in range(1, min(ws.max_row + 1, 100)):  # 안전 및 성능을 위해 최대 100행 검사
                cell = ws.cell(row=row_idx, column=col_idx)
                if cell.value is not None:
                    val = str(cell.value)
                    # 제목 행(A1) 등 병합된 매우 긴 텍스트는 열 너비 왜곡 방지를 위해 제외
                    if row_idx == 1 and ws.title == "Executive_Summary":
                        continue
                    char_len = sum(2 if ord(c) > 128 else 1 for c in val)
                    if char_len > max_len:
                        max_len = char_len
            ws.column_dimensions[col_letter].width = max(min(max_len + 4, 40), 12)

    wb.save(output_path)
    print(f"[엑셀 저장 완료] {output_path}")

def generate_visualization_chart(df, analysis_results, output_path="error_chart.png"):
    fig, axes = plt.subplots(2, 2, figsize=(16, 12))
    plt.subplots_adjust(hspace=0.35, wspace=0.25)

    colors = {
        'BusComFail': '#3498db',
        'SensorTimeout': '#f39c12',
        'MotVoltLow': '#e74c3c',
        'EmergencyStop': '#8e44ad'
    }

    # 1. 에러 코드별 발생 횟수 (막대 차트)
    ax1 = axes[0, 0]
    err_sum = analysis_results['error_summary']
    palette = [colors.get(c, '#2c3e50') for c in err_sum['Error_Code']]
    bars1 = ax1.bar(err_sum['Error_Code'], err_sum['Count'], color=palette, edgecolor='black', alpha=0.85)
    ax1.set_title("1. 에러 코드별 발생 빈도 (Error Code Distribution)", fontsize=13, fontweight='bold', pad=10)
    ax1.set_xlabel("에러 코드 (Error Code)", fontsize=10)
    ax1.set_ylabel("발생 횟수 (건)", fontsize=10)
    ax1.grid(axis='y', linestyle='--', alpha=0.6)
    
    for bar in bars1:
        yval = bar.get_height()
        pct = yval / len(df) * 100
        ax1.text(bar.get_x() + bar.get_width()/2.0, yval + 3, f"{yval}건\n({pct:.1f}%)", ha='center', va='bottom', fontsize=9, fontweight='bold')
    ax1.set_ylim(0, max(err_sum['Count']) * 1.18)

    # 2. 시간대별 에러 발생 추이 (시계열 라인 차트)
    ax2 = axes[0, 1]
    hourly = analysis_results['hourly_trend']
    ax2.plot(hourly['Date_Hour'], hourly['Total_Errors'], color='#2c3e50', marker='o', linewidth=2, label='전체 에러 발생 건수')
    ax2.fill_between(hourly['Date_Hour'], hourly['Total_Errors'], color='#34495e', alpha=0.15)
    
    # 주요 에러 라인
    ax2.plot(hourly['Date_Hour'], hourly['BusComFail'], color='#3498db', linestyle='--', alpha=0.8, label='BusComFail')
    ax2.plot(hourly['Date_Hour'], hourly['MotVoltLow'], color='#e74c3c', linestyle=':', alpha=0.8, label='MotVoltLow')
    
    ax2.set_title("2. 시간대별 에러 발생 추이 (Hourly Error Trend)", fontsize=13, fontweight='bold', pad=10)
    ax2.set_xlabel("발생 시간대", fontsize=10)
    ax2.set_ylabel("발생 횟수 (건/시간)", fontsize=10)
    ax2.xaxis.set_major_formatter(mdates.DateFormatter('%m-%d %H시'))
    plt.setp(ax2.xaxis.get_majorticklabels(), rotation=30, ha='right')
    ax2.grid(True, linestyle='--', alpha=0.6)
    ax2.legend(loc='upper right', fontsize=9)

    # 3. 컨베이어 섹션별 에러 발생 빈도 (수평 막대 차트 - 집중도 순)
    ax3 = axes[1, 0]
    sec_sum = analysis_results['section_summary'].sort_values(by='Count', ascending=True)
    # 상위 2개 강조 색상
    highlight_colors = ['#e74c3c' if c in sec_sum['Count'].nlargest(2).values else '#3498db' for c in sec_sum['Count']]
    bars3 = ax3.barh(sec_sum['Conveyor_Section'], sec_sum['Count'], color=highlight_colors, edgecolor='black', alpha=0.85)
    ax3.set_title("3. 설비 구간(Conveyor Section)별 에러 집중도", fontsize=13, fontweight='bold', pad=10)
    ax3.set_xlabel("누적 에러 발생 횟수 (건)", fontsize=10)
    ax3.set_ylabel("컨베이어 구간", fontsize=10)
    ax3.grid(axis='x', linestyle='--', alpha=0.6)
    
    for bar in bars3:
        xval = bar.get_width()
        pct = xval / len(df) * 100
        ax3.text(xval + 2, bar.get_y() + bar.get_height()/2.0, f"{xval}건 ({pct:.1f}%)", ha='left', va='center', fontsize=9, fontweight='bold')
    ax3.set_xlim(0, max(sec_sum['Count']) * 1.2)

    # 4. 에러 코드별 평균 복구 지속시간 및 전압 특성
    ax4 = axes[1, 1]
    err_chars = analysis_results['error_summary']
    x_indices = range(len(err_chars))
    width = 0.35
    
    # 지속 시간 바
    bars4_dur = ax4.bar([i - width/2 for i in x_indices], err_chars['Avg_Duration_Sec'], width=width, color='#9b59b6', label='평균 지속시간(초)', alpha=0.85)
    ax4.set_ylabel("평균 지속 시간 (초)", fontsize=10, color='#8e44ad')
    ax4.tick_params(axis='y', labelcolor='#8e44ad')
    ax4.set_xticks(list(x_indices))
    ax4.set_xticklabels(err_chars['Error_Code'])
    ax4.set_title("4. 에러 코드별 평균 지속시간 vs 평균 전압", fontsize=13, fontweight='bold', pad=10)
    ax4.set_xlabel("에러 코드", fontsize=10)

    # 전압 보조 축
    ax4_twin = ax4.twinx()
    bars4_volt = ax4_twin.bar([i + width/2 for i in x_indices], err_chars['Avg_Voltage_V'], width=width, color='#f1c40f', label='평균 전압(V)', alpha=0.85)
    ax4_twin.set_ylabel("평균 전압 (V)", fontsize=10, color='#d35400')
    ax4_twin.tick_params(axis='y', labelcolor='#d35400')
    ax4_twin.set_ylim(150, 240)

    for b in bars4_dur:
        ax4.text(b.get_x() + b.get_width()/2, b.get_height() + 2, f"{b.get_height():.1f}s", ha='center', va='bottom', fontsize=8, fontweight='bold')
    for b in bars4_volt:
        ax4_twin.text(b.get_x() + b.get_width()/2, b.get_height() + 2, f"{b.get_height():.1f}V", ha='center', va='bottom', fontsize=8, fontweight='bold')

    # 범례 합치기
    handles1, labels1 = ax4.get_legend_handles_labels()
    handles2, labels2 = ax4_twin.get_legend_handles_labels()
    ax4.legend(handles1 + handles2, labels1 + labels2, loc='upper right', fontsize=9)
    ax4.grid(axis='y', linestyle='--', alpha=0.4)

    plt.suptitle("PLC 및 컨베이어 통신/동작 이상 로그 분석 대시보드", fontsize=16, fontweight='bold', y=0.98)
    plt.savefig(output_path, dpi=300, bbox_inches='tight')
    plt.close()
    print(f"[시각화 차트 저장 완료] {output_path}")

def print_summary_to_console(analysis_results):
    kpis = analysis_results['kpis']
    print("\n" + "=" * 60)
    print(" [PLC & 컨베이어 에러 로그 분석 요약 리포트]")
    print("=" * 60)
    print(f"- 총 분석 로그 건수       : {kpis['total_logs']} 건")
    print(f"- 총 설비 다운타임        : {kpis['total_downtime_sec']} 초 ({round(kpis['total_downtime_sec']/60, 1)} 분)")
    print(f"- 최다 빈도 에러 코드     : {kpis['top_error_code']} ({kpis['top_error_count']} 건)")
    print(f"- 최다 에러 집중 구간     : {kpis['top_section']} ({kpis['top_section_count']} 건, 전체의 {kpis['top_section_pct']}%)")
    print(f"- 최다 에러 집중 라인설비 : {kpis['top_facility']} ({kpis['top_facility_count']} 건)")
    print("-" * 60)
    print("\n[1] 에러 코드별 통계:")
    print(analysis_results['error_summary'].to_string(index=False))
    print("\n[2] 상위 3개 에러 집중 컨베이어 구간:")
    print(analysis_results['section_summary'].head(3).to_string(index=False))
    print("=" * 60 + "\n")

def main():
    log_file = "sample_log.csv"
    excel_file = "error_report.xlsx"
    chart_file = "error_chart.png"

    print(f"'{log_file}' 데이터 로드 및 분석 중...")
    df = load_and_preprocess(log_file)
    analysis_results = analyze_data(df)
    
    print_summary_to_console(analysis_results)
    
    print("엑셀 리포트(error_report.xlsx) 생성 중...")
    generate_excel_report(df, analysis_results, excel_file)
    
    print("시각화 차트(error_chart.png) 렌더링 중...")
    generate_visualization_chart(df, analysis_results, chart_file)
    
    print("모든 작업이 성공적으로 완료되었습니다.")

if __name__ == "__main__":
    main()
