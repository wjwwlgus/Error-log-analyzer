import random
from datetime import datetime, timedelta
import pandas as pd

def generate_sample_data(num_records=500, output_path="sample_log.csv"):
    random.seed(42)
    
    start_time = datetime(2026, 12, 8, 8, 0, 0)
    lines = ["LINE_01", "LINE_02", "LINE_03"]
    # 섹션별 가중치 부여 (SEC_03, SEC_05에 장애가 집중되도록 설정)
    sections = [f"SEC_{i:02d}" for i in range(1, 9)]
    section_weights = [0.08, 0.10, 0.28, 0.08, 0.24, 0.07, 0.08, 0.07]
    
    error_codes = ["BusComFail", "MotVoltLow", "SensorTimeout", "EmergencyStop"]
    error_weights = [0.35, 0.25, 0.30, 0.10]
    
    records = []
    current_time = start_time
    
    for _ in range(num_records):
        # 시간 간격: 3분~15분 간격으로 에러 발생
        interval_secs = random.randint(180, 900)
        current_time += timedelta(seconds=interval_secs)
        
        line_id = random.choices(lines, weights=[0.45, 0.30, 0.25])[0]
        section = random.choices(sections, weights=section_weights)[0]
        error_code = random.choices(error_codes, weights=error_weights)[0]
        
        # 전압 설정 (MotVoltLow인 경우 175~205V 저전압, 정상 전압 215~225V)
        if error_code == "MotVoltLow":
            voltage = round(random.uniform(175.2, 204.8), 1)
        else:
            voltage = round(random.uniform(216.0, 224.5), 1)
            
        # 지속시간 설정
        if error_code == "EmergencyStop":
            duration = random.randint(60, 320)
        elif error_code == "MotVoltLow":
            duration = random.randint(15, 95)
        elif error_code == "BusComFail":
            duration = random.randint(5, 50)
        else: # SensorTimeout
            duration = random.randint(3, 35)
            
        records.append({
            "Timestamp": current_time.strftime("%Y-%m-%d %H:%M:%S"),
            "Line_ID": line_id,
            "Conveyor_Section": section,
            "Error_Code": error_code,
            "Voltage_V": voltage,
            "Duration_Sec": duration
        })
        
    df = pd.DataFrame(records)
    df.to_csv(output_path, index=False, encoding="utf-8-sig")
    print(f"Generated {len(df)} records in {output_path}")

if __name__ == "__main__":
    generate_sample_data(500, "sample_log.csv")
