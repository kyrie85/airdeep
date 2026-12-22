"""
샘플 센서 CSV 데이터 생성기 (전체 70개 금산공장 표준 마스터 구역 완벽 지원)
"""

import csv
import random
from datetime import datetime, timedelta
from factory_master import FACTORY_ZONES_MASTER

def generate_sample_csv(filename="sample_heatindex_data.csv", days=3):
    start_date = datetime(2026, 12, 1, 0, 0, 0)
    
    # 마스터 구역 목록 + 옥외 센서
    nicknames = ["50_금산공장 옥외 온도"] + [z["nickname"] for z in FACTORY_ZONES_MASTER if z["nickname"]]
    
    device_map = {name: f"9030{i:04X}DB" for i, name in enumerate(nicknames, start=100)}
    
    total_minutes = days * 24 * 60
    interval = 10  # 10분 간격
    
    rows = []
    
    print(f"Generating full sample data for {len(nicknames)} zones across {days} days...")
    
    for step in range(0, total_minutes, interval):
        current_time = start_date + timedelta(minutes=step)
        hour = current_time.hour
        
        if random.random() < 0.3:
            time_str = current_time.strftime("%Y-%m-%d %H:%M")
        else:
            time_str = current_time.strftime("%Y-%m-%d %H:%M:%S")
            
        diurnal_factor = -1.0 * ((hour - 14) ** 2) / 36.0 + 1.0  # -1.2 ~ +1.0
        
        for name in nicknames:
            dev_id = device_map[name]
            is_outdoor = "옥외" in name
            is_cure = "가류" in name or "보일러" in name
            
            if is_outdoor:
                base_temp = 22.0 + diurnal_factor * 8.0 + random.uniform(-1.0, 1.0)
                base_hum = max(20.0, min(85.0, 60.0 - diurnal_factor * 20.0 + random.uniform(-3.0, 3.0)))
                heat_index = round(base_temp + (base_hum - 50.0) * 0.12, 1)
            elif is_cure:
                base_temp = 32.0 + diurnal_factor * 4.0 + random.uniform(0.5, 3.5)
                base_hum = max(30.0, min(80.0, 55.0 + random.uniform(-5.0, 5.0)))
                heat_index = round(base_temp + (base_hum - 40.0) * 0.15, 1)
            else:
                base_temp = 26.0 + diurnal_factor * 3.0 + random.uniform(-1.0, 2.0)
                base_hum = max(30.0, min(70.0, 48.0 + random.uniform(-4.0, 4.0)))
                heat_index = round(base_temp + (base_hum - 45.0) * 0.1, 1)
                
            temp = round(base_temp, 1)
            hum = round(base_hum, 1)
            
            rows.append([dev_id, name, temp, hum, heat_index, time_str])

    with open(filename, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["DeviceId", "Nickname", "Temperature", "Humidity", "HeatIndex", "ActTime"])
        writer.writerows(rows)
        
    print(f"Sample data created: {filename} ({len(rows)} rows, {len(nicknames)} zones)")
    return filename

if __name__ == "__main__":
    generate_sample_csv()
