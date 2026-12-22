"""
일일 체감온도 엑셀 리포트 생성 엔진 (report_engine.py)
기존 엑셀 원본 양식(2026년 체감온도 DATA_0708-OCL2301034(2).xlsx)의 
E열(공장), F열(부서), G열(공정), J열(세부위치), 열병합, 순서 및 수식/데이터 구조 완벽 반영
"""

import io
import re
from datetime import datetime
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule

from factory_master import FACTORY_ZONES_MASTER, get_merge_ranges

# 체감온도 5단계 색상 및 스타일 정의
COLOR_CONFIG = {
    "정상": {"fill": "E2F0D9", "font": "000000", "min": 0, "max": 31.0, "label": "정상 (31°C 미만)"},
    "관심": {"fill": "FFE699", "font": "000000", "min": 31.0, "max": 33.0, "label": "관심 (31°C ~ 33°C)"},
    "주의": {"fill": "F4B183", "font": "000000", "min": 33.0, "max": 35.0, "label": "주의 (33°C ~ 35°C)"},
    "경고": {"fill": "FF0000", "font": "FFFFFF", "min": 35.0, "max": 38.0, "label": "경고 (35°C ~ 38°C)"},
    "위험": {"fill": "C00000", "font": "FFFFFF", "min": 38.0, "max": 999.0, "label": "위험 (38°C 이상)"},
}

def get_stage(temp):
    if temp is None or pd.isna(temp):
        return ""
    temp = float(temp)
    if temp >= 38.0:
        return "위험"
    elif temp >= 35.0:
        return "경고"
    elif temp >= 33.0:
        return "주의"
    elif temp >= 31.0:
        return "관심"
    else:
        return "정상"

def parse_csv_data(file_or_content):
    """
    CSV 파일 경로, 바이트, 또는 문자열을 읽어 판다스 데이터프레임으로 파싱
    ActTime에서 측정일(Date), 측정시(Hour), TimeStr을 추출
    """
    encodings = ["utf-8-sig", "utf-8", "cp949", "euc-kr"]
    df = None
    
    if isinstance(file_or_content, str) and "\n" in file_or_content:
        for enc in encodings:
            try:
                df = pd.read_csv(io.StringIO(file_or_content))
                break
            except Exception:
                continue
    elif isinstance(file_or_content, bytes):
        for enc in encodings:
            try:
                df = pd.read_csv(io.BytesIO(file_or_content), encoding=enc)
                break
            except Exception:
                continue
    else:
        for enc in encodings:
            try:
                df = pd.read_csv(file_or_content, encoding=enc)
                break
            except Exception:
                continue
                
    if df is None:
        raise ValueError("CSV 파일을 읽을 수 없습니다. 인코딩 형식을 확인해주세요.")
        
    df.columns = [c.strip() for c in df.columns]
    
    required_cols = ["DeviceId", "Nickname", "Temperature", "Humidity", "HeatIndex", "ActTime"]
    for col in required_cols:
        if col not in df.columns:
            matches = [c for c in df.columns if c.lower() == col.lower()]
            if matches:
                df.rename(columns={matches[0]: col}, inplace=True)
            else:
                raise ValueError(f"필수 열 '{col}'을 찾을 수 없습니다. (현재 열: {list(df.columns)})")
                
    df["Temperature"] = pd.to_numeric(df["Temperature"], errors="coerce")
    df["Humidity"] = pd.to_numeric(df["Humidity"], errors="coerce")
    df["HeatIndex"] = pd.to_numeric(df["HeatIndex"], errors="coerce")
    df["ActTime_clean"] = df["ActTime"].astype(str).str.strip()
    
    def extract_date_hour(val):
        date_match = re.search(r"(\d{4}[-/.]\d{1,2}[-/.]\d{1,2})", val)
        time_match = re.search(r"(\d{1,2}):(\d{1,2})", val)
        
        date_str = ""
        hour_val = None
        minute_val = None
        time_str = ""
        
        if date_match:
            d = date_match.group(1).replace("/", "-").replace(".", "-")
            parts = d.split("-")
            date_str = f"{int(parts[0]):04d}-{int(parts[1]):02d}-{int(parts[2]):02d}"
            
        if time_match:
            h = int(time_match.group(1))
            m = int(time_match.group(2))
            hour_val = h
            minute_val = m
            time_str = f"{h:02d}:{m:02d}"
            
        return date_str, hour_val, minute_val, time_str
        
    extracted = df["ActTime_clean"].apply(extract_date_hour)
    df["Date"] = [e[0] for e in extracted]
    df["Hour"] = [e[1] for e in extracted]
    df["Minute"] = [e[2] for e in extracted]
    df["TimeStr"] = [e[3] for e in extracted]
    
    return df

def get_available_dates(df):
    """데이터에 존재하는 측정일 목록 반환 (내림차순 정렬)"""
    dates = [d for d in df["Date"].unique() if d]
    dates.sort(reverse=True)
    return dates

def get_exact_hour_val(zone_df, target_hour):
    """
    해당 시간 정각 기준 이후 최대 15분 동안(target_hour시 00분 ~ 15분)의 측정 데이터 중
    체감온도(HeatIndex)의 평균값(MEAN)을 추출.
    00분~15분 내에 측정 데이터가 없으면 빈칸(None) 반환 (추측성 값 생성 금지).
    """
    # target_hour시 00분 ~ 15분 데이터 필터링
    filtered = zone_df[
        (zone_df["Hour"] == target_hour) & 
        (zone_df["Minute"] >= 0) & 
        (zone_df["Minute"] <= 15)
    ]
    if filtered.empty:
        return None
    # 이상 데이터 필터링 (체감온도 -30도 ~ 60도)
    valid_vals = filtered[(filtered["HeatIndex"] >= -30) & (filtered["HeatIndex"] <= 60)]["HeatIndex"].dropna()
    if valid_vals.empty:
        return None
    # 정각 이후 최대 15분 내 체감온도 평균값 숫자 그대로 반환
    return round(float(valid_vals.mean()), 1)

def get_realtime_avg(zone_df, max_dt):
    """
    최신 측정 시점(max_dt) 기준 최대 15분 전(max_dt - 15분 ~ max_dt)의 체감온도 평균을 산출.
    15분 이내 데이터가 없을 경우 최근 30분 이내 데이터로 유연하게 보완(fallback).
    데이터가 없으면 None 반환.
    """
    if zone_df is None or zone_df.empty or max_dt is None:
        return None
        
    from datetime import timedelta
    w_start_15 = max_dt - timedelta(minutes=15)
    
    # 1. 최근 15분 구간 필터링 (이상치 -30~60도)
    sub15 = zone_df[
        (zone_df["DT"] >= w_start_15) & 
        (zone_df["DT"] <= max_dt) & 
        (zone_df["HeatIndex"] >= -30) & 
        (zone_df["HeatIndex"] <= 60)
    ]["HeatIndex"].dropna()
    
    if not sub15.empty:
        return round(float(sub15.mean()), 1)
        
    # 2. 15분 내 데이터가 없는 경우 최근 30분 구간으로 fallback
    w_start_30 = max_dt - timedelta(minutes=30)
    sub30 = zone_df[
        (zone_df["DT"] >= w_start_30) & 
        (zone_df["DT"] <= max_dt) & 
        (zone_df["HeatIndex"] >= -30) & 
        (zone_df["HeatIndex"] <= 60)
    ]["HeatIndex"].dropna()
    
    if not sub30.empty:
        return round(float(sub30.mean()), 1)
        
    return None

def find_sensor_26_df(zone_groups):
    """
    CSV 파일 내에서 26번 센서(UHP1Sub팀 가류 L-M라인 / K1L01,K1M01중앙기둥)에 해당하는 데이터프레임을 지능적으로 탐색
    1. '26_UHP1Sub_가류_L-M라인 H빔' 정확 매칭
    2. '26_' 또는 '26 ' 등 접두사로 시작하는 닉네임
    3. 이름에 '26'과 '가류'/'UHP1'/'L-M'이 포함된 닉네임
    4. 닉네임에 숫자 26이 포함된 경우
    """
    if "26_UHP1Sub_가류_L-M라인 H빔" in zone_groups:
        return zone_groups["26_UHP1Sub_가류_L-M라인 H빔"]
        
    for name, grp in zone_groups.items():
        name_str = str(name).strip()
        if re.match(r"^0?26[_\s\-]", name_str):
            return grp
            
    for name, grp in zone_groups.items():
        name_str = str(name).strip()
        if "26" in name_str and ("가류" in name_str or "UHP1" in name_str or "L-M" in name_str):
            return grp
            
    for name, grp in zone_groups.items():
        name_str = str(name).strip()
        if re.search(r"\b26\b", name_str) or name_str.startswith("26"):
            return grp
            
    return None

def get_zone_df(master, zone_groups, sensor_26_df=None):
    """
    마스터 레코드에 대응하는 데이터프레임을 CSV zone_groups에서 유연하게 탐색
    - 1공장 UHP1Sub팀 가류 K1L01,K1M01 구역은 26번 센서로 직결
    - 마스터와 CSV 간의 번호 접두사 및 정규화 매칭 지원
    - 누락된 빈칸 구역은 26번 센서 데이터로 연결
    """
    nick = master["nickname"]
    row_idx = master["row_idx"]
    loc_detail = master.get("location_detail", "")
    factory = master.get("factory", "")
    dept = master.get("department", "")
    proc = master.get("process", "")
    
    # 1. 1공장 UHP1Sub팀 가류 K1L01,K1M01중앙기둥 (Row 15) 특별 연결 처리
    is_row_15 = (row_idx == 15 or "K1L01,K1M01" in loc_detail or 
                 (factory == "1공장" and "UHP1" in dept and proc == "가류"))
                 
    if is_row_15:
        if sensor_26_df is not None and not sensor_26_df.empty:
            return sensor_26_df
        found_26 = find_sensor_26_df(zone_groups)
        if found_26 is not None and not found_26.empty:
            return found_26

    # 2. 정확한 닉네임 매칭
    if nick in zone_groups:
        return zone_groups[nick]
        
    # 3. 앞 번호 매칭 (예: 마스터 '57_정련Sub...' <-> CSV '57_...')
    m = re.match(r"^(\d{1,2})[_\s\-]", nick)
    if m:
        num_prefix = m.group(1)
        for name, grp in zone_groups.items():
            if re.match(rf"^0?{num_prefix}[_\s\-]", str(name).strip()):
                return grp
                
    # 4. 공백/특수기호 제거 후 정규화 매칭
    norm_nick = re.sub(r"[\s_\-]", "", nick)
    for name, grp in zone_groups.items():
        if re.sub(r"[\s_\-]", "", str(name)) == norm_nick:
            return grp
            
    # 5. 빈칸인 경우 26번 센서로 대체 연결 (fallback)
    if sensor_26_df is not None and not sensor_26_df.empty:
        return sensor_26_df
        
    return None

def analyze_daily_official(df, target_date):
    """
    공식 양식(E:공장, F:부서, G:공정, H:닉네임, J:세부위치, 3/7/11/15/19/23시)에 맞춰
    CSV 데이터를 매핑하고 요약 통계를 산출
    """
    day_df = df[df["Date"] == target_date].copy()
    if day_df.empty:
        raise ValueError(f"선택한 일자({target_date})의 데이터가 존재하지 않습니다.")
        
    # 과거 날짜 여부 판단 (당일 이전인 경우 실시간 데이터 무의미)
    today_str = datetime.now().strftime("%Y-%m-%d")
    is_past_date = (target_date < today_str)

    # 실시간 기준 시점(DT 컬럼) 산출 (최신 관측 시간 기준)
    day_df["DT"] = [
        datetime.strptime(f"{d} {t}", "%Y-%m-%d %H:%M") if (d and t) else None 
        for d, t in zip(day_df["Date"], day_df["TimeStr"])
    ]
    valid_dt_df = day_df.dropna(subset=["DT"])
    max_dt = valid_dt_df["DT"].max() if not valid_dt_df.empty else None
    ref_time_str = "" if is_past_date else (max_dt.strftime("%H:%M") if max_dt else "")

    # 닉네임별 데이터프레임 인덱싱 (빠른 조회용)
    zone_groups = {name: grp for name, grp in day_df.groupby("Nickname")}
    
    # 26번 센서 데이터프레임 사전 탐색
    sensor_26_df = find_sensor_26_df(zone_groups)
    
    target_hours = [3, 7, 11, 15, 19, 23]
    
    rows_data = []
    
    stage_counts = {"정상": 0, "관심": 0, "주의": 0, "경고": 0, "위험": 0}
    top_indoor_zone = None
    top_indoor_max = -999.0
    top_indoor_time = ""
    top_indoor_stage = ""
    
    for master in FACTORY_ZONES_MASTER:
        nick = master["nickname"]
        row_idx = master["row_idx"]
        factory = master["factory"]
        department = master["department"]
        process = master["process"]
        location_detail = master["location_detail"]
        
        hour_vals = {}
        daily_max = None
        daily_avg = None
        max_time = ""
        realtime_avg = None
        realtime_stage = ""
        
        # 1공장 UHP1Sub팀 가류 K1L01,K1M01 및 누락 구역에 대해 26번 센서 자동 연결
        z_df = get_zone_df(master, zone_groups, sensor_26_df)
            
        if z_df is not None and not z_df.empty:
            # 실시간 (과거 날짜인 경우 계산 생략)
            if not is_past_date:
                realtime_avg = get_realtime_avg(z_df, max_dt)
                realtime_stage = get_stage(realtime_avg) if realtime_avg is not None else ""

            # 6개 지정 시간대별 실제 측정값 추출
            for h in target_hours:
                hour_vals[h] = get_exact_hour_val(z_df, h)
                
            # 당일 최고 / 평균 (이상 데이터 필터링: -30 ~ 60)
            valid_heat = z_df[(z_df["HeatIndex"] >= -30) & (z_df["HeatIndex"] <= 60)]["HeatIndex"].dropna()
            if not valid_heat.empty:
                daily_max = round(float(valid_heat.max()), 1)
                daily_avg = round(float(valid_heat.mean()), 1)
                top_rows = z_df[z_df["HeatIndex"] == daily_max]
                if not top_rows.empty:
                    max_time = top_rows.iloc[0]["TimeStr"]
        else:
            for h in target_hours:
                hour_vals[h] = None
                
        stage = get_stage(daily_max) if daily_max is not None else ""
        if stage in stage_counts:
            stage_counts[stage] += 1
            if daily_max is not None and daily_max > top_indoor_max:
                top_indoor_max = daily_max
                top_indoor_zone = nick
                top_indoor_time = max_time
                top_indoor_stage = stage
                
        # 6개 시간대 평균 (있는 값들만)
        valid_hour_vals = [v for v in hour_vals.values() if v is not None]
        avg_6hours = round(sum(valid_hour_vals) / len(valid_hour_vals), 1) if valid_hour_vals else None
        
        rows_data.append({
            "row_idx": row_idx,
            "factory": factory,
            "department": department,
            "process": process,
            "nickname": nick,
            "location_detail": location_detail,
            "realtime_avg": realtime_avg,
            "realtime_stage": realtime_stage,
            "hours": hour_vals,
            "avg_6hours": avg_6hours,
            "daily_max": daily_max,
            "daily_avg": daily_avg,
            "max_time": max_time,
            "stage": stage
        })

    # 옥외 센서 찾기
    outdoor_nick = None
    for name in day_df["Nickname"].unique():
        if "옥외" in str(name):
            outdoor_nick = name
            break
    if not outdoor_nick:
        outdoor_nick = "50_금산공장 옥외 온도"

    outdoor_hours = {}
    outdoor_max = None
    outdoor_min = None
    outdoor_max_time = ""
    outdoor_min_time = ""
    outdoor_realtime = None
    
    if outdoor_nick in zone_groups:
        out_df = zone_groups[outdoor_nick]
        if not is_past_date:
            outdoor_realtime = get_realtime_avg(out_df, max_dt)
        for h in target_hours:
            outdoor_hours[h] = get_exact_hour_val(out_df, h)
        
        valid_out = out_df[(out_df["HeatIndex"] >= -30) & (out_df["HeatIndex"] <= 60)]["HeatIndex"].dropna()
        if not valid_out.empty:
            outdoor_max = round(float(valid_out.max()), 1)
            outdoor_min = round(float(valid_out.min()), 1)
            top_out = out_df[out_df["HeatIndex"] == outdoor_max]
            if not top_out.empty:
                outdoor_max_time = top_out.iloc[0]["TimeStr"]
            min_out = out_df[out_df["HeatIndex"] == outdoor_min]
            if not min_out.empty:
                outdoor_min_time = min_out.iloc[0]["TimeStr"]
    else:
        for h in target_hours:
            outdoor_hours[h] = None

    valid_out_hours = [v for v in outdoor_hours.values() if v is not None]
    outdoor_avg_6 = round(sum(valid_out_hours) / len(valid_out_hours), 1) if valid_out_hours else None

    # 현장내 6개 시간대별 평균
    indoor_hourly_avg = {}
    for h in target_hours:
        vals = [r["hours"][h] for r in rows_data if r["hours"][h] is not None]
        indoor_hourly_avg[h] = round(sum(vals) / len(vals), 1) if vals else None
    valid_ind_avgs = [v for v in indoor_hourly_avg.values() if v is not None]
    indoor_total_avg = round(sum(valid_ind_avgs) / len(valid_ind_avgs), 1) if valid_ind_avgs else None

    # 현장평균 - 옥외 차이
    diff_hourly = {}
    for h in target_hours:
        ind = indoor_hourly_avg.get(h)
        out = outdoor_hours.get(h)
        if ind is not None and out is not None:
            diff_hourly[h] = round(ind - out, 1)
        else:
            diff_hourly[h] = None
    diff_total = round(indoor_total_avg - outdoor_avg_6, 1) if (indoor_total_avg is not None and outdoor_avg_6 is not None) else None

    # 요약 문구
    try:
        dt = datetime.strptime(target_date, "%Y-%m-%d")
        month_day_str = f"{dt.month}월 {dt.day}일"
    except Exception:
        month_day_str = target_date
        
    warning_plus_cnt = stage_counts["관심"] + stage_counts["주의"] + stage_counts["경고"] + stage_counts["위험"]
    if top_indoor_zone:
        summary_text = (
            f"{month_day_str} 현장 최고 체감온도는 {top_indoor_zone} {top_indoor_max}°C({top_indoor_time})로 "
            f"'{top_indoor_stage}' 단계입니다. 관심 이상 구역은 {warning_plus_cnt}곳입니다."
        )
    else:
        summary_text = f"{month_day_str} 체감온도 측정 결과 관심 이상 구역은 {warning_plus_cnt}곳입니다."

    return {
        "target_date": target_date,
        "rows": rows_data,
        "outdoor": {
            "nickname": outdoor_nick,
            "hours": outdoor_hours,
            "avg": outdoor_avg_6,
            "max": outdoor_max,
            "max_time": outdoor_max_time,
            "min": outdoor_min,
            "min_time": outdoor_min_time,
            "realtime_avg": outdoor_realtime,
            "realtime_stage": get_stage(outdoor_realtime) if outdoor_realtime is not None else ""
        },
        "indoor_avg": {
            "hours": indoor_hourly_avg,
            "avg": indoor_total_avg
        },
        "diff": {
            "hours": diff_hourly,
            "avg": diff_total
        },
        "stage_counts": stage_counts,
        "top_indoor": {
            "zone": top_indoor_zone,
            "max": top_indoor_max if top_indoor_max != -999.0 else None,
            "time": top_indoor_time,
            "stage": top_indoor_stage
        },
        "summary_text": summary_text,
        "warning_plus_cnt": warning_plus_cnt,
        "total_zones": len(rows_data),
        "realtime_info": {
            "ref_time": ref_time_str,
            "has_realtime": bool(ref_time_str)
        }
    }

def analyze_daily_data(df, target_date):
    """웹 대시보드 호환용 어댑터 함수"""
    official = analyze_daily_official(df, target_date)
    
    # 웹 대시보드 테이블 렌더링용 레코드 구성
    records = []
    
    # 1. 옥외 센서 행을 최상단에 배치
    out = official["outdoor"]
    hourly_out = {h: out["hours"].get(h) for h in [3, 7, 11, 15, 19, 23]}
    records.append({
        "zone": out["nickname"],
        "factory": "외기",
        "department": "외기",
        "process": "외기",
        "location_detail": "금산공장 옥외 외기 센서",
        "is_outdoor": True,
        "realtime_avg": out.get("realtime_avg"),
        "realtime_stage": out.get("realtime_stage"),
        "max": out["max"],
        "max_time": out["max_time"],
        "min": out["min"],
        "avg": out["avg"],
        "stage": get_stage(out["max"]),
        "hourly": hourly_out
    })
    
    # 2. 공장 현장 구역들 (마스터 순서 그대로)
    for r in official["rows"]:
        records.append({
            "zone": r["nickname"],
            "factory": r["factory"],
            "department": r["department"],
            "process": r["process"],
            "location_detail": r["location_detail"],
            "is_outdoor": False,
            "realtime_avg": r.get("realtime_avg"),
            "realtime_stage": r.get("realtime_stage"),
            "max": r["daily_max"],
            "max_time": r["max_time"],
            "min": None,
            "avg": r["avg_6hours"],
            "stage": r["stage"],
            "hourly": r["hours"]
        })
    
    return {
        "target_date": target_date,
        "records": records,
        "stage_counts": official["stage_counts"],
        "top_indoor": official["top_indoor"],
        "outdoor_summary": {
            "max": out["max"],
            "max_time": out["max_time"],
            "min": out["min"],
            "min_time": out["min_time"]
        },
        "summary_text": official["summary_text"],
        "warning_plus_cnt": official["warning_plus_cnt"],
        "total_zones": official["total_zones"],
        "realtime_info": official.get("realtime_info", {})
    }

def generate_excel_report(df, target_date, factory_name="금산공장"):
    """
    사용자가 제공한 기존 엑셀 양식 '2026년 체감온도 DATA_0708-OCL2301034(2).xlsx'과 
    100% 동일한 서식, 순서, E/F/G/J열 구분, 열병합, 수식 및 테두리를 적용하여 엑셀 파일 생성
    """
    official = analyze_daily_official(df, target_date)
    
    wb = openpyxl.Workbook()
    
    # -------------------------------------------------------------
    # 1. '일일보고' 시트 (공식 양식 100% 동일 구현)
    # -------------------------------------------------------------
    ws = wb.active
    ws.title = "일일보고"
    
    # 테두리 스타일 정의
    thin_side = Side(style='thin', color='D9D9D9')
    box_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=Side(style='medium', color='1F4E78'))
    thick_bottom = Border(bottom=Side(style='double', color='000000'), top=thin_side, left=thin_side, right=thin_side)
    
    # Row 3: 상단 단계별 범례
    ws["L3"].value = "31℃ 미만"
    ws["L3"].font = Font(name="맑은 고딕", size=11, bold=True, color="000000")
    ws["L3"].fill = PatternFill(start_color="E2F0D9", end_color="E2F0D9", fill_type="solid")
    ws["L3"].alignment = Alignment(horizontal="center", vertical="center")
    ws["L3"].border = box_border

    ws["M3"].value = "31℃ 이상"
    ws["M3"].font = Font(name="맑은 고딕", size=11, bold=True, color="000000")
    ws["M3"].fill = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
    ws["M3"].alignment = Alignment(horizontal="center", vertical="center")
    ws["M3"].border = box_border

    ws["N3"].value = "33℃ 이상"
    ws["N3"].font = Font(name="맑은 고딕", size=11, bold=True, color="000000")
    ws["N3"].fill = PatternFill(start_color="F4B183", end_color="F4B183", fill_type="solid")
    ws["N3"].alignment = Alignment(horizontal="center", vertical="center")
    ws["N3"].border = box_border

    ws["O3"].value = "35℃ 이상"
    ws["O3"].font = Font(name="맑은 고딕", size=11, bold=True, color="FFFFFF")
    ws["O3"].fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    ws["O3"].alignment = Alignment(horizontal="center", vertical="center")
    ws["O3"].border = box_border

    ws["P3"].value = "38℃ 이상"
    ws["P3"].font = Font(name="맑은 고딕", size=11, bold=True, color="FFFFFF")
    ws["P3"].fill = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
    ws["P3"].alignment = Alignment(horizontal="center", vertical="center")
    ws["P3"].border = box_border

    ws.row_dimensions[3].height = 22

    # Row 4: 대제목 및 보고일자
    ws.merge_cells("E4:J4")
    title_cell = ws["E4"]
    title_cell.value = "※ 금산공장 체감온도 모니터링"
    title_cell.font = Font(name="맑은 고딕", size=13, bold=True, color="1F4E78")
    title_cell.fill = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(5, 11):
        ws.cell(row=4, column=c).border = box_border

    ws.merge_cells("K4:Q4")
    date_cell = ws["K4"]
    date_cell.value = target_date
    date_cell.font = Font(name="맑은 고딕", size=14, bold=True, color="000000")
    date_cell.fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    date_cell.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(11, 18):
        ws.cell(row=4, column=c).border = box_border

    ws.row_dimensions[4].height = 28

    # Row 5: 테이블 머리글
    headers_r5 = [
        (5, "공장"),
        (6, "부서"),
        (7, "공정"),
        (8, ""),  # H열 숨김 (닉네임)
        (9, ""),  # I열 숨김 (호기)
        (10, "세부위치"),
        (11, "3:00"),
        (12, "7:00"),
        (13, "11:00"),
        (14, "15:00"),
        (15, "19:00"),
        (16, "23:00"),
        (17, "일평균(℃)"),
    ]
    
    header_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    avg_header_fill = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
    header_font = Font(name="맑은 고딕", size=11, bold=True, color="000000")
    
    for col_idx, label in headers_r5:
        c = ws.cell(row=5, column=col_idx, value=label)
        c.font = header_font
        c.fill = avg_header_fill if col_idx == 17 else header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = header_border

    ws.row_dimensions[5].height = 24

    # Row 6 ~ Row 74: 69개 구역 데이터 채우기
    target_hours = [3, 7, 11, 15, 19, 23]
    
    for rec in official["rows"]:
        r = rec["row_idx"]
        ws.row_dimensions[r].height = 21
        
        # E: 공장
        ce = ws.cell(row=r, column=5, value=rec["factory"])
        ce.font = Font(name="맑은 고딕", size=10, bold=True)
        ce.alignment = Alignment(horizontal="center", vertical="center")
        ce.border = box_border

        # F: 부서
        cf = ws.cell(row=r, column=6, value=rec["department"])
        cf.font = Font(name="맑은 고딕", size=10)
        cf.alignment = Alignment(horizontal="center", vertical="center")
        cf.border = box_border

        # G: 공정
        cg = ws.cell(row=r, column=7, value=rec["process"])
        cg.font = Font(name="맑은 고딕", size=10)
        cg.alignment = Alignment(horizontal="center", vertical="center")
        cg.border = box_border

        # H: 닉네임 (숨김 열에 보관)
        ch = ws.cell(row=r, column=8, value=rec["nickname"])
        ch.border = box_border

        # I: 호기 (숨김 열)
        ci = ws.cell(row=r, column=9, value="")
        ci.border = box_border

        # J: 세부위치
        cj = ws.cell(row=r, column=10, value=rec["location_detail"])
        cj.font = Font(name="맑은 고딕", size=10)
        cj.alignment = Alignment(horizontal="left", vertical="center")
        cj.border = box_border

        # K ~ P: 시간대별 측정값 (3시, 7시, 11시, 15시, 19시, 23시)
        for idx, h in enumerate(target_hours):
            col = 11 + idx
            val = rec["hours"].get(h)
            cell = ws.cell(row=r, column=col)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = box_border
            
            if val is not None:
                cell.value = val
                cell.number_format = "0.0"
                stage = get_stage(val)
                cfg = COLOR_CONFIG.get(stage)
                if cfg:
                    cell.font = Font(name="맑은 고딕", size=10, bold=True, color=cfg["font"])
                    cell.fill = PatternFill(start_color=cfg["fill"], end_color=cfg["fill"], fill_type="solid")
                else:
                    cell.font = Font(name="맑은 고딕", size=10, bold=True)
            else:
                cell.value = ""
                cell.font = Font(name="맑은 고딕", size=10)

        # Q: 일평균 수식
        cq = ws.cell(row=r, column=17, value=f"=AVERAGE(K{r}:P{r})")
        cq.font = Font(name="맑은 고딕", size=10, bold=True)
        cq.fill = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
        cq.alignment = Alignment(horizontal="center", vertical="center")
        cq.number_format = "0.0"
        cq.border = box_border

    # E, F, G열 인접 동일값 자동 병합 적용 (요구사항: '동일한 열은 열병합으로 표현해주고')
    merges = get_merge_ranges(6, 74)
    
    # E열(공장) 병합
    for start_r, end_r, _ in merges["E"]:
        ws.merge_cells(start_row=start_r, start_column=5, end_row=end_r, end_column=5)
        ws.cell(row=start_r, column=5).alignment = Alignment(horizontal="center", vertical="center")

    # F열(부서) 병합
    for start_r, end_r, _ in merges["F"]:
        ws.merge_cells(start_row=start_r, start_column=6, end_row=end_r, end_column=6)
        ws.cell(row=start_r, column=6).alignment = Alignment(horizontal="center", vertical="center")

    # G열(공정) 병합
    for start_r, end_r, _ in merges["G"]:
        ws.merge_cells(start_row=start_r, start_column=7, end_row=end_r, end_column=7)
        ws.cell(row=start_r, column=7).alignment = Alignment(horizontal="center", vertical="center")

    # -------------------------------------------------------------
    # 하단 요약 3행 (Row 75, 76, 77)
    # -------------------------------------------------------------
    summary_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    summary_font = Font(name="맑은 고딕", size=10, bold=True, color="000000")

    # Row 75: 현장내 일평균 온도(℃)
    ws.merge_cells("E75:J75")
    c75_title = ws["E75"]
    c75_title.value = "현장내 일평균 온도(℃)"
    c75_title.font = summary_font
    c75_title.fill = summary_fill
    c75_title.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(5, 11):
        ws.cell(row=75, column=c).border = box_border

    for idx, col_letter in enumerate(["K", "L", "M", "N", "O", "P"]):
        cell = ws[f"{col_letter}75"]
        cell.value = f"=AVERAGE({col_letter}6:{col_letter}74)"
        cell.font = summary_font
        cell.fill = summary_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.number_format = "0.0"
        cell.border = box_border

    ws["Q75"].value = "=AVERAGE(Q6:Q74)"
    ws["Q75"].font = summary_font
    ws["Q75"].fill = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
    ws["Q75"].alignment = Alignment(horizontal="center", vertical="center")
    ws["Q75"].number_format = "0.0"
    ws["Q75"].border = box_border
    ws.row_dimensions[75].height = 22

    # Row 76: 금산공장 옥외 온도(℃)
    ws.merge_cells("E76:J76")
    c76_title = ws["E76"]
    c76_title.value = "금산공장 옥외 온도(℃)"
    c76_title.font = summary_font
    c76_title.fill = PatternFill(start_color="E9EEF4", end_color="E9EEF4", fill_type="solid")
    c76_title.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(5, 11):
        ws.cell(row=76, column=c).border = box_border

    out_data = official["outdoor"]["hours"]
    for idx, h in enumerate(target_hours):
        col_letter = chr(75 + idx)  # K, L, M, N, O, P
        val = out_data.get(h)
        cell = ws[f"{col_letter}76"]
        if val is not None:
            cell.value = val
            cell.number_format = "0.0"
        else:
            cell.value = ""
        cell.font = summary_font
        cell.fill = PatternFill(start_color="E9EEF4", end_color="E9EEF4", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = box_border

    ws["Q76"].value = "=AVERAGE(K76:P76)"
    ws["Q76"].font = summary_font
    ws["Q76"].fill = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
    ws["Q76"].alignment = Alignment(horizontal="center", vertical="center")
    ws["Q76"].number_format = "0.0"
    ws["Q76"].border = box_border
    ws.row_dimensions[76].height = 22

    # Row 77: 현장내 일평균(℃) - 금산공장 옥외 온도(℃)
    ws.merge_cells("E77:J77")
    c77_title = ws["E77"]
    c77_title.value = "현장내 일평균(℃) - 금산공장 옥외 온도(℃)"
    c77_title.font = summary_font
    c77_title.fill = summary_fill
    c77_title.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(5, 11):
        ws.cell(row=77, column=c).border = box_border

    for idx, col_letter in enumerate(["K", "L", "M", "N", "O", "P", "Q"]):
        cell = ws[f"{col_letter}77"]
        cell.value = f"={col_letter}75-{col_letter}76"
        cell.font = summary_font
        cell.fill = summary_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.number_format = "0.0"
        cell.border = box_border
    ws.row_dimensions[77].height = 24

    # 열 너비 및 숨김 설정 (원본 파일과 정확히 일치)
    ws.column_dimensions["A"].width = 0
    ws.column_dimensions["A"].hidden = True
    ws.column_dimensions["B"].width = 0
    ws.column_dimensions["B"].hidden = True
    ws.column_dimensions["C"].width = 4
    ws.column_dimensions["D"].width = 2
    ws.column_dimensions["E"].width = 14  # 공장
    ws.column_dimensions["F"].width = 14  # 부서
    ws.column_dimensions["G"].width = 14  # 공정
    ws.column_dimensions["H"].width = 0   # 닉네임 (숨김)
    ws.column_dimensions["H"].hidden = True
    ws.column_dimensions["I"].width = 0   # 호기 (숨김)
    ws.column_dimensions["I"].hidden = True
    ws.column_dimensions["J"].width = 44  # 세부위치
    ws.column_dimensions["K"].width = 10  # 3:00
    ws.column_dimensions["L"].width = 10  # 7:00
    ws.column_dimensions["M"].width = 10  # 11:00
    ws.column_dimensions["N"].width = 10  # 15:00
    ws.column_dimensions["O"].width = 10  # 19:00
    ws.column_dimensions["P"].width = 10  # 23:00
    ws.column_dimensions["Q"].width = 13  # 일평균

    # 조건부 서식 등록 (엑셀에서 값 수정 시 색상 자동 반영)
    cf_range = "K6:P74"
    ws.conditional_formatting.add(
        cf_range,
        CellIsRule(operator='greaterThanOrEqual', formula=['38.0'],
                   fill=PatternFill(start_color="C00000", end_color="C00000", fill_type="solid"),
                   font=Font(name="맑은 고딕", color="FFFFFF", bold=True))
    )
    ws.conditional_formatting.add(
        cf_range,
        CellIsRule(operator='between', formula=['35.0', '37.999'],
                   fill=PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid"),
                   font=Font(name="맑은 고딕", color="FFFFFF", bold=True))
    )
    ws.conditional_formatting.add(
        cf_range,
        CellIsRule(operator='between', formula=['33.0', '34.999'],
                   fill=PatternFill(start_color="F4B183", end_color="F4B183", fill_type="solid"),
                   font=Font(name="맑은 고딕", color="000000", bold=True))
    )
    ws.conditional_formatting.add(
        cf_range,
        CellIsRule(operator='between', formula=['31.0', '32.999'],
                   fill=PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid"),
                   font=Font(name="맑은 고딕", color="000000", bold=True))
    )
    ws.conditional_formatting.add(
        cf_range,
        CellIsRule(operator='lessThan', formula=['31.0'],
                   fill=PatternFill(start_color="E2F0D9", end_color="E2F0D9", fill_type="solid"),
                   font=Font(name="맑은 고딕", color="000000", bold=True))
    )

    # 뷰 및 인쇄 설정
    ws.freeze_panes = "K6"  # J열까지 좌측 고정 및 5행까지 상단 고정
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "4:5"
    ws.views.sheetView[0].showGridLines = True

    # -------------------------------------------------------------
    # 2. '원본' 시트 (B열~G열 마스터 메타데이터 + 센서 측정 데이터)
    # -------------------------------------------------------------
    ws_raw = wb.create_sheet(title="원본")
    
    raw_headers = ["DeviceId", "위치(Nickname)", "공장", "부서", "공정", "세부위치1", "세부위치2", "측정일시(ActTime)", "Temperature", "Humidity", "HeatIndex", "측정일", "측정시"]
    ws_raw.append(raw_headers)
    
    raw_header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    raw_header_font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
    for col_num in range(1, len(raw_headers) + 1):
        cell = ws_raw.cell(row=1, column=col_num)
        cell.fill = raw_header_fill
        cell.font = raw_header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = box_border

    # 마스터 메타데이터 사전
    master_lookup = {z["nickname"]: z for z in FACTORY_ZONES_MASTER}

    day_df = df[df["Date"] == target_date]
    if len(day_df) == 0:
        day_df = df.head(1000)

    for _, row in day_df.iterrows():
        nick = str(row["Nickname"])
        m = master_lookup.get(nick, {})
        ws_raw.append([
            str(row["DeviceId"]),
            nick,
            m.get("factory", ""),
            m.get("department", ""),
            m.get("process", ""),
            m.get("sub_loc", ""),
            m.get("location_detail", ""),
            str(row["ActTime"]),
            row["Temperature"],
            row["Humidity"],
            row["HeatIndex"],
            str(row["Date"]),
            row["Hour"]
        ])

    for c_idx in range(1, len(raw_headers) + 1):
        ws_raw.column_dimensions[get_column_letter(c_idx)].width = 18
    ws_raw.column_dimensions["B"].width = 30
    ws_raw.column_dimensions["G"].width = 34
    ws_raw.views.sheetView[0].showGridLines = True

    # -------------------------------------------------------------
    # 3. '설정' 시트
    # -------------------------------------------------------------
    ws_cfg = wb.create_sheet(title="설정")
    cfg_headers = ["단계명", "기준 온도 범위", "최소 온도(°C)", "최대 온도(°C)", "채우기 색상", "글자 색상"]
    ws_cfg.append(cfg_headers)
    for c_idx in range(1, len(cfg_headers) + 1):
        c = ws_cfg.cell(row=1, column=c_idx)
        c.fill = PatternFill(start_color="333F48", end_color="333F48", fill_type="solid")
        c.font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = box_border
        
    cfg_rows = [
        ["정상", "31°C 미만", 0.0, 31.0, "#E2F0D9", "검정"],
        ["관심", "31°C 이상 ~ 33°C 미만", 31.0, 33.0, "#FFE699", "검정"],
        ["주의", "33°C 이상 ~ 35°C 미만", 33.0, 35.0, "#F4B183", "검정"],
        ["경고", "35°C 이상 ~ 38°C 미만", 35.0, 38.0, "#FF0000", "흰색"],
        ["위험", "38°C 이상", 38.0, 999.0, "#C00000", "흰색"],
    ]
    for r_data in cfg_rows:
        ws_cfg.append(r_data)
    for c_idx in range(1, len(cfg_headers) + 1):
        ws_cfg.column_dimensions[get_column_letter(c_idx)].width = 18
    ws_cfg.views.sheetView[0].showGridLines = True

    # 바이트 스트림 반환
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output
