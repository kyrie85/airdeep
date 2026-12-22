# -*- coding: utf-8 -*-
import os
import glob
import json
import win32com.client

files = glob.glob("*OCL2301034*.xlsx")
path = os.path.abspath(files[0])

excel = win32com.client.Dispatch("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False

try:
    wb = excel.Workbooks.Open(path, 0, True)
    
    # 1. 원본 시트 B~G열 덤프
    ws_raw = wb.Sheets("원본")
    raw_zones = []
    # 원본 B열이 헤더인 행 찾기
    for r in range(4, 100):
        b_val = ws_raw.Cells(r, 2).Text.strip()
        if not b_val:
            continue
        if b_val == "위치":
            continue
        c_val = ws_raw.Cells(r, 3).Text.strip()
        d_val = ws_raw.Cells(r, 4).Text.strip()
        e_val = ws_raw.Cells(r, 5).Text.strip()
        f_val = ws_raw.Cells(r, 6).Text.strip()
        g_val = ws_raw.Cells(r, 7).Text.strip()
        raw_zones.append({
            "row": r,
            "nickname": b_val,
            "factory": c_val,
            "department": d_val,
            "process": e_val,
            "location_detail1": f_val,
            "location_detail2": g_val
        })
    print(f"Extracted {len(raw_zones)} zones from '원본' sheet.")

    # 2. 일일보고 시트 행 5~77 덤프
    ws_daily = wb.Sheets("일일보고")
    daily_rows = []
    
    # 병합 정보 먼저 수집
    merge_info = {}
    for r in range(5, 78):
        for c in range(1, 15):
            cell = ws_daily.Cells(r, c)
            if cell.MergeCells:
                addr = cell.MergeArea.Address
                merge_info[f"{r},{c}"] = addr

    for r in range(5, 78):
        row_data = {
            "row": r,
            "E": ws_daily.Cells(r, 5).Text.strip(),
            "F": ws_daily.Cells(r, 6).Text.strip(),
            "G": ws_daily.Cells(r, 7).Text.strip(),
            "H": ws_daily.Cells(r, 8).Text.strip(),
            "I": ws_daily.Cells(r, 9).Text.strip(),
            "J": ws_daily.Cells(r, 10).Text.strip(),
            "K": ws_daily.Cells(r, 11).Text.strip(),
            "L": ws_daily.Cells(r, 12).Text.strip(),
            "M": ws_daily.Cells(r, 13).Text.strip(),
            "N": ws_daily.Cells(r, 14).Text.strip(),
            "O": ws_daily.Cells(r, 15).Text.strip(),
            "P": ws_daily.Cells(r, 16).Text.strip(),
            "Q": ws_daily.Cells(r, 17).Text.strip(),
        }
        daily_rows.append(row_data)

    print(f"Extracted {len(daily_rows)} rows from '일일보고' sheet.")
    
    # 상단 헤더 Row 1~4 덤프
    top_headers = []
    for r in range(1, 5):
        h_line = {}
        for c in range(1, 20):
            val = ws_daily.Cells(r, c).Text.strip()
            if val:
                h_line[chr(64 + c)] = val
        top_headers.append({"row": r, "values": h_line})

    # 전체를 JSON으로 저장
    master_data = {
        "top_headers": top_headers,
        "daily_rows": daily_rows,
        "raw_zones": raw_zones
    }
    
    with open("master_template_data.json", "w", encoding="utf-8") as f:
        json.dump(master_data, f, ensure_ascii=False, indent=2)
        
    print("Master template data saved to 'master_template_data.json'!")

    wb.Close(False)
except Exception as e:
    print("Extraction error:", e)
finally:
    excel.Quit()
