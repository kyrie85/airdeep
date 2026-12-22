"""
GitHub Actions 및 정적 웹사이트 배포용 데이터 빌더 (build_static.py)
----------------------------------------------------------------
기능:
  1. Airdeep IoT 서버에서 최신 당월 센서 데이터 자동 동기화 (실패 시 로컬 CSV 폴백)
  2. 일별 체감온도 분석 결과(JSON)를 날짜별로 사전 생성 (dist/data/preview_YYYY-MM-DD.json)
  3. 날짜별 공식 엑셀 리포트(.xlsx) 사전 생성 (dist/reports/...)
  4. 메타데이터(dist/data/status.json) 및 프론트엔드(dist/index.html) 배포 패키징
"""

import os
import sys
import json
import shutil
from datetime import datetime, timezone, timedelta
from pathlib import Path
import pandas as pd
import numpy as np

# 한국 표준시 (KST = UTC+9)
KST = timezone(timedelta(hours=9))
def get_kst_now():
    return datetime.now(timezone.utc).astimezone(KST)

# 프로젝트 루트 경로
BASE_DIR = Path(__file__).resolve().parent

# 리포트 엔진 및 동기화 모듈 로드
from report_engine import (
    parse_csv_data,
    get_available_dates,
    analyze_daily_data,
    generate_excel_report,
    COLOR_CONFIG
)
from airdeep_sync import sync_airdeep_data, PROJECT_LATEST_CSV

DIST_DIR = BASE_DIR / "dist"
DATA_DIR = DIST_DIR / "data"
REPORTS_DIR = DIST_DIR / "reports"

def sanitize_json_obj(obj):
    """JSON 직렬화 시 NaN, inf, numpy 타입을 표준 Python 타입으로 안전 변환"""
    if isinstance(obj, dict):
        return {k: sanitize_json_obj(v) for k, v in obj.items()}
    elif isinstance(obj, list):
        return [sanitize_json_obj(v) for v in obj]
    elif isinstance(obj, (np.integer, np.int64, np.int32)):
        return int(obj)
    elif isinstance(obj, (np.floating, np.float64, np.float32)):
        if np.isnan(obj) or np.isinf(obj):
            return None
        return float(obj)
    elif pd.isna(obj):
        return None
    return obj

def get_fallback_csv():
    """로컬에 존재하는 유효한 CSV 파일 탐색 (실제 공장 데이터 최우선)"""
    candidates = [
        PROJECT_LATEST_CSV,
    ]
    # KP_*.csv 실데이터 최우선 탐색
    candidates.extend(sorted(BASE_DIR.glob("KP_*.csv"), reverse=True))
    candidates.extend(sorted(BASE_DIR.glob("KP_*.CSV"), reverse=True))
    # 샘플 데이터는 마지막 후보
    candidates.append(BASE_DIR / "sample_heatindex_data.csv")

    for path in candidates:
        if path.exists() and path.stat().st_size > 1000:
            return path
    return None

def build(skip_sync=False, max_days=31):
    print("=" * 60)
    print(f" [일일 체감온도 정적 웹사이트 빌더 시작] - {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 60)

    # 1. 대상 폴더 초기화 (기존 폴더 유지 및 자동 생성)
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    REPORTS_DIR.mkdir(parents=True, exist_ok=True)

    # GitHub Pages Jekyll 파서 비활성화용 (.nojekyll)
    (DIST_DIR / ".nojekyll").touch()

    # 2. Airdeep 센서 데이터 동기화
    csv_path = None
    sync_success = False
    now_str = get_kst_now().strftime("%Y-%m-%d %H:%M KST")

    if not skip_sync:
        print("[1/4] Airdeep IoT 플랫폼에서 최신 데이터 동기화 시도 중...")
        try:
            res = sync_airdeep_data()
            if res.get("success"):
                csv_path = PROJECT_LATEST_CSV
                sync_success = True
                print(f"  -> Airdeep 동기화 성공! (파일: {res.get('filename')})")
            else:
                print(f"  -> [경고] Airdeep 동기화 실패: {res.get('message')}")
        except Exception as e:
            print(f"  -> [경고] Airdeep 동기화 중 예외 발생: {e}")

    if not csv_path or not csv_path.exists():
        print("[1/4] 로컬 저장된 센서 데이터(폴백) 탐색 중...")
        csv_path = get_fallback_csv()
        if not csv_path:
            raise RuntimeError("사용 가능한 센서 CSV 데이터를 찾을 수 없습니다.")
        print(f"  -> 폴백 데이터 사용: {csv_path.name}")

    # 3. CSV 파싱 및 날짜 목록 추출
    print(f"[2/4] CSV 데이터 파싱 중: {csv_path.name}")
    df = parse_csv_data(str(csv_path))
    if df.empty:
        raise RuntimeError("CSV 파일에 데이터가 없습니다.")

    all_dates = get_available_dates(df)
    if not all_dates:
        raise RuntimeError("유효한 일자 데이터를 추출할 수 없습니다.")

    # 최근 max_days개 일자만 처리 (성능 및 빌드 속도 최적화)
    target_dates = all_dates[:max_days]
    print(f"  -> 총 {len(df):,}행 로드됨 / 대상 일자 {len(target_dates)}개 (전체 {len(all_dates)}일 중 최근 일자)")

    # 4. 일별 분석 JSON 및 엑셀 리포트 일괄 생성
    print("[3/4] 일별 데이터 분석(JSON) 및 엑셀 리포트(.xlsx) 생성 중...")
    for idx, d in enumerate(target_dates, 1):
        print(f"  [{idx}/{len(target_dates)}] 일자 처리 중: {d} ...", end=" ")
        
        # (1) 분석 데이터 JSON
        analysis = analyze_daily_data(df, d)
        preview_data = {
            "success": True,
            "data": analysis,
            "color_config": COLOR_CONFIG
        }
        clean_data = sanitize_json_obj(preview_data)
        
        json_file = DATA_DIR / f"preview_{d}.json"
        with open(json_file, "w", encoding="utf-8") as f:
            json.dump(clean_data, f, ensure_ascii=False, indent=2)

        # (2) 엑셀 리포트 .xlsx
        excel_stream = generate_excel_report(df, d, factory_name="금산공장")
        excel_filename = f"[금산공장]_일일체감온도_현황_{d}.xlsx"
        excel_file = REPORTS_DIR / excel_filename
        with open(excel_file, "wb") as f:
            f.write(excel_stream.getvalue())

        print("완료")

    # (3) 메타데이터 status.json 저장
    filename_desc = f"Airdeep_최신센서데이터 ({now_str} 자동갱신)" if sync_success else f"{csv_path.name} ({now_str} 빌드)"
    status_data = {
        "is_static": True,
        "has_data": True,
        "filename": filename_desc,
        "last_updated": now_str,
        "total_rows": len(df),
        "available_dates": target_dates,
        "default_date": target_dates[0],
        "public_url": "",
        "local_url": ""
    }
    with open(DATA_DIR / "status.json", "w", encoding="utf-8") as f:
        json.dump(status_data, f, ensure_ascii=False, indent=2)

    # 5. 프론트엔드 HTML 패키징 (정적 모드 플래그 주입)
    print("[4/4] 웹 프론트엔드(index.html) 정적 패키징 중...")
    src_html_path = BASE_DIR / "templates" / "index.html"
    with open(src_html_path, "r", encoding="utf-8") as f:
        html_content = f.read()

    # <head> 상단에 IS_STATIC_MODE 플래그 주입
    injection = "<script>window.IS_STATIC_MODE = true;</script>\n"
    if "<head>" in html_content:
        html_content = html_content.replace("<head>", f"<head>\n  {injection}", 1)
    else:
        html_content = injection + html_content

    dist_html_path = DIST_DIR / "index.html"
    with open(dist_html_path, "w", encoding="utf-8") as f:
        f.write(html_content)

    print("=" * 60)
    print(f" [정적 웹사이트 빌드 성공!]")
    print(f" - 산출물 디렉토리: {DIST_DIR.resolve()}")
    print(f" - 생성된 일별 JSON: {len(target_dates)}개")
    print(f" - 생성된 엑셀 리포트: {len(target_dates)}개")
    print(f" - 메타데이터: {DATA_DIR / 'status.json'}")
    print(f" - 웹 엔트리포인트: {dist_html_path}")
    print("=" * 60)

if __name__ == "__main__":
    skip = "--skip-sync" in sys.argv
    build(skip_sync=skip)
