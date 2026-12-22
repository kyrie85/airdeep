"""
Airdeep IoT 웹 플랫폼 자동 동기화 모듈 (airdeep_sync.py)
--------------------------------------------------
기능:
  1. https://iot.airdeep.co.kr/kr/login 자동 접속 및 로그인
  2. 개별리포트 전체 디바이스 데이터 출력 API를 통해 현재 연/월의 체감온도 센서 CSV 자동 다운로드
  3. 지정된 다운로드 폴더(OneDrive/Downloads) 및 프로젝트 작업 폴더에 파일 저장/갱신
"""

import os
import sys
from pathlib import Path
from datetime import datetime
import requests

# 기본 설정 (환경변수가 없으면 기본 계정 및 비밀번호로 자동 로그인)
AIRDEEP_BASE_URL = "https://iot.airdeep.co.kr"
DEFAULT_USERNAME = os.environ.get("AIRDEEP_USER", "KP@airdeep.co.kr")
DEFAULT_PASSWORD = os.environ.get("AIRDEEP_PASS", "hantakpmain1@")

# 프로젝트 기준 디렉토리
BASE_DIR = Path(__file__).resolve().parent

# 사용자가 지정한 OneDrive 다운로드 경로 및 기본 다운로드 경로
CUSTOM_DOWNLOAD_DIRS = [
    Path(r"C:\Users\hanta\OneDrive - HKNC\Download"),
    Path.home() / "Downloads",
]

# 프로젝트 내부 최신 데이터 파일 경로
PROJECT_LATEST_CSV = BASE_DIR / "latest_sensor_data.csv"

def sync_airdeep_data(year=None, month=None, username=None, password=None):
    """
    Airdeep 사이트에 로그인하여 당월(또는 지정 연/월) 전체 디바이스 CSV 데이터를 다운로드하고 로컬에 저장합니다.
    
    Returns:
        dict: {
            "success": bool,
            "filename": str,
            "saved_paths": list[str],
            "total_bytes": int,
            "message": str
        }
    """
    username = username or DEFAULT_USERNAME
    password = password or DEFAULT_PASSWORD
    
    if not password:
        return {
            "success": False,
            "filename": "",
            "saved_paths": [],
            "total_bytes": 0,
            "message": "Airdeep 비밀번호가 설정되지 않아 로컬 저장된 센서 데이터를 사용합니다."
        }
    
    now = datetime.now()
    year_str = str(year) if year else str(now.year)
    month_str = f"{int(month):02d}" if month else f"{now.month:02d}"
    expected_filename = f"KP_{year_str}{month_str}.CSV"

    print(f"==================================================")
    print(f" [Airdeep 데이터 자동 동기화 시작]")
    print(f" - 계정: {username}")
    print(f" - 대상 기간: {year_str}년 {month_str}월")
    print(f"==================================================")

    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "Referer": f"{AIRDEEP_BASE_URL}/kr/login"
    })

    try:
        # 1. 로그인 페이지 접속
        print(" [1/3] 로그인 페이지 접속 중...")
        r_login_page = session.get(f"{AIRDEEP_BASE_URL}/kr/login", timeout=15)
        if r_login_page.status_code != 200:
            raise RuntimeError(f"로그인 페이지 접속 실패 (HTTP {r_login_page.status_code})")

        # 2. 로그인 수행
        print(" [2/3] 사용자 인증 및 로그인 진행 중...")
        login_payload = {
            "username": username,
            "password": password,
            "country": ""
        }
        r_login = session.post(f"{AIRDEEP_BASE_URL}/lgn", data=login_payload, timeout=15)
        
        # 로그인 실패 검증
        if "errorText" in r_login.text and "display:none" not in r_login.text:
            raise RuntimeError("로그인 실패: 아이디 또는 비밀번호를 확인해주세요.")

        # 3. CSV 데이터 다운로드 요청 (리포트 -> 개별리포트 -> getMonthData)
        print(f" [3/3] 전체 디바이스 데이터({year_str}년 {month_str}월) 다운로드 요청 중... (수초 소요)")
        session.headers.update({
            "Referer": f"{AIRDEEP_BASE_URL}/kr/reportMgt/individualReport"
        })

        download_payload = {
            "year": year_str,
            "month": month_str,
            "lang": "kr"
        }
        r_csv = session.post(
            f"{AIRDEEP_BASE_URL}/device/getMonthData",
            json=download_payload,
            stream=True,
            timeout=60
        )

        if r_csv.status_code != 200:
            raise RuntimeError(f"데이터 다운로드 실패 (HTTP {r_csv.status_code})")

        content_disp = r_csv.headers.get("Content-Disposition", "")
        actual_filename = expected_filename
        if "filename=" in content_disp:
            raw_fn = content_disp.split("filename=")[1].replace('"', '').strip()
            if raw_fn:
                actual_filename = raw_fn

        csv_bytes = r_csv.content
        if len(csv_bytes) < 100 or b"DeviceId" not in csv_bytes[:200]:
            raise RuntimeError("다운로드된 내용이 유효한 CSV 센서 데이터 형식이 아닙니다.")

        # 4. 다중 경로에 파일 저장
        saved_paths = []

        # (1) 프로젝트 내부 최신 데이터 파일 (latest_sensor_data.csv)
        PROJECT_LATEST_CSV.write_bytes(csv_bytes)
        saved_paths.append(str(PROJECT_LATEST_CSV))

        # (2) 프로젝트 내부 원본 명칭 파일 (예: KP_202612.csv)
        project_named_csv = BASE_DIR / actual_filename
        project_named_csv.write_bytes(csv_bytes)
        saved_paths.append(str(project_named_csv))

        # (3) 사용자의 Download 폴더 (OneDrive 폴더 및 로컬 Downloads)
        for target_dir in CUSTOM_DOWNLOAD_DIRS:
            try:
                if target_dir.exists():
                    out_path = target_dir / actual_filename
                    out_path.write_bytes(csv_bytes)
                    saved_paths.append(str(out_path))
            except Exception as ex:
                print(f"  * 다운로드 폴더({target_dir}) 저장 중 건너뜀: {ex}")

        file_size_mb = len(csv_bytes) / (1024 * 1024)
        msg = f"성공적으로 최신 데이터를 다운로드했습니다. (파일명: {actual_filename}, 크기: {file_size_mb:.1f}MB)"
        print(f"==================================================")
        print(f" [동기화 완료] {msg}")
        for p in saved_paths:
            print(f"  -> 저장됨: {p}")
        print(f"==================================================")

        return {
            "success": True,
            "filename": actual_filename,
            "saved_paths": saved_paths,
            "total_bytes": len(csv_bytes),
            "message": msg
        }

    except Exception as e:
        err_msg = f"Airdeep 데이터 동기화 중 오류 발생: {str(e)}"
        print(f" [오류] {err_msg}", file=sys.stderr)
        return {
            "success": False,
            "filename": expected_filename,
            "saved_paths": [],
            "total_bytes": 0,
            "message": err_msg
        }

if __name__ == "__main__":
    result = sync_airdeep_data()
    if not result["success"]:
        sys.exit(1)
    sys.exit(0)
