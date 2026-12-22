"""
일일 체감온도 웹 대시보드 서버 (app.py)
"""

import os
import sys
import io
import time
import threading
import urllib.parse
from flask import Flask, render_template, request, jsonify, send_file
import pandas as pd
from report_engine import (
    parse_csv_data,
    get_available_dates,
    analyze_daily_data,
    generate_excel_report,
    COLOR_CONFIG
)
from airdeep_sync import sync_airdeep_data, PROJECT_LATEST_CSV
from tunnel_manager import start_tunnel_background, get_public_url

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 150 * 1024 * 1024  # 최대 150MB 지원 (한달 19만행 거뜬히 지원)

@app.after_request
def add_custom_headers(response):
    response.headers["ngrok-skip-browser-warning"] = "true"
    return response

# 현재 메모리에 보관 중인 최신 데이터프레임 캐시
CURRENT_DF = None
CURRENT_FILENAME = ""

# 기본 샘플 파일 경로
DEFAULT_SAMPLE_PATH = os.path.join(os.path.dirname(__file__), "sample_heatindex_data.csv")

def init_default_data():
    """서버 기동 시 로컬에 저장된 최신 Airdeep 센서 데이터를 메모리에 자동 로드합니다."""
    global CURRENT_DF, CURRENT_FILENAME
    target_path = str(PROJECT_LATEST_CSV)
    if os.path.exists(target_path) and os.path.getsize(target_path) > 1000:
        try:
            print(f"[*] 최신 Airdeep 센서 데이터 자동 로드 중: {target_path}")
            df = parse_csv_data(target_path)
            if not df.empty:
                CURRENT_DF = df
                CURRENT_FILENAME = "Airdeep_최신센서데이터 (자동연동)"
                print(f"[*] 자동 로드 완료: 총 {len(CURRENT_DF):,}행 로드됨")
                return
        except Exception as e:
            print(f"[!] 초기 데이터 로드 중 오류 발생: {e}")

# 모듈 로드 시 또는 서버 기동 시 초기 데이터 로드
init_default_data()

def auto_sync_worker():
    """10분 주기로 Airdeep 데이터를 자동 동기화하는 백그라운드 작업"""
    while True:
        time.sleep(600)  # 10분 대기
        try:
            print("\n[*] (백그라운드) Airdeep 최신 센서 데이터 자동 갱신 중...")
            res = sync_airdeep_data()
            if res.get("success"):
                global CURRENT_DF, CURRENT_FILENAME
                CURRENT_DF = parse_csv_data(str(PROJECT_LATEST_CSV))
                CURRENT_FILENAME = f"{res['filename']} (Airdeep 10분 자동연동)"
                print(f"[*] (백그라운드) 갱신 완료! (총 {len(CURRENT_DF):,}행)\n")
            else:
                print(f"[!] (백그라운드) 갱신 실패: {res.get('message')}\n")
        except Exception as e:
            print(f"[!] (백그라운드) 갱신 중 오류: {e}\n")

# 백그라운드 자동 갱신 스레드 시작
threading.Thread(target=auto_sync_worker, daemon=True).start()

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/api/status", methods=["GET"])
def get_status():
    global CURRENT_DF, CURRENT_FILENAME
    public_url = get_public_url()
    local_ip = get_local_ip()
    local_url = f"http://{local_ip}:5000" if local_ip != "127.0.0.1" else None

    if CURRENT_DF is None or CURRENT_DF.empty:
        return jsonify({
            "has_data": False,
            "public_url": public_url,
            "local_url": local_url
        })
        
    dates = get_available_dates(CURRENT_DF)
    return jsonify({
        "has_data": True,
        "filename": CURRENT_FILENAME,
        "total_rows": len(CURRENT_DF),
        "available_dates": dates,
        "default_date": dates[0] if dates else "",
        "public_url": public_url,
        "local_url": local_url
    })

@app.route("/api/sync_airdeep", methods=["POST"])
def api_sync_airdeep():
    """웹 화면에서 버튼 클릭 시 Airdeep 최신 데이터를 즉시 동기화하고 캐시를 갱신합니다."""
    global CURRENT_DF, CURRENT_FILENAME
    try:
        result = sync_airdeep_data()
        if not result["success"]:
            return jsonify({"error": result["message"]}), 500
            
        target_path = str(PROJECT_LATEST_CSV)
        CURRENT_DF = parse_csv_data(target_path)
        CURRENT_FILENAME = f"{result['filename']} (Airdeep 자동연동)"
        dates = get_available_dates(CURRENT_DF)
        
        return jsonify({
            "success": True,
            "filename": CURRENT_FILENAME,
            "total_rows": len(CURRENT_DF),
            "available_dates": dates,
            "default_date": dates[0] if dates else "",
            "message": result["message"]
        })
    except Exception as e:
        return jsonify({"error": f"동기화 처리 실패: {str(e)}"}), 500

@app.route("/api/upload", methods=["POST"])
def upload_data():
    global CURRENT_DF, CURRENT_FILENAME
    try:
        if "file" in request.files:
            file = request.files["file"]
            if file.filename == "":
                return jsonify({"error": "선택된 파일이 없습니다."}), 400
            CURRENT_FILENAME = file.filename
            content = file.read()
            df = parse_csv_data(content)
        elif request.is_json and "csv_text" in request.json:
            csv_text = request.json["csv_text"]
            CURRENT_FILENAME = "직접_입력_데이터.csv"
            df = parse_csv_data(csv_text)
        else:
            return jsonify({"error": "CSV 파일이나 데이터가 전송되지 않았습니다."}), 400
            
        CURRENT_DF = df
        dates = get_available_dates(CURRENT_DF)
        
        if not dates:
            return jsonify({"error": "데이터에서 유효한 일자를 추출할 수 없습니다."}), 400
            
        return jsonify({
            "success": True,
            "filename": CURRENT_FILENAME,
            "total_rows": len(CURRENT_DF),
            "available_dates": dates,
            "default_date": dates[0]
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 400

@app.route("/api/load_sample", methods=["POST"])
def load_sample():
    global CURRENT_DF, CURRENT_FILENAME
    try:
        if not os.path.exists(DEFAULT_SAMPLE_PATH):
            from sample_data_generator import generate_sample_csv
            generate_sample_csv(DEFAULT_SAMPLE_PATH)
            
        CURRENT_DF = parse_csv_data(DEFAULT_SAMPLE_PATH)
        CURRENT_FILENAME = "금산공장_표준센서샘플.csv"
        dates = get_available_dates(CURRENT_DF)
        
        return jsonify({
            "success": True,
            "filename": CURRENT_FILENAME,
            "total_rows": len(CURRENT_DF),
            "available_dates": dates,
            "default_date": dates[0]
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 400

@app.route("/api/preview", methods=["GET"])
def get_preview():
    global CURRENT_DF
    if CURRENT_DF is None or CURRENT_DF.empty:
        return jsonify({"error": "업로드된 데이터가 없습니다."}), 400
        
    date = request.args.get("date")
    dates = get_available_dates(CURRENT_DF)
    if not date or date not in dates:
        date = dates[0]
        
    try:
        analysis = analyze_daily_data(CURRENT_DF, date)
        return jsonify({
            "success": True,
            "data": analysis,
            "color_config": COLOR_CONFIG
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 400

@app.route("/api/download", methods=["GET"])
def download_excel():
    global CURRENT_DF
    if CURRENT_DF is None or CURRENT_DF.empty:
        return "데이터가 업로드되지 않았습니다.", 400
        
    date = request.args.get("date")
    factory = request.args.get("factory", "금산공장")
    dates = get_available_dates(CURRENT_DF)
    
    if not date or date not in dates:
        date = dates[0]
        
    try:
        excel_bytes = generate_excel_report(CURRENT_DF, date, factory_name=factory)
        filename = f"[{factory}]_일일체감온도_현황_{date}.xlsx"
        
        encoded_filename = urllib.parse.quote(filename)
        
        response = send_file(
            excel_bytes,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=filename
        )
        response.headers["Content-Disposition"] = f"attachment; filename*=UTF-8''{encoded_filename}"
        return response
    except Exception as e:
        return f"엑셀 리포트 생성 오류: {str(e)}", 500

def get_local_ip():
    """사내 네트워크에서 다른 사람이 접속할 수 있는 현재 PC의 IP 주소를 반환합니다."""
    try:
        import socket
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "127.0.0.1"

if __name__ == "__main__":
    import time
    port = 5000
    local_ip = get_local_ip()

    # 외부 모바일/재택 접속용 Cloudflare 보안 터널 기동
    print("[*] 외부 모바일(LTE/5G) 접속용 보안 터널을 연결하는 중입니다...")
    start_tunnel_background(port=port)

    # 터널 URL 획득 대기 (최대 4초)
    pub_url = None
    for _ in range(8):
        pub_url = get_public_url()
        if pub_url:
            break
        time.sleep(0.5)

    print(f"==============================================================================")
    print(f"  [금산공장] 일일 체감온도 대시보드 서버 가동 완료!")
    print(f"==============================================================================")
    print(f"  1. [내 노트북 전용 접속]     👉 http://127.0.0.1:{port}")
    if local_ip != "127.0.0.1":
        print(f"  2. [사내 Wi-Fi/LAN 동료 접속] 👉 http://{local_ip}:{port}")
    if pub_url:
        print(f"  3. [📱 외부/스마트폰(LTE) 접속]👉 {pub_url}")
        print(f"     ※ 스마트폰으로 보시려면 이 검은색 창을 끄지 마시고 켜두셔야 합니다!")
        print(f"     ※ 대시보드 우측 상단의 [📱 외부 모바일 링크 복사] 버튼을 눌러 카톡으로 공유하세요.")
    else:
        print(f"  3. [📱 외부/스마트폰(LTE) 접속]👉 터널 연결 진행 중 (대시보드 화면에서 확인 가능)")
    print(f"==============================================================================")
    print(f"  * 서버를 종료하려면 이 창에서 [Ctrl + C]를 누르세요.")
    print(f"==============================================================================")
    app.run(host="0.0.0.0", port=port, debug=False)
