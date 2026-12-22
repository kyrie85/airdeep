@echo off
chcp 65001 > nul
title [금산공장] 일일 체감온도 자동화 대시보드 (ver.2 - 클라우드 & 로컬 통합)

echo ==============================================================================
echo   [금산공장] Airdeep 센서 연동 일일 체감온도 대시보드 (ver.2)
echo   - 24시간 상시 클라우드 모바일 웹 & 사내 로컬 통합 지원
echo ==============================================================================
echo.

:: 1. 파이썬(Python) 설치 여부 검사
where python >nul 2>&1
if %ERRORLEVEL% NEQ 0 (
    echo [오류] PC에 Python이 설치되어 있지 않거나 환경변수 PATH에 등록되지 않았습니다.
    echo.
    echo 1. https://www.python.org/downloads/ 에서 Python 최신 버전을 설치해주세요.
    echo 2. 설치 시 반드시 맨 아래 [Add python.exe to PATH] 체크박스를 체크해야 합니다.
    echo.
    echo 설치 후 이 프로그램을 다시 실행해주세요.
    echo ==============================================================================
    pause
    exit /b 1
)

:: 2. 필수 라이브러리 자동 확인 및 설치
echo  [*] 실행 환경 및 필수 라이브러리를 확인하는 중입니다...
python -c "import flask, pandas, openpyxl, requests" >nul 2>&1
if %ERRORLEVEL% NEQ 0 (
    echo  [*] 처음 실행되어 필요한 라이브러리를 자동 설치합니다. (최초 1회, 약 10~20초 소요)
    python -m pip install -r requirements.txt --quiet
)

:: 3. 사내 공유 IP 확인
for /f "tokens=*" %%i in ('python -c "import socket; s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM); s.connect(('8.8.8.8', 80)); print(s.getsockname()[0]); s.close()" 2^>nul') do set LOCAL_IP=%%i
if "%LOCAL_IP%"=="" set LOCAL_IP=127.0.0.1

:: 4. Airdeep 최신 센서 데이터 자동 동기화
echo.
echo  [1/3] Airdeep IoT 본사 사이트에서 당월 최신 센서 데이터를 동기화합니다...
echo        - 사이트: https://iot.airdeep.co.kr
echo        - 계정: KP@airdeep.co.kr
echo.

python airdeep_sync.py

if %ERRORLEVEL% EQU 0 (
    echo.
    echo  ▶ [성공] 최신 센서 데이터가 정상적으로 다운로드 및 반영되었습니다.
) else (
    echo.
    echo  ※ [안내] 실시간 동기화 실패 시 기존 로컬 데이터로 안전하게 이어집니다.
)

:: 5. 정적 대시보드 및 엑셀 리포트 일괄 사전 빌드 (ver.2 신규 기능)
echo.
echo  [2/3] 일별 분석 데이터(JSON) 및 공식 엑셀 리포트(.xlsx)를 일괄 생성합니다...
python build_static.py --skip-sync

echo.
echo ==============================================================================
echo  [3/3] 대시보드 웹 서버를 가동합니다.
echo.
echo  📱 [1] 모바일 24시간 상시 주소 (노트북 종료 무관):
echo         👉 https://kyrie85.github.io/airdeep/
echo.
echo  🏢 [2] 사내 PC 로컬 접속 주소:
echo         👉 http://127.0.0.1:5000 (현재 노트북)
echo         👉 http://%LOCAL_IP%:5000 (사내망 동료 PC)
echo ==============================================================================
echo.

start "" "http://127.0.0.1:5000"
python app.py

pause
