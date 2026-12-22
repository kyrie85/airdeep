"""
모바일 외부 접속 터널 관리 모듈 (tunnel_manager.py)
---------------------------------------------------
1. ngrok 지원: 사용자 무료 Authtoken 기반 영구 고정 도메인(Fixed URL) 제공
2. Cloudflare 지원: Cloudflare Named Tunnel Token 또는 Quick Tunnel(http2) 지원
3. Error 1033 및 연결 끊김 방지 자동 클린업 & 생존 감시
"""

import os
import sys
import subprocess
import re
import time
import atexit
import threading
import urllib.request
import json
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
CLOUDFLARED_EXE = BASE_DIR / "cloudflared.exe"
CLOUDFLARED_URL = "https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe"
TUNNEL_URL_FILE = BASE_DIR / "tunnel_url.txt"
TUNNEL_LOG_FILE = BASE_DIR / "tunnel.log"
CONFIG_FILE = BASE_DIR / "tunnel_config.json"

_tunnel_proc = None
_public_url = None
_is_ngrok = False
_url_event = threading.Event()

def load_config():
    if CONFIG_FILE.exists():
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def ensure_cloudflared():
    if CLOUDFLARED_EXE.exists() and CLOUDFLARED_EXE.stat().st_size > 10 * 1024 * 1024:
        return True
        
    print("[*] 외부 모바일 접속 도구(cloudflared) 다운로드 중... (최초 1회)")
    try:
        req = urllib.request.Request(CLOUDFLARED_URL, headers={'User-Agent': 'Mozilla/5.0'})
        with urllib.request.urlopen(req, timeout=60) as resp, open(CLOUDFLARED_EXE, "wb") as f:
            while True:
                chunk = resp.read(1024 * 1024)
                if not chunk:
                    break
                f.write(chunk)
        print("[*] cloudflared 다운로드 완료!")
        return True
    except Exception as e:
        print(f"[!] cloudflared 다운로드 실패: {e}")
        return False

def _cleanup_tunnel():
    global _tunnel_proc, _public_url, _is_ngrok
    if _is_ngrok:
        try:
            from pyngrok import ngrok
            ngrok.kill()
        except Exception:
            pass

    if _tunnel_proc and _tunnel_proc.poll() is None:
        try:
            _tunnel_proc.terminate()
            _tunnel_proc.wait(timeout=2)
        except Exception:
            try:
                _tunnel_proc.kill()
            except Exception:
                pass

    _public_url = None
    if TUNNEL_URL_FILE.exists():
        try:
            TUNNEL_URL_FILE.unlink()
        except Exception:
            pass

atexit.register(_cleanup_tunnel)

def is_tunnel_alive():
    global _tunnel_proc, _is_ngrok
    if _is_ngrok:
        try:
            from pyngrok import ngrok
            return len(ngrok.get_tunnels()) > 0
        except Exception:
            return False
    if _tunnel_proc and _tunnel_proc.poll() is None:
        return True
    return False

def _pipe_reader(proc, is_token_mode):
    global _public_url
    try:
        with open(TUNNEL_LOG_FILE, "w", encoding="utf-8", errors="ignore") as log_f:
            while True:
                line = proc.stderr.readline()
                if not line:
                    if proc.poll() is not None:
                        break
                    time.sleep(0.1)
                    continue

                log_f.write(line)
                log_f.flush()

                if not is_token_mode and not _public_url:
                    match = re.search(r"(https://[a-zA-Z0-9-]+\.trycloudflare\.com)", line)
                    if match:
                        _public_url = match.group(1)
                        try:
                            TUNNEL_URL_FILE.write_text(_public_url, encoding="utf-8")
                        except Exception:
                            pass
                        _url_event.set()
                        
                elif is_token_mode and not _public_url:
                    if "Registered tunnel connection" in line:
                        _public_url = "https://[Cloudflare_고정도메인]"
                        _url_event.set()
    except Exception:
        pass

def start_tunnel_process(port=5000, timeout=30):
    global _tunnel_proc, _public_url, _is_ngrok
    _cleanup_tunnel()
    _url_event.clear()

    config = load_config()
    ngrok_token = config.get("NGROK_AUTHTOKEN", "").strip()
    provider = config.get("PROVIDER", "ngrok" if ngrok_token else "cloudflare").lower()

    # 1. ngrok 고정 도메인 우선 실행
    if provider == "ngrok" and ngrok_token:
        try:
            print("[*] ngrok 영구 고정 도메인 터널을 시작합니다...")
            from pyngrok import ngrok
            try:
                ngrok.kill()
            except Exception:
                pass

            try:
                ngrok.set_auth_token(ngrok_token)
            except Exception:
                pass

            tun = ngrok.connect(port)
            _public_url = tun.public_url
            _is_ngrok = True
            try:
                TUNNEL_URL_FILE.write_text(_public_url, encoding="utf-8")
            except Exception:
                pass
            _url_event.set()
            print(f"[*] [ngrok 성공] 영구 고정 모바일 링크 생성됨 👉 {_public_url}")
            return _public_url
        except Exception as e:
            print(f"[!] ngrok 실행 중 오류 발생: {e}. Cloudflare로 전환합니다.")
            _is_ngrok = False

    # 2. Cloudflare 터널 실행 (Named Token 또는 임시 퀵터널)
    if not ensure_cloudflared():
        return None

    try:
        cf_token = config.get("CF_TUNNEL_TOKEN", "").strip()
        is_token_mode = bool(cf_token)
        
        cmd = [str(CLOUDFLARED_EXE), "tunnel", "--protocol", "http2"]
        if is_token_mode:
            print("[*] Cloudflare 고정 토큰 모드로 기동합니다.")
            cmd.extend(["run", "--token", cf_token])
        else:
            print("[*] Cloudflare 퀵터널 모드로 기동합니다.")
            cmd.extend(["--url", f"http://127.0.0.1:{port}"])

        _tunnel_proc = subprocess.Popen(
            cmd,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="ignore"
        )

        reader_thread = threading.Thread(target=_pipe_reader, args=(_tunnel_proc, is_token_mode), daemon=True)
        reader_thread.start()

        if _url_event.wait(timeout=timeout):
            return _public_url

    except Exception as e:
        print(f"[!] Cloudflare 터널 생성 오류: {e}")

    return None

def start_tunnel_background(port=5000):
    thread = threading.Thread(target=start_tunnel_process, args=(port,), daemon=True)
    thread.start()
    return thread

def get_public_url():
    """살아있는 터널의 URL만 안전하게 반환합니다."""
    global _public_url
    if not is_tunnel_alive():
        _public_url = None
        return None
    return _public_url

if __name__ == "__main__":
    print("Testing tunnel_manager with ngrok...")
    url = start_tunnel_process(5000)
    if url:
        print(f"\n==================================================")
        print(f" [모바일 영구 고정 접속 주소]")
        print(f" 👉 {url}")
        print(f"==================================================")
        try:
            print("Running for 5 seconds to test stability...")
            time.sleep(5)
            print("Test finished cleanly.")
        except KeyboardInterrupt:
            pass
    else:
        print("터널 생성 실패")
