# -*- coding: utf-8 -*-
# /// script
# requires-python = ">=3.10"
# dependencies = ["pykrx==1.2.10", "pandas>=2.2,<3", "numpy>=2,<3", "pynacl>=1.5,<2", "cryptography>=42,<48"]
# ///
# (부품 버전은 지금 잘 되는 범위로 고정했다. 새 판이 나와 갑자기 깨지지 않게. 올릴 때는 시험한 뒤 범위를 바꾼다.)
"""
국내주식 조건 검색기 - 데이터 수집 스크립트
============================================

KOSPI·KOSDAQ 전종목의 가치·기술·수급 지표를 계산해 CSV 파일 하나로 저장합니다.
만들어진 CSV를 '국내주식 조건 검색기' 웹페이지에 올리면 조건 검색을 할 수 있습니다.

가장 쉬운 사용법
  '주식검색기_설치.bat' 하나를 더블클릭하면 설치부터 첫 데이터 수집까지 끝납니다.
  - 파이썬 설치 필요 없음, 입력할 것은 KRX 아이디·비밀번호뿐입니다.
  - 설치 위치: %LOCALAPPDATA%\\StockScreener
  - 바탕화면 '오늘의 추천 종목'으로 검색기를 열고, 평일 장중 매시·15:40·20:30에 자동으로 데이터를 받습니다.
  - 삭제: 시작 메뉴 > 주식검색기 > 주식검색기 삭제

준비
  1) (bat 없이 직접 실행할 때만) 파이썬 3.10 이상과 pip install pykrx pandas numpy
  2) KRX 정보데이터시스템(data.krx.co.kr) 회원 아이디 (무료 가입)
     - pykrx 1.2.x부터 KRX 로그인이 필요합니다.
     - 처음 실행 때 한 번 입력하면 같은 폴더의 krx_login.txt에 보관합니다.

직접 실행
  python krx_screener_data.py                 # 가장 최근 영업일 기준
  python krx_screener_data.py --date 20261127 # 기준일 지정
  python krx_screener_data.py --days 260      # 가격 이력 길이(영업일), 기본 260
  python krx_screener_data.py --no-open       # 브라우저를 열지 않음
  python krx_screener_data.py --auto          # 자동 수집용(창·질문 없이 실행, 기록은 자동수집_기록.txt)

결과
  검색기.html            오늘 데이터가 들어간 검색기 (더블클릭하면 열림)
  screener_YYYYMMDD.csv  같은 데이터의 CSV (엑셀용, 온라인 검색기에 올릴 수도 있음)
  krx_cache/ 폴더에 일별 시세를 저장해 두므로 다음 실행부터는 새 날짜만 받아 빠릅니다.

주의
  - KRX 서버에 과도한 요청을 보내지 않도록 요청 사이에 쉬는 시간을 둡니다.
    첫 실행은 260영업일 기준 약 3~6분 걸립니다.
  - 계산 결과는 참고용이며 투자 판단의 책임은 본인에게 있습니다.
"""

import argparse
import datetime as dt
import getpass
import json
import os
import sys
import time
import webbrowser
from pathlib import Path

import numpy as np
import pandas as pd

if sys.platform != "win32":  # 서버(리눅스)는 시간대가 UTC인 경우가 많다. 장 시간·날짜 계산은 모두 한국 시간 기준
    os.environ["TZ"] = "Asia/Seoul"
    time.tzset()

VERSION = "1.28.0"  # 설치 파일 이름과 검색기 화면에 표시되는 버전
SLEEP = 0.35  # 요청 간 대기(초)
HERE = Path(__file__).resolve().parent
CACHE = HERE / "krx_cache"
LOGIN_FILE = HERE / "krx_login.txt"   # 예전 버전(암호화 안 됨). 있으면 암호화 파일로 옮기고 지운다
LOGIN_DAT = HERE / "krx_login.dat"    # Windows 계정으로 암호화한 로그인 정보
MOBILE_DAT = HERE / "mobile.dat"      # 휴대폰 보기(GitHub Pages) 설정, 암호화
SERVER_CFG = HERE / "server.json"     # PC에만 있음: 수집을 맡은 클라우드 서버 주소(비밀 아님)
SERVER_KEY = HERE / "server_key.pem"  # PC에만 있음: 서버 접속 키(오라클에서 받은 개인 키 복사본)
EOK = 1e8  # 억원


# ---------------------------------------------------------------- 로그인 ----
ACT = "--actions" in sys.argv  # (GitHub 서버) PC 대신 도는 예약 실행 안(출력은 GitHub 실행 기록으로)
AUTO = "--auto" in sys.argv or "--night" in sys.argv or ACT  # 창·질문 없이 실행(기록은 자동수집_기록.txt)
TASK_NAME = "주식검색기 자동 수집"
NIGHT_TASK = "주식검색기 야간선물"  # 화~토 06:10에 지난밤 야간선물 마감 값만 받는다(KRX는 야간 시세를 장이 끝난 뒤 올림)
# 아침 7:30(야간선물 마감 후), 9:10(개장 직후), 장중 9:30~15:00 30분마다, 15:40(장 마감 직후), 20:30(애프터마켓 종료 후 최종) = 하루 16번
# (v1.18까지는 장중 10분마다 42번. 추천·점수·수급은 하루 단위 지표라 30분이면 충분하고, KRX 요청과 서버 부하가 줄어든다)
TASK_TIMES = ["07:30", "09:10"] + [f"{h:02d}:{m:02d}" for h in range(9, 16) for m in (0, 30) if 930 <= h * 100 + m <= 1500] + ["15:40", "20:30"]
LOCK_FILE = HERE / ".running"

LOG_FILE = HERE / "자동수집_기록.txt"
LOG_MAX = 2_000_000  # 기록 파일이 2MB를 넘으면 최근 500KB만 남긴다


def trim_log():
    try:
        if LOG_FILE.exists() and LOG_FILE.stat().st_size > LOG_MAX:
            data = LOG_FILE.read_bytes()[-500_000:]
            cut = data.find(b"\n=====")
            LOG_FILE.write_bytes(data[cut + 1:] if cut >= 0 else data)
    except OSError:
        pass


if AUTO and not ACT:  # 자동 수집은 창이 숨겨져 있으므로 출력을 기록 파일로 보낸다
    trim_log()
    _log = open(LOG_FILE, "a", encoding="utf-8")
    sys.stdout = sys.stderr = _log
    print(f"\n===== {dt.datetime.now():%Y-%m-%d %H:%M} 자동 수집 =====")


# ------------------------------------------------------- 바로 가기·자동 수집(Windows) ----
DESKTOP_LINKS = ("오늘의 추천 종목", "추천 종목 새로 받기")
MENU_FOLDER = "주식검색기"


def ps(command):
    """PowerShell 명령 실행. 성공하면 True."""
    import subprocess
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", command],
                       capture_output=True, text=True)
    if r.returncode != 0:
        print("  [경고]", (r.stderr or r.stdout).strip()[:300])
    return r.returncode == 0


def ps_out(command):
    """PowerShell 명령 결과 글자."""
    import subprocess
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", command],
                           capture_output=True, text=True, timeout=60)
        return (r.stdout or r.stderr or "").strip()
    except Exception as e:
        return f"(실행 실패: {e})"


def q(path):
    """PowerShell 작은따옴표 문자열."""
    return "'" + str(path).replace("'", "''") + "'"


def make_shortcut(folder_ps, name, target):
    """folder_ps: 바로 가기를 둘 폴더를 돌려주는 PowerShell 식."""
    return ps(f"$d={folder_ps};New-Item -ItemType Directory -Force -Path $d | Out-Null;"
              f"$s=(New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $d {q(name + '.lnk')}));"
              f"$s.TargetPath={q(target)};$s.WorkingDirectory={q(HERE)};$s.Save()")


def register_main_task():
    uv = HERE / "uv" / "uv.exe"
    if uv.exists():  # 창을 숨기고 실행
        exe = "powershell.exe"
        arg = ("-NoProfile -WindowStyle Hidden -Command "
               "\"& .\\uv\\uv.exe run --python 3.12 krx_screener_data.py --auto\"")
    else:
        exe, arg = sys.executable, "krx_screener_data.py --auto"
    # 이미 같은 일정·명령으로 등록돼 있으면 다시 등록하지 않는다(다시 등록하면 돌고 있던 자동 수집이 끊긴다)
    # 밤에 PC를 끄면 06:10·07:30 같은 예약이 그냥 지나간다. 그래서 Windows에 로그인하고 5분 뒤 한 번 더 돌린다(놓친 수집 따라잡기).
    return ps(f"$o=Get-ScheduledTask -TaskName {q(TASK_NAME)} -ErrorAction SilentlyContinue;"
              f"if($o -and $o.Triggers.Count -eq {len(TASK_TIMES) + 1} -and $o.Actions[0].Arguments -eq {q(arg)}){{exit 0}};"
              f"if($o -and $o.State -eq 'Running'){{exit 0}};"  # 돌고 있는 수집을 끊지 않는다(다음 설치 때 반영)
              f"$a=New-ScheduledTaskAction -Execute {q(exe)} -Argument {q(arg)} -WorkingDirectory {q(HERE)};"
              "$t=@(" + ",".join(f"(New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At {q(t)})" for t in TASK_TIMES) + ");"
              "$s=New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Hours 1);"
              "try{$l=New-ScheduledTaskTrigger -AtLogOn -User ($env:USERDOMAIN+'\\'+$env:USERNAME);$l.Delay='PT5M';"
              f"Register-ScheduledTask -TaskName {q(TASK_NAME)} -Action $a -Trigger ($t+$l) -Settings $s -Force -ErrorAction Stop | Out-Null}}"
              f"catch{{Register-ScheduledTask -TaskName {q(TASK_NAME)} -Action $a -Trigger $t -Settings $s -Force | Out-Null}}")



def register_night_task():
    """KRX는 야간선물 시세를 장이 끝난 뒤(다음 날) 올린다. 그래서 화~토 06:10에 한 번만 지난밤 마감 값을 받는다."""
    uv = HERE / "uv" / "uv.exe"
    if uv.exists():
        exe = "powershell.exe"
        arg = ("-NoProfile -WindowStyle Hidden -Command "
               "\"& .\\uv\\uv.exe run --python 3.12 krx_screener_data.py --night\"")
    else:
        exe, arg = sys.executable, "krx_screener_data.py --night"
    return ps(f"$o=Get-ScheduledTask -TaskName {q(NIGHT_TASK)} -ErrorAction SilentlyContinue;"
              f"if($o -and $o.Actions[0].Arguments -eq {q(arg)} -and $o.Triggers.Count -eq 1 -and -not $o.Triggers[0].Repetition.Interval -and $o.Triggers[0].StartBoundary -like '*T06:10:00*'){{exit 0}};"
              f"$a=New-ScheduledTaskAction -Execute {q(exe)} -Argument {q(arg)} -WorkingDirectory {q(HERE)};"
              "$t=New-ScheduledTaskTrigger -Weekly -DaysOfWeek Tuesday,Wednesday,Thursday,Friday,Saturday -At '06:10';"
              "$s=New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Minutes 10);"
              f"Register-ScheduledTask -TaskName {q(NIGHT_TASK)} -Action $a -Trigger $t -Settings $s -Force | Out-Null")

def register_task():
    ok = register_main_task()
    if not register_night_task():
        print("  [참고] 야간선물 수집 일정을 만들지 못했습니다(낮 수집에는 영향 없음).")
    return ok

PROTO_KEY = "HKCU:\\Software\\Classes\\stockscreener"


def register_protocol():
    """검색기 화면의 [새로 받기] 버튼(stockscreener:// 링크)이 run_screener.bat을 실행하도록 등록(관리자 권한 불필요)."""
    bat = HERE / "run_screener.bat"
    comspec = os.environ.get("ComSpec", r"C:\Windows\System32\cmd.exe")
    cmd = f'"{comspec}" /c ""{bat}" --no-open"'
    return ps(f"$k={q(PROTO_KEY)};New-Item -Path $k -Force | Out-Null;"
              "Set-ItemProperty -Path $k -Name '(default)' -Value 'URL:StockScreener';"
              "New-ItemProperty -Path $k -Name 'URL Protocol' -Value '' -PropertyType String -Force | Out-Null;"
              "$c=Join-Path $k 'shell\\open\\command';New-Item -Path $c -Force | Out-Null;"
              f"Set-ItemProperty -Path $c -Name '(default)' -Value {q(cmd)}")


def first_run_setup(page):
    """설치 직후 한 번: 바탕화면·시작 메뉴 바로 가기와 평일 자동 수집을 만든다. 질문 없음."""
    marker = HERE / ".setup_done"
    if marker.exists():
        return
    print("\n설치를 마무리합니다.")
    desk = "[Environment]::GetFolderPath('Desktop')"
    menu = f"(Join-Path ([Environment]::GetFolderPath('Programs')) {q(MENU_FOLDER)})"
    bat, unbat = HERE / "run_screener.bat", HERE / "uninstall.bat"
    ok = make_shortcut(desk, DESKTOP_LINKS[0], page)
    ok = make_shortcut(desk, DESKTOP_LINKS[1], bat) and ok
    make_shortcut(menu, DESKTOP_LINKS[0], page)
    make_shortcut(menu, DESKTOP_LINKS[1], bat)
    if unbat.exists():
        make_shortcut(menu, "주식검색기 삭제", unbat)
    mob = HERE / "mobile_setup.bat"
    if mob.exists():
        make_shortcut(menu, "휴대폰 보기 설정", mob)
    diag = HERE / "diagnose.bat"
    if diag.exists():
        make_shortcut(menu, "주식검색기 자가 진단", diag)
    dset = HERE / "dart_setup.bat"
    if dset.exists():
        make_shortcut(menu, "DART 키 설정", dset)
    aset = HERE / "actions_setup.bat"
    if aset.exists():
        make_shortcut(menu, "PC 꺼도 자동 갱신 설정", aset)
    alset = HERE / "alarm_setup.bat"
    if alset.exists() and ACTIONS_CFG.exists():  # GitHub 자동 실행을 쓸 때만 필요
        make_shortcut(menu, "GitHub 알람 설정", alset)
    else:
        ps(f"Remove-Item -LiteralPath (Join-Path {menu} {q('GitHub 알람 설정.lnk')}) -ErrorAction SilentlyContinue")
    for bat, name in (("notify_setup.bat", "휴대폰 알림 설정"), ("login_setup.bat", "KRX 로그인 바꾸기"), ("pagekey_setup.bat", "휴대폰 암호 설정")):
        if (HERE / bat).exists():
            make_shortcut(menu, name, HERE / bat)
    sset = HERE / "server_setup.bat"
    if sset.exists():
        make_shortcut(menu, "클라우드 서버 설정", sset)
    oset = HERE / "oracle_retry.bat"
    if oset.exists() and not SERVER_CFG.exists() and not ACTIONS_CFG.exists():
        make_shortcut(menu, "오라클 서버 자동 시도", oset)
    elif ACTIONS_CFG.exists():
        ps(f"Remove-Item -LiteralPath (Join-Path {menu} {q('오라클 서버 자동 시도.lnk')}) -ErrorAction SilentlyContinue")
    if ok:
        print(f"  바탕화면에 '{DESKTOP_LINKS[0]}', '{DESKTOP_LINKS[1]}' 아이콘을 만들었습니다.")
    register_protocol()
    if SERVER_CFG.exists() or ACTIONS_CFG.exists():  # 서버·GitHub이 수집하는 동안 PC는 자동 수집을 하지 않는다
        unregister_tasks()
        print("  자동 수집은 " + ("GitHub 자동 실행" if ACTIONS_CFG.exists() else "클라우드 서버") + "이 합니다(PC를 꺼도 갱신됩니다).")
    elif (LOGIN_DAT.exists() or LOGIN_FILE.exists()) and register_task():
        print("  평일 아침 6:10(지난밤 야간선물)·7:30, 9:10, 장중 30분마다(9:30~15:00), 15:40, 저녁 20:30에 자동으로 데이터를 받습니다. PC가 꺼져 있었다면 켤 때 받습니다.")
    marker.write_text("done", encoding="utf-8")


def unregister_tasks():
    ps(f"Unregister-ScheduledTask -TaskName {q(TASK_NAME)} -Confirm:$false -ErrorAction SilentlyContinue;"
       f"Unregister-ScheduledTask -TaskName {q(NIGHT_TASK)} -Confirm:$false -ErrorAction SilentlyContinue")


def uninstall():
    """작업 스케줄러·바로 가기·설치 폴더를 지운다."""
    import subprocess
    print("국내주식 조건 검색기를 삭제합니다.")
    if SERVER_CFG.exists():
        print("  [참고] 클라우드 서버는 계속 수집합니다. 멈추려면 오라클 콘솔에서 서버를 종료(Terminate)하세요.")
    if ACTIONS_CFG.exists():  # GitHub 예약 실행을 멈춘다(저장소와 휴대폰 페이지는 그대로)
        mob = load_secret(MOBILE_DAT)
        st = gh_call("PUT", f"{gh_repo(mob)}/actions/workflows/{GHA_FILE}/disable", mob["token"])[0] if mob else 0
        print("  GitHub 자동 실행을 멈췄습니다." if st == 204 else
              "  [참고] GitHub 자동 실행을 멈추지 못했습니다. 저장소 Actions 화면에서 '주식검색기 자동 수집'을 직접 끄세요.")
        if ALARM_DAT.exists():
            alarm_sync(False, mob)
    ps(f"Unregister-ScheduledTask -TaskName {q(TASK_NAME)} -Confirm:$false -ErrorAction SilentlyContinue")
    ps(f"Unregister-ScheduledTask -TaskName {q(NIGHT_TASK)} -Confirm:$false -ErrorAction SilentlyContinue")
    ps(f"Remove-Item -Path {q(PROTO_KEY)} -Recurse -ErrorAction SilentlyContinue")
    ps("$d=[Environment]::GetFolderPath('Desktop');"
       + "".join(f"Remove-Item -LiteralPath (Join-Path $d {q(n + '.lnk')}) -ErrorAction SilentlyContinue;" for n in DESKTOP_LINKS)
       + f"Remove-Item -LiteralPath (Join-Path ([Environment]::GetFolderPath('Programs')) {q(MENU_FOLDER)}) -Recurse -ErrorAction SilentlyContinue")
    # 실행 중인 파일이 닫힌 뒤 폴더를 지우도록 잠시 기다렸다가 삭제
    subprocess.Popen(f'cmd /c "timeout /t 5 /nobreak >nul & rmdir /s /q "{HERE}""',
                     cwd=os.environ.get("TEMP", "C:\\"), creationflags=0x00000008 | 0x00000200)
    print("삭제했습니다. 이 창은 닫으셔도 됩니다.")
    sys.exit(0)




def _dpapi(data, protect):
    """Windows DPAPI: 지금 로그인한 Windows 사용자만 풀 수 있게 암호화/복호화한다."""
    import ctypes
    from ctypes import wintypes

    class BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    buf = ctypes.create_string_buffer(data, len(data))
    inp = BLOB(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    out = BLOB()
    crypt32, kernel32 = ctypes.windll.crypt32, ctypes.windll.kernel32
    fn = crypt32.CryptProtectData if protect else crypt32.CryptUnprotectData
    if not fn(ctypes.byref(inp), None, None, None, None, 0x01, ctypes.byref(out)):  # 0x01 = 창 띄우지 않음
        raise OSError("DPAPI 실패")
    try:
        return ctypes.string_at(out.pbData, out.cbData)
    finally:
        kernel32.LocalFree.argtypes = [ctypes.c_void_p]
        kernel32.LocalFree(ctypes.cast(out.pbData, ctypes.c_void_p))


def write_private(path, data):
    """비밀 정보 파일 쓰기. 리눅스(서버)에서는 나만 읽을 수 있게(600) 만든다."""
    if sys.platform == "win32":
        path.write_bytes(data)
        return
    fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "wb") as f:
        f.write(data)
    os.chmod(path, 0o600)


def save_login(uid, pw):
    """로그인 정보 저장. Windows면 암호화 파일, 아니면(또는 암호화 실패 시) 예전처럼 텍스트 파일."""
    text = (uid + "\n" + pw + "\n").encode("utf-8")
    if sys.platform == "win32":
        try:
            LOGIN_DAT.write_bytes(_dpapi(text, True))
            if LOGIN_FILE.exists():
                LOGIN_FILE.unlink()
            return
        except Exception as e:
            print(f"  [참고] 암호화 저장에 실패해 텍스트로 저장합니다: {e}")
    write_private(LOGIN_FILE, text)


def load_login():
    """저장된 (아이디, 비밀번호). 없거나 풀 수 없으면 None. 예전 텍스트 파일은 암호화 파일로 옮긴다."""
    if LOGIN_DAT.exists():
        try:
            lines = _dpapi(LOGIN_DAT.read_bytes(), False).decode("utf-8").splitlines() + ["", ""]
            if lines[0].strip() and lines[1]:
                return lines[0].strip(), lines[1]
        except Exception as e:
            print(f"  [참고] 저장된 로그인 정보를 풀지 못했습니다(다른 Windows 계정에서 저장됨?): {e}")
    if LOGIN_FILE.exists():
        lines = LOGIN_FILE.read_text(encoding="utf-8").splitlines() + ["", ""]
        if lines[0].strip() and lines[1]:
            if sys.platform == "win32":
                save_login(lines[0].strip(), lines[1])  # 예전 버전 파일 → 암호화
            return lines[0].strip(), lines[1]
    return None


def forget_login():
    for f in (LOGIN_DAT, LOGIN_FILE):
        try:
            f.unlink()
        except OSError:
            pass


def ensure_login_env():
    """pykrx는 import 시점에 KRX_ID/KRX_PW로 로그인하므로 먼저 환경변수를 채운다.
    순서: 환경변수 → 저장된 로그인 정보(Windows 계정으로 암호화) → 직접 입력(입력하면 저장)."""
    if os.environ.get("KRX_ID") and os.environ.get("KRX_PW"):
        return
    saved = load_login()
    if saved:
        os.environ["KRX_ID"], os.environ["KRX_PW"] = saved
        return
    if AUTO:
        sys.exit("저장된 KRX 로그인 정보가 없어 자동 수집을 건너뜁니다. '추천 종목 새로 받기'를 한 번 실행해 로그인하세요.")
    print("\nKRX 정보데이터시스템(data.krx.co.kr) 아이디와 비밀번호를 입력하세요. 처음 한 번만 묻습니다.")
    while True:
        os.environ["KRX_ID"] = input("  아이디: ").strip()
        os.environ["KRX_PW"] = getpass.getpass("  비밀번호(입력해도 화면에 표시되지 않습니다): ")
        if os.environ["KRX_ID"] and os.environ["KRX_PW"]:
            break
        print("  아이디와 비밀번호를 모두 입력하세요.")
    save_login(os.environ["KRX_ID"], os.environ["KRX_PW"])
    print("  자동 수집에 쓰도록 이 PC의 내 사용자 폴더에 암호화해 저장했습니다(이 Windows 계정에서만 풀 수 있습니다).\n")


# ------------------------------------------------------- 휴대폰 보기(GitHub Pages) ----
GH_API = os.environ.get("SCREENER_GH_API") or "https://api.github.com"
GH_TOKEN_EXP = None  # 토큰 만료일(GitHub이 응답 헤더로 알려 줌, 만료 없음이면 None)


def save_secret(path, obj):
    data = json.dumps(obj, ensure_ascii=False).encode("utf-8")
    if sys.platform == "win32":
        data = b"D1" + _dpapi(data, True)
    write_private(path, data)


def load_secret(path):
    if not path.exists():
        return None
    try:
        raw = path.read_bytes()
        if raw[:2] == b"D1":
            raw = _dpapi(raw[2:], False)
        return json.loads(raw.decode("utf-8"))
    except Exception as e:
        print(f"  [참고] {path.name}을(를) 읽지 못했습니다: {e}")
        return None


def gh(method, url, token, body=None, timeout=60):
    """GitHub API 호출. 토큰은 요청 헤더에만 쓰고 기록하지 않는다."""
    import urllib.error
    import urllib.request
    req = urllib.request.Request(GH_API + url, method=method,
                                 data=None if body is None else json.dumps(body).encode("utf-8"),
                                 headers={"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json",
                                          "X-GitHub-Api-Version": "2022-11-28", "User-Agent": "stock-screener",
                                          "Content-Type": "application/json"})
    global GH_TOKEN_EXP
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            GH_TOKEN_EXP = r.headers.get("github-authentication-token-expiration") or GH_TOKEN_EXP
            txt = r.read().decode("utf-8")
            return json.loads(txt) if txt else {}
    except urllib.error.HTTPError as e:
        msg = ""
        try:
            msg = json.loads(e.read().decode("utf-8")).get("message", "")
        except Exception:
            pass
        hint = {401: "토큰이 틀렸거나 만료됐습니다", 403: "토큰에 이 저장소 쓰기 권한(Contents: Read and write)이 없습니다",
                404: "저장소를 찾지 못했습니다(아이디·저장소 이름, 토큰의 저장소 선택을 확인하세요)",
                409: "저장소가 비어 있습니다('Add a README file'을 체크해 만드세요)",
                422: "GitHub이 요청을 거절했습니다"}.get(e.code, "GitHub 오류")
        raise RuntimeError(f"{hint} (HTTP {e.code} {msg})".strip()) from None


# 휴대폰 홈 화면에 앱처럼 추가될 때 쓰는 이름·아이콘(그림은 수집기 안에 넣어 두고 휴대폰 페이지와 함께 올린다)
APP_ICONS = {
    "icon-192.png": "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",
    "icon-512.png": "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",
    "apple-touch-icon.png": "iVBORw0KGgoAAAANSUhEUgAAALQAAAC0CAIAAACyr5FlAAATBElEQVR42u2de3Bc1XnAv++ce+/uSrtaPdfSSn6BH2AjP2QbG0NCMgk0ySRN6uJCQmhSOuTRCTN1Hi3NJJlCHrSEtoFAm07bZPKgKaQNTSCQJhkIDsEQbGNbjjEGW8YvWc/d1T7vPfecr39cSQi8KwmMZXn9/UZ/7VyttLu//b7vnO+cc7G+KQkMUw7BbwHDcjAsB8NyMCwHw3IwLAfDcjAsB8NyMCwHw7AcDMvBsBwMy8GwHAzLwbAcDMvBsBwMy8EwLAfDcjAsB8NyMCwHw3IwLAfDcjAsB8NyMAzLwbAcDMvBsBwMy8GwHAzLwbAcDMvBsBzM+YvFb8FZBxGllESktSYiIYSUggiMMUTEcpy/WgghisVioVCQ0opGowJRKZVK5YUQsVjUsiytNctx/mV0IbTWqVR66dLFH3j/+y7fuGHxokXSktlsdu/efb/81WOP/vwXqXS6ob7+bPmBfDD+WUFKWSwWbcv64hduuemmG+tisVOvOXDgxVu/fPt//vCBhoZ6AJj5FCPDNTH+qGY+ZpRKpURLy0/+94HN12wKhUK+r4kIaBRtiIhaWpr/eNP74/G6Rx75ueM4Z8FglmPm6wytteM4P3/0J2u6ViulhBASQQiBYz8CQAhhiLTWl2/cEIlEHnr4kWi01hhiOao8oaTT6W/84x3vefcfKKVs20YiEAIQYXAYhobBtsBxABEBUAit9RVXbHzm2e379j0fiURmMrlwzTHTCSWfz69Z07X18f8DACElGgNCwP4DcP+PoecwuB7UxaBrFVz/JxCtBSJNJIXYvXvP5W99p+M4MykHT4LNtBxuyf3gtdcEExujMWPPXrj172BXN3gKhICRLPz0EfjK12EkCwAS0RizcuWKjRvW53I5KQTLUa3Vhh+ri739bW8FAIEIAJDLwz3/BlpDXQyCR6SElmbYuw/uewAQgcgYQwTveMfblechy1GlcoDn+YlES0dHBwBg8NBzu6G/H8Jh8P3R64jA96EuBs/uhJEsCIEAiHDRRUulZXFaqVq0NrU1NbW1Na881HuyzHVEgAj5AgwNjT/W0FAfJCOWo1prDvSVUp73ykP18YpXOw5MmBwrFArGGO7KVidEEHHsl070Hj5xAgBGI8CqlVBTC74PE4sJy4J8Hi5aDM1NYAwBENFLLx30lRJcc0CVdsCHjX57KNJ4+JghQAAwBhLN8OFrIZcHpUAIkGJ0wNLQADdcBwSAKIRAxK2/+e0M1xw8CTZD2IgDrrsp2f5g19o6RHjLZQgAQoAxsGQRNNTDSz2QzULJBSC4cCF89mZYMA+IDBAinjjR+zef/5KQkruy1YZEHPC869o7vte1Vgo0z+4Qu7phVSdoDVKCIXjXO+GtG+H5A5DLQ9scWLJoNA8J1Mq3bfurt98xODTU2Ng4kx1aniE9w+8vgEQcdN3PLVp0R+dK8n1ARKWguQn+/jaI1o75YeA1xQQRAfi+b9v2wz97dNM1H4rFojNckHJaObNmIOKQ635u0eI7Oldq38dgesOyIJWGAy/Bui4Ih0cnuYISJOjNAmhjhBBSyscef+L6G24MlgVxV7aqVudmff/ry5Z/adly7fsiMCPIFyEHjvfCszuoox1b5wQl53hXNlBBKfWNu+75+Cdv1to4jj3z6zk4rZwZMxA10YhS31qx8mOLFmvXFYh4yqSHKblCCFq94vFlSy5c2ZlMtgWrBnt6Xn7s8V//4L7/2rFzVzxeJ4SY4YTCcpxBM5QxmujuSzr//IILledZp5oBYIjQsnyi67du/dGJ43Namltb5wRyHD/Rm83mwuFQbW3tWVxmzHK8+QMT1xgB8N9rL70qmfRd1yojBhgiIaUi+uD2Z/+nr7fFCblKKaWIQAjhOLZlSWPorAQMHsqemXcTsaB1SIgH1q57Z2ubcl27nBk+kWVZA6XS5u2/2zo83GLbSmsppWVZwTCFiHxf874VqKZprhHfbw+HH7x0/Yr6Bu15Zc3QRJZtD5RK73l62/ZMusVxFNG4E7zjrTpjxrBSyXD4kQ2Xrahv9JWSFcyQtv1iNvvubb99biTTEgqpWSYER443P2YMK9UVj9+3Zt3iWMxXroWifDaxnT3p4fc8va3f8xpsW53VkoLlmJGmiedd0dj48PrL4o6jlapohuPsGh5+7zPbhpSKW5Y/i2MGp5U3J5sMeN7bmpoeWn9Z3La175fNJsoYy3EePn78HU89mVKqVsrZbwZHjtOPGe6H2+f+R9caB8BoLSuMTexw5OFjR67dsV0gRqTU54IZHDlOL2a47g0dc7+3Zq0DYIwRp5hBY9nk3w++eN2O7RaiI8S5YgbLAW+80ep5tyxe8t2utUSmkhmGyAqF7jrwwk27n7OFsIQw544ZLMcba7TCkOv+7ZKlt69YScagobJmEIB0nH/Yv3/Lvt83OSGBaIjGW298eAtUX9PEEOWUvv3i5bdcfLHvuhIRy8YMACnwUzu339tzqMFxtNGj6wIBAAFRsBxVaEZe+99Z1XX9woWVmiZBcJBSfuaFA986OZCsb9avTHwSAJLRXqmAAmd/FOHGG0yzneYZUzL6O6u6rl+wsFLTxAAIxBLRX/eNPJQrNdrWqeUnAeRHhoZ6D5ExgLPaD17sM62BSUnrsJQ/Xrf+Ax1z/cpNEymES/QXJzOP5r1mq8JkBlGkth6ICrkUCglckJ7TZmS1HxLiJ5euv6ot6XueVckMKQe0uak3/euCl7Cw4jQXotEqEo0LIWF2D1645pjCjBHfXxCJ/GDN2nWNTZXqDJ/Isu0j2cy1Bw4PxFsbBSqactDDQ1k4tydA00pdWFPzi42Xr2ts9pWyKrfgX87n371t2/7sSNO50DQ5X+RAAIFvfl0XtOCXx2KPbtg4vybqq/IxQxkjHed3Q4NveXLri4V8vW2rajHj3E4rEpEASloTgIVoIUpE/WYsmHFQ9Hvu1S0tD6xbH7ds7VdstNrh8DMD/e975umc1rFzpJ1W5XIE0SKtlEC4oKY2LOSw8oY8r6B1jZQRKYNFmvRGs0m/W7o6kXjw0g01UmrtV2qnWY7zs+PHbnxuZ17rWsvylMfHW8+CgaUxOaU2J9tvWrBgQ7w+LETKVy/l8/cdO/arwYGD+bwhqrWssBD0Oi0JFmf86dx5/7xyVY2UkzRarVDo/pcP3/DcjrCQkaqLGeeeHEHHa8jzkuHwPZ0rPjJvASCA1kCUcEKJcGRjSyLruo8NDPyo98RvhoaOFAsSMWpZNqIBmLzpFTz5gOt+YsGCf1m9BrQ2Wpdtmmgiy3G+13PoY7t31UgryGWzfDqryifBLESPKK3U5mTy/rWXXpmYY5Qyxox/JsYY0jos5UXx+KZk+4fb2y+KxgjgeKk46HmGyBHCQgREqrBvMaXUlgsuvHvlKhMcUF/ZjK89v+/mvd11liUAzNjsBRkTikRr65qmnPpERK1VNt3PcrwJAcNCHFKqxXG+2bniq8sviVuW7/sSMRin4FgVIhAJwGhNxkQta3VT03UdHZvmtC6sqc1q/2ixmPF9AHCEkBMUCcwY9rw7li2/9ZLOYN9ixUZrKPTV53//hf37mxwneASqV47Z3lsZrTB8f3MyeefyznnRqPE8KPfhlV1OgQBCSpAW+GpHJv3TkycfPNl7IJfzjKmRMiwlAvhEaaXuXLb8M0sv8j1PVtidBkIIxJv37L73cE+j47y2lEE0vqprbG1pX2x8NZUcwnPzJ3r2cs1xehWG8tpC4Xs6V3xk/gIwptLsdaVfBwCjtdHaQlzT0Limqfnzi5c8nUrdf+L4Lwf6DxcKmigi5Q+71l43f36lJw92pwHijTt3fOfIy83hsJ7hc6ZZjlMDRkqpa5LJO5d3zh8LGNbrr/vE2OoJ4/sEEEK8MpG4MjEn45aeGBz8wdEjH+zo+KN5C3y3VMEMEELklPeJ3bvuO3a0yXE8X4nZ3TCr2rQyHjCSofBXLl720SBgaF1JC5owDJnOVOn49VIICE5RIjK+XzZPaQCJkCP8s5d7n0ilE46jjMmNDOVHBl+7YIfTygwEDNeYlFKbk8mvTyNgBF1yaY29Ct/XQZ1R+bMZTzdEZJQan1KrYAamjflkb3qnsRY2tXpEDkC0vmWw91B64LiwLCDitDJDAWPY89rC4W9Oo8IIAoC07YJStz2/b8h1PzR37hWNTbbjgDGg9fQtqaAdSIkve/5NJzM9SjcglnyFCEQARsQb27Lpfprd+9WqRI7xCmNzW/LOS14ZkkwWMBCl42zt79+yd8/OTAYRvn/82MWx2LsSc65tS66Kx6Vtg9aktXn9nblxMz7amznu6ziiDzD6HAgAhEIIYfu6hNU49zVb5JhYYdwzvYARtMgLSt3WveeuQwcJoMVxDAAB7M/ldmUy9/Yc6qyr29SWfN+c1iWxmBQCtA4O4ZuOJT6BJXFnUW3pG+nTuk6gT5X+Fx6tzJohSVBhWLa9tb9vy97unZlMg20LxPEueY2UUSk10fZ0+qnh4a+9+ML6+sZr29uvam5JRqNABFprYyaxRANYEp8ueB8/mVFEtVjJDOD7ys5EwPhm54pgSKI9T04jYHy5e89dhw4agOBki4kreA1RUAVELUsAKKJfDvQ/2t/XHg5fnUi8d07rVc0tsXA4uC2BTzRxJnT0T0jxZN77VF9GA0QQNQDfdPgsVRivHpLIqQLGE/19n97bvTOTbrCdiQHjVPcIwAcQiHHbQYSs1t89evS7R48ujUavakm8v7X1ysYmy3HAmOBGvwBgCWHZ9o+Gs18YzIYQHYDz3IyZluO1bdXXEzBu695z96GDBqDZCfmvDhivnbYy/vgIU4/1MuICAaAnO3J3Jv2vh3tW1MWvTrRsbmtfGY9bUgJA0fP+6YX939Y1UccRYxGI5Zi55lnRmPRYhTFvOgED0XKcsYCRaXAcATDpygkigppYo22HiOi1y3gJYojaKxbyme5s5tl06u5Dh9bVN6ypry9o/9cDgy+USssWr36l0cpywEztFRtw3fZI5J7OFR+ZPx8MTSdgFJW6rXvPN3oOEkGz4/hEU4V6THQsjsabJ50ipfTgceg/EnVsn8yTw0OPDQ4AQFiIhlCYzodByOyRQyCWtI5IuWXR4r9ceMG8WJ3x3GlUGM7W/pOf3tu9Y2xIMsVSK0Tjq3hTMlaf8JVbafE/ASBifXNHIZcq5jNSWEHpCgDaGE0sxgzKIQA8Yxod58drL13XkgBfac+dTsC4tXv3WIXhTF5hTMQJR4nM6L3TKmS3IN2EwtFiLg34ygCHACTrMKORA9H1/XtXd61LJNxiMVhlM2mFEdraf3LLhCHJ61ybSWfgSpbjzCSUvO+vjsf/sLXNuKVQhUP/Xz0k2T3NIQlzbsuBAIpoaTRKUpIyZauACUOS/k/v3bNzmhUGUwVpBQFGfB+JcIoKY89dE4ckbEbVy2GIaqT8XTo9WCw2hcN6wh6QU7ok4xXG6OKbSRfKCGB74BzfK0sAISH6XPevnt+HUkopNVGwXVHadsmYW7r3vGvbU7/PZpudUBBIjPEBwHYithMu9xORlm20zx9bNaQVn6jetr9/7KhE+OLSi+fV1AAiGLNtaPCze7ufGh5udBwcrTDQGF0TbWhqnS+tUOWBqMmmB1IDR/mTq4ZJMENUZ9vfPnr0ob6+DQ2NdY59pFDYnkopouZQyCeC0XsGGNsJJTqWSGkZoysnFdk4Z572VXqw+lfpnRfT54aowbaLWj/cd9IQ2ULUShmaOCRBJO3X1NZLy9a+mnRFDmnt19Y1ZoZ62YwqabwFQ9Z62x5f/llme/PrWHKHgPzZVVHLPig5+R3n0QrDcjAsB8NyMAzLwbAcDMvBsBwMy8GwHAzLwbAcDMvBsBwMw3IwLAdTDXJUweouZDnOCMG+hCl2sRIBIJEpu4CUjB49owOm2CVbdg0zmfEDzWmKTbZE5c6ZxOAlTLHcbWxBNc36dXGzQw4ilFYhm/JKBcsKISKiKP8jLYFiJNVH8OpbnBChENn0gNFa2nbFX0e0rJByi4VsCqWc+PGgENpXufSAtCb5dYEoLNvJZQZ938WJu3+JhJTFXNot5izbmewlCCmEHBnuI5rtNx2ePcdbI5G2nUhDy1wnHCn7pUIAY/RI6mQuM1judvBIRodr6+qbOyzLoXJfYAT0vEKq/6jyioiy3Jec6hrbovFmhPK3ZSGAfHYoM3iiguTGssMNibmhUC1ViCBEZiTVl0v3z/472s+us8+DYDvJsfNERGQmu8CYIAxUTl46+FpPcoFAUfk7TUYbIU/jP5zqAuBzSCtthEXESbI2IqKYbC8TCjl50hfCmuICOfleKZx8MxUiIlqn8xK45jiNY1WmUW+eyeefxgWn/ydYDoblYFgOhuVgWA6GYTkYloNhORiWg2E5GJaDYTkYloNhORiWg2E5GIblYFgOhuVgWA6G5WBYDoblYFgOhuVgWA6GYTkYloNhORiWg2E5GJaDYTkYloNhORiWg2FYDoblYFgOhuVgWA7mLPP/icHo5/Y4Iu8AAAAASUVORK5CYII=",
}


def app_files():
    """홈 화면에 추가하면 앱처럼(주소창 없이) 열리게 하는 설명 파일과 아이콘. 내용은 늘 같아서 처음 한 번만 올라간다."""
    import base64
    man = {"name": "국내주식 조건 검색기", "short_name": "주식검색기", "id": "./", "start_url": "./", "scope": "./",
           "display": "standalone", "background_color": "#ffffff", "theme_color": "#10131a", "lang": "ko",
           "icons": [{"src": "icon-192.png", "sizes": "192x192", "type": "image/png"},
                     {"src": "icon-512.png", "sizes": "512x512", "type": "image/png"},
                     {"src": "icon-512.png", "sizes": "512x512", "type": "image/png", "purpose": "maskable"}]}
    out = {k: base64.b64decode(v) for k, v in APP_ICONS.items()}
    out["manifest.webmanifest"] = json.dumps(man, ensure_ascii=False, indent=1).encode("utf-8")
    return out


APP_HEAD = ('<link rel="manifest" href="manifest.webmanifest">\n<link rel="apple-touch-icon" href="apple-touch-icon.png">\n'
            '<meta name="mobile-web-app-capable" content="yes">\n<meta name="apple-mobile-web-app-capable" content="yes">\n'
            '<meta name="apple-mobile-web-app-title" content="주식검색기">\n'
            '<meta name="theme-color" content="#ffffff" media="(prefers-color-scheme: light)">\n'
            '<meta name="theme-color" content="#0f1217" media="(prefers-color-scheme: dark)">')


def public_html(html):
    """PC용 검색기.html → 인터넷용: [새로 받기] 숨김, 검색엔진 수집 금지,
    큰 데이터(과거 성과·종목 분석·편입 비교)는 내용 해시를 이름으로 한 별도 파일로 뗀다.
    이 파일들은 하루 한 번만 바뀌므로 장중에는 휴대폰이 작은 index.html만 다시 받는다.
    돌려주는 값: (index.html 문자열, {상대경로: 바이트})"""
    import hashlib
    import re
    files, ext = {}, {}
    lock = pagekey()
    for key, mark in (("hist", "HX"), ("recent", "RX"), ("daily", "DX")):
        m = re.search(rf"/\*{mark}\*/(.*?)/\*{mark}\*/", html, flags=re.S)
        if not m or m.group(1).strip() in ("", "null"):
            continue
        body = m.group(1).encode("utf-8")
        h12 = hashlib.sha1(body).hexdigest()[:12]  # 이름은 원문 해시: 안 바뀐 파일은 다시 올리지도, 다시 받지도 않는다
        if lock:
            name = f"data/{key}_{h12}.enc"
            files[name] = page_encrypt(lock, body, raw=True)
        else:
            name = f"data/{key}_{h12}.json"
            files[name] = body
        ext[key] = name
        html = html[:m.start(1)] + "null" + html[m.end(1):]
    if lock:
        html = page_lock(html, lock)
    if ext:
        html = re.sub(r"const EXT=/\*EX\*/.*?/\*EX\*/", lambda _: f"const EXT=/*EX*/{json.dumps(ext)}/*EX*/", html, count=1, flags=re.S)
    html = re.sub(r"const PUBLIC=/\*PB\*/.*?/\*PB\*/", "const PUBLIC=/*PB*/true/*PB*/", html, count=1, flags=re.S)
    html = re.sub(r"PUB=/\*PU\*/.*?/\*PU\*/", "PUB=/*PU*/null/*PU*/", html, count=1, flags=re.S)
    html = html.replace('<meta charset="utf-8">', '<meta charset="utf-8">\n<meta name="robots" content="noindex,nofollow">\n' + APP_HEAD, 1)
    files.update(app_files())
    return html, files


def mobile_url(cfg):
    return f"https://{cfg['owner'].lower()}.github.io/{cfg['repo']}/{cfg['path']}/"


def git_blob_sha(data):
    import hashlib
    return hashlib.sha1(b"blob %d\0" % len(data) + data).hexdigest()


def publish_mobile(cfg, html):
    """GitHub 저장소에 인터넷용 페이지를 올린다.
    - 내용이 그대로인 데이터 파일은 다시 올리지 않는다(장중에는 index.html 2MB 정도만 올라감).
    - 매번 이전 기록 없이 새 커밋 하나로 덮어써서 저장소 용량이 쌓이지 않는다."""
    import base64
    o, r, tok = cfg["owner"], cfg["repo"], cfg["token"]
    info = gh("GET", f"/repos/{o}/{r}", tok)
    branch = info.get("default_branch") or "main"
    page, files = public_html(html)
    files = {f"{cfg['path']}/{k}": v for k, v in files.items()}
    files[f"{cfg['path']}/index.html"] = page.encode("utf-8")
    def read_tree():
        try:
            hd = gh("GET", f"/repos/{o}/{r}/git/ref/heads/{branch}", tok)["object"]["sha"]
            bt = gh("GET", f"/repos/{o}/{r}/git/commits/{hd}", tok)["tree"]["sha"]
            ex = {it["path"]: it["sha"] for it in gh("GET", f"/repos/{o}/{r}/git/trees/{bt}?recursive=1", tok).get("tree", [])
                  if it.get("type") == "blob"}
            return hd, bt, ex
        except Exception:
            return None, None, {}

    head, base_tree, existing = read_tree()
    shas, sent = {}, 0
    for path, data in files.items():
        sha = git_blob_sha(data)
        if existing.get(path) != sha:
            sha = gh("POST", f"/repos/{o}/{r}/git/blobs", tok,
                     {"content": base64.b64encode(data).decode(), "encoding": "base64"}, timeout=600)["sha"]
            sent += len(data)
        shas[path] = sha
    empty = ('<!DOCTYPE html><meta charset="utf-8"><meta name="robots" content="noindex,nofollow">'
             '<title>.</title><p>이 주소에는 아무것도 없습니다.</p>')
    for attempt in range(3):
        if attempt:  # 그사이 다른 곳(예약 실행 파일 올리기 등)이 저장소를 바꿨으면 바뀐 내용 위에 다시 만든다
            head, base_tree, existing = read_tree()
        entries = [{"path": p, "mode": "100644", "type": "blob", "sha": s} for p, s in shas.items()]
        for path, content in (("index.html", empty), (".nojekyll", "nojekyll\n")):
            if path not in existing:
                entries.append({"path": path, "mode": "100644", "type": "blob", "content": content})
        for path in existing:  # 지난번 데이터 파일 등 이제 안 쓰는 파일은 지운다(예약 실행 파일은 그대로)
            if path not in files and path not in ("index.html", ".nojekyll") and not path.startswith(".github/"):
                entries.append({"path": path, "mode": "100644", "type": "blob", "sha": None})
        body = {"tree": entries}
        if base_tree:
            body["base_tree"] = base_tree
        tree = gh("POST", f"/repos/{o}/{r}/git/trees", tok, body)
        commit = gh("POST", f"/repos/{o}/{r}/git/commits", tok,
                    {"message": f"검색기 {dt.datetime.now():%Y-%m-%d %H:%M}", "tree": tree["sha"], "parents": [],
                     "author": gh_author(o), "committer": gh_author(o)})
        now_head = read_tree()[0] if head else None
        if now_head == head or attempt == 2:
            break
    gh("PATCH", f"/repos/{o}/{r}/git/refs/heads/{branch}", tok, {"sha": commit["sha"], "force": True})
    print(f"  올린 양 {sent / 1e6:.1f}MB")
    return mobile_url(cfg)

PUB_RE = r"PUB=/\*PU\*/.*?/\*PU\*/"


def note_publish(page, info):
    """PC용 검색기 아래쪽에 휴대폰 주소(또는 실패 사유)를 적는다."""
    import re
    try:
        html = page.read_text(encoding="utf-8")
        js = json.dumps(info, ensure_ascii=False).replace("</", "<\\/")
        page.write_text(re.sub(PUB_RE, lambda _: f"PUB=/*PU*/{js}/*PU*/", html, count=1, flags=re.S), encoding="utf-8")
    except Exception:
        pass


PUB_STATE = {}  # 이번 실행에서 휴대폰 페이지를 올렸는지(GitHub 자동 실행은 못 올리면 실패로 끝낸다)


def maybe_publish(page):
    cfg = load_secret(MOBILE_DAT)
    if not cfg:
        return
    now = f"{dt.datetime.now():%m.%d %H:%M}"
    print("[휴대폰용 페이지 올리기]")
    try:
        url = publish_mobile(cfg, page.read_text(encoding="utf-8"))
        PUB_STATE["ok"] = True
        print(f"  올렸습니다: {url}")
        note_publish(page, {"ok": True, "url": url, "t": now, "exp": GH_TOKEN_EXP})
    except Exception as e:
        PUB_STATE["ok"] = False
        print(f"  [경고] 휴대폰용 업로드 실패: {e}")
        note_publish(page, {"ok": False, "m": str(e)[:160], "t": now})


def mobile_setup():
    """시작 메뉴 '휴대폰 보기 설정'. GitHub 아이디·저장소·토큰을 받아 암호화 저장하고 바로 한 번 올린다."""
    import secrets
    print("휴대폰 보기 설정 (GitHub Pages)\n" + "=" * 40)
    old = load_secret(MOBILE_DAT)
    if old:
        print(f"지금 주소: {mobile_url(old)}")
        ans = input("1) 다시 설정  2) 휴대폰 보기 끄기  (Enter = 그만두기): ").strip()
        if ans == "2" and ACTIONS_CFG.exists():
            print("\nGitHub 자동 실행이 이 설정으로 휴대폰 페이지를 올리고 있어 끌 수 없습니다. 먼저 'PC 꺼도 자동 갱신 설정'에서 끄세요.")
            return
        if ans == "2":
            MOBILE_DAT.unlink()
            print("\n껐습니다. 이제 올리지 않습니다. 이미 올라간 페이지까지 지우려면 GitHub에서 저장소를 삭제하세요.")
            return
        if ans != "1":
            return
    print("\n사용법 문서의 '휴대폰으로 보기' 1~4단계를 먼저 마쳐 주세요.\n")
    owner = input("  GitHub 아이디: ").strip()
    if "@" in owner:  # 이메일을 넣었으면 @ 앞부분을 아이디로 본다
        owner = owner.split("@")[0]
        print(f"  (이메일 대신 아이디 '{owner}'(으)로 진행합니다. 다르면 다시 실행해 GitHub 아이디를 넣어 주세요.)")
    repo = input("  저장소 이름: ").strip().split("/")[-1]
    print("  토큰을 붙여 넣으세요(마우스 오른쪽 클릭 또는 Ctrl+V). 화면에 보이지 않아도 들어가고 있습니다.")
    token = getpass.getpass("  토큰: ").strip()
    if not (owner and repo and token):
        print("\n세 가지를 모두 입력해야 합니다. 다시 실행해 주세요.")
        return
    cfg = {"owner": owner, "repo": repo, "token": token,
           "path": (old or {}).get("path") if old and old.get("owner") == owner and old.get("repo") == repo else secrets.token_hex(8)}
    if ACTIONS_CFG.exists():  # GitHub이 올리는 모드: 새 토큰을 GitHub 비밀값에도 넣고 GitHub에서 한 번 올린다
        save_secret(MOBILE_DAT, cfg)
        a = actions_cfg() or {}
        if (a.get("owner"), a.get("repo")) != (owner, repo):
            print(f"\n[주의] 저장소가 바뀌었습니다({a.get('owner')}/{a.get('repo')} → {owner}/{repo}). 'PC 꺼도 자동 갱신 설정'을 다시 해 주세요.")
        print("\nGitHub 자동 실행의 비밀값도 새 토큰으로 바꿉니다…")
        try:
            gh_set_secrets(cfg, {"PUB_TOKEN": token, "PUB_PATH": cfg["path"]})
            print("  바꿨습니다. GitHub에서 지금 한 번 올립니다.")
            actions_pc_run(open_page=False)
        except Exception as e:
            print(f"  바꾸지 못했습니다: {e}")
            if getattr(e, "status", None) in (401, 403, 404):
                print(TOKEN_HELP)
        write_redirect(cfg)
        print("\n휴대폰 주소:\n\n  " + mobile_url(cfg) + "\n")
        return
    if SERVER_CFG.exists():  # 서버가 올리는 모드: PC의 검색기.html은 넘어가는 페이지라 올리면 안 된다
        save_secret(MOBILE_DAT, cfg)
        print("\n클라우드 서버로 설정을 옮기고, 서버에서 바로 한 번 올립니다…")
        if push_secrets(server_cfg()):
            ssh_run(server_cfg(), REMOTE_RUN + " --no-open", tty=True)
        write_redirect(cfg)
        print("\n휴대폰 주소:\n\n  " + mobile_url(cfg) + "\n")
        return
    page = HERE / "검색기.html"
    if not page.exists():
        print("\n아직 검색기 데이터가 없습니다. '추천 종목 새로 받기'를 먼저 실행해 주세요.")
        return
    print("\n올리는 중입니다(처음에는 20MB 정도라 1~2분 걸릴 수 있습니다)…")
    try:
        url = publish_mobile(cfg, page.read_text(encoding="utf-8"))
    except Exception as e:
        print(f"\n올리지 못했습니다: {e}\n설정은 저장하지 않았습니다. 확인 후 다시 실행해 주세요.")
        return
    save_secret(MOBILE_DAT, cfg)
    note_publish(page, {"ok": True, "url": url, "t": f"{dt.datetime.now():%m.%d %H:%M}", "exp": GH_TOKEN_EXP})
    print("\n완료했습니다. 휴대폰 주소:\n\n  " + url + "\n")
    print("처음에는 GitHub이 페이지를 준비하느라 1~3분 뒤부터 열립니다.")
    print("이제 데이터를 받을 때마다 이 주소도 자동으로 새로 고쳐집니다. PC 검색기 맨 아래에도 이 주소가 나옵니다.")
    try:
        if input("\n지금 브라우저로 열어 볼까요? (y/n): ").strip().lower().startswith("y"):
            webbrowser.open(url)
    except EOFError:
        pass


# ------------------------------------------------------------- OpenDART ----
DART_DAT = HERE / "dart.dat"   # OpenDART 인증키, 암호화
DART_API = "https://opendart.fss.or.kr/api"
DART_MSG = {"010": "등록되지 않은 인증키", "011": "사용할 수 없는 인증키", "012": "접근할 수 없는 IP",
            "013": "조회된 데이터 없음", "020": "하루 요청 한도 초과", "021": "조회 가능한 회사 수 초과(최대 100개)",
            "100": "요청 값 오류", "101": "부적절한 접근", "800": "시스템 점검 중", "900": "정의되지 않은 오류",
            "901": "사용자 계정 개인정보 보유기간 만료"}


class DartError(RuntimeError):
    def __init__(self, status, msg=""):
        self.status = status
        super().__init__(f"OpenDART {status} {DART_MSG.get(status, '')} {msg}".strip())


def dart_key():
    cfg = load_secret(DART_DAT)
    return (cfg or {}).get("key")


def dart_get(path, key, **params):
    """OpenDART 요청 하나. JSON이면 status를 확인해 돌려주고, ZIP 등은 바이트로 돌려준다."""
    import requests
    try:
        r = requests.get(f"{DART_API}/{path}", params={"crtfc_key": key, **params}, timeout=60)
        r.raise_for_status()
    except requests.RequestException as e:  # 오류 글에 요청 주소(인증키 포함)가 들어가므로 키를 가리고 다시 던진다
        raise RuntimeError(f"OpenDART 접속 오류: {type(e).__name__}: {str(e).replace(key, '***')[:200]}") from None
    time.sleep(0.15)  # 약관상 과도한 접속 금지: 요청 사이에 간격을 둔다
    _dart_count()
    try:  # 처음 몇십 분 걸리는 수집 중에도 '수집 중' 표시가 낡지 않게
        if LOCK_FILE.exists():
            os.utime(LOCK_FILE, None)
    except OSError:
        pass
    if path.endswith(".json"):
        js = r.json()
        st = str(js.get("status", ""))
        if st != "000":
            raise DartError(st, js.get("message", ""))
        return js
    if r.content[:2] != b"PK":  # 키 오류는 ZIP 대신 XML/JSON 메시지로 온다
        import re
        m = re.search(rb"<status>(\d+)</status>", r.content) or re.search(rb'"status"\s*:\s*"(\d+)"', r.content)
        raise DartError(m.group(1).decode() if m else "900", r.content[:120].decode("utf-8", "replace"))
    return r.content


def dart_corp_codes(key):
    """상장사 종목코드 → OpenDART 고유번호(corp_code). 하루 한 번만 새로 받는다."""
    import io
    import zipfile
    import xml.etree.ElementTree as ET
    f = CACHE / "dart_corpcode.json"
    if f.exists() and time.time() - f.stat().st_mtime < 86400:
        return json.loads(f.read_text(encoding="utf-8"))
    z = zipfile.ZipFile(io.BytesIO(dart_get("corpCode.xml", key)))
    root = ET.fromstring(z.read(z.namelist()[0]))
    out = {}
    for e in root.iter("list"):
        sc = (e.findtext("stock_code") or "").strip()
        if len(sc) == 6:
            out[sc] = {"c": e.findtext("corp_code"), "n": e.findtext("corp_name")}
    CACHE.mkdir(exist_ok=True)
    f.write_text(json.dumps(out, ensure_ascii=False), encoding="utf-8")
    return out


DART_DIR = CACHE / "dart"
DART_MIN_CAP = 45000        # 억원. 기본 전략(5조)보다 조금 낮게 잡아 경계 종목도 빠지지 않게
DART_DAY_BUDGET = 15000     # 하루 한도 20,000건보다 여유 있게 멈춘다
_DART_CALLS = {"n": 0}
RC_OF = {"사업보고서": "11011", "반기보고서": "11012"}


def _dart_count():
    _DART_CALLS["n"] += 1


def dart_state(new=None):
    f = DART_DIR / "state.json"
    if new is not None:
        DART_DIR.mkdir(parents=True, exist_ok=True)
        f.write_text(json.dumps(new, ensure_ascii=False), encoding="utf-8")
        return new
    try:
        return json.loads(f.read_text(encoding="utf-8"))
    except Exception:
        return {}


def dart_rev():
    """DART 재무가 바뀔 때마다 늘어나는 번호(과거 성과 데이터를 다시 계산할지 판단용). 키가 없으면 'x'."""
    return str(dart_state().get("rev", 0)) if DART_DAT.exists() else "x"


def _amt(x):
    try:
        x = str(x if x is not None else "").replace(",", "").strip()
        return float(x) if x not in ("", "-") else None
    except ValueError:
        return None


def dart_parse(rows, fs):
    """전체 재무제표 응답 → 지배주주 순이익(분기는 누적), 전년 같은 기간 누적, 지배주주 자본."""
    def pick(ids, sjs):
        for aid in ids:
            for sj in sjs:
                for r in rows:
                    if r.get("account_id") == aid and r.get("sj_div") == sj:
                        return r
        return None
    pl = ["ifrs-full_ProfitLoss"] if fs == "OFS" else ["ifrs-full_ProfitLossAttributableToOwnersOfParent", "ifrs-full_ProfitLoss"]
    eqs = ["ifrs-full_Equity"] if fs == "OFS" else ["ifrs-full_EquityAttributableToOwnersOfParent", "ifrs-full_Equity"]
    r_ni, r_eq = pick(pl, ("IS", "CIS")), pick(eqs, ("BS",))
    out = {"fs": fs}
    if r_ni:
        out["ni"] = _amt(r_ni.get("thstrm_add_amount"))
        if out["ni"] is None:
            out["ni"] = _amt(r_ni.get("thstrm_amount"))
        out["frm"] = _amt(r_ni.get("frmtrm_add_amount"))
        if out["frm"] is None:
            out["frm"] = _amt(r_ni.get("frmtrm_q_amount"))
    if r_eq:
        out["eq"] = _amt(r_eq.get("thstrm_amount"))
    return out


def _report_key(nm):
    """'[기재정정]분기보고서 (2026.09)' → ('2026', '11014'). 12월 결산 기준."""
    import re
    m = re.search(r"(사업보고서|반기보고서|분기보고서)\s*\((\d{4})\.(\d{2})\)", nm or "")
    if not m:
        return None
    kind, y, mm = m.groups()
    rc = RC_OF.get(kind) or {"03": "11013", "09": "11014"}.get(mm)
    want = {"11011": "12", "11012": "06", "11013": "03", "11014": "09"}
    return (y, rc) if rc and want[rc] == mm else None


def dart_list(key, bgn, end, corp=None):
    """정기공시(사업·반기·분기보고서) 목록. 정정 공시까지 모두."""
    out, page = [], 1
    while True:
        kw = dict(bgn_de=bgn, end_de=end, pblntf_ty="A", page_no=str(page), page_count="100")
        if corp:
            kw["corp_code"] = corp
        try:
            js = dart_get("list.json", key, **kw)
        except DartError as e:
            if e.status == "013":
                break
            if e.status == "100" and corp and int(end[:4]) > int(bgn[:4]):  # 기간이 길어 거절되면 1년씩 나눠서
                return [x for y in range(int(bgn[:4]), int(end[:4]) + 1)
                        for x in dart_list(key, max(bgn, f"{y}0101"), min(end, f"{y}1231"), corp)]
            raise
        out += js.get("list", [])
        if page >= int(js.get("total_page") or 1):
            break
        page += 1
    return out


def dart_company_refresh(key, corp, start_year, full=False):
    """회사 한 곳: 결산월 확인 → 정기공시 목록(최초 접수일) → 아직 없는 보고서의 재무제표를 받는다. 새로 받은 수를 돌려준다."""
    DART_DIR.mkdir(parents=True, exist_ok=True)
    f = DART_DIR / f"{corp}.json"
    try:
        c = json.loads(f.read_text(encoding="utf-8"))
    except Exception:
        c = {}
    if "acc_mt" not in c:
        c["acc_mt"] = str(dart_get("company.json", key, corp_code=corp).get("acc_mt", "")).zfill(2)
    today = ymd(dt.date.today())
    if c["acc_mt"] != "12":  # 12월 결산이 아니면 분기 대응이 달라 KRX 값을 그대로 쓴다
        f.write_text(json.dumps(c, ensure_ascii=False), encoding="utf-8")
        return 0
    filings = c.setdefault("filings", {})
    reports = c.setdefault("reports", {})
    bgn = f"{start_year}0101" if full or not c.get("listed") else min(c["listed"], ymd(dt.date.today() - dt.timedelta(days=10)))
    for it in dart_list(key, bgn, today, corp):
        k = _report_key(it.get("report_nm"))
        if not k or int(k[0]) < start_year:
            continue
        kk = f"{k[0]}-{k[1]}"
        d = str(it.get("rcept_dt", ""))
        if d and (kk not in filings or d < filings[kk]):
            filings[kk] = d  # 같은 보고서의 정정 공시가 여러 번이어도 처음 낸 날을 쓴다
    c["listed"] = today
    got = 0
    for kk in sorted(filings):
        if kk in reports:
            continue
        y, rc = kk.split("-")
        rows, fs = None, None
        for fs in ("CFS", "OFS"):
            try:
                rows = dart_get("fnlttSinglAcntAll.json", key, corp_code=corp, bsns_year=y, reprt_code=rc, fs_div=fs).get("list", [])
                break
            except DartError as e:
                if e.status != "013":
                    raise
        reports[kk] = dart_parse(rows or [], fs) if rows else {"none": 1}
        got += 1
    f.write_text(json.dumps(c, ensure_ascii=False), encoding="utf-8")
    return got


def dart_sync(codes):
    """시가총액 기준 대상 종목(보통주 코드)의 분기 재무를 최신으로 맞춘다. 처음에는 5년치, 이후에는 새 공시만."""
    key = dart_key()
    if not key:
        return None
    cc = dart_corp_codes(key)
    st = dart_state()
    today = ymd(dt.date.today())
    start_year = dt.date.today().year - 6
    calls = st.get("calls", {})
    if calls.get("d") != today:
        calls = {"d": today, "n": 0}
    _DART_CALLS["n"] = calls["n"]
    targets = sorted({cc[s]["c"] for s in codes if s in cc})
    new = [c for c in targets if not (DART_DIR / f"{c}.json").exists()]
    todo = set(new)
    if st.get("last_sync") != today:  # 하루 한 번: 그사이 올라온 정기공시가 있는 회사만 다시 본다
        last = st.get("last_sync") or today
        since = dt.datetime.strptime(last, "%Y%m%d").date() - dt.timedelta(days=3)
        if (dt.date.today() - since).days > 85:
            todo |= set(targets)
        else:
            tset = set(targets)
            for it in dart_list(key, ymd(since), today):
                if it.get("corp_code") in tset and _report_key(it.get("report_nm")):
                    todo.add(it["corp_code"])
    todo = sorted(todo)
    got, done, stopped = 0, 0, False
    if len(new) > 5:
        print(f"  [DART] 처음 받는 회사 {len(new)}곳: 5년치 분기 재무를 받습니다(회사당 약 30번 요청, 수십 분 걸릴 수 있음).")
    for i, corp in enumerate(todo, 1):
        if _DART_CALLS["n"] >= DART_DAY_BUDGET:
            print(f"  [DART] 오늘 요청 한도({DART_DAY_BUDGET:,}번)에 가까워 멈춥니다. 남은 {len(todo) - i + 1}곳은 내일 이어서 받습니다.")
            stopped = True
            break
        try:
            got += dart_company_refresh(key, corp, start_year, full=corp in new)
            done += 1
        except DartError as e:
            print(f"  [DART] {corp} 실패: {e}")
            if e.status in ("010", "011", "020", "901"):
                stopped = True
                break
        except Exception as e:
            print(f"  [DART] {corp} 실패: {type(e).__name__} {str(e)[:120]}")
        if len(todo) > 20 and i % 20 == 0:
            print(f"  [DART] {i}/{len(todo)}곳 ({_DART_CALLS['n']:,}번 요청)")
    st["calls"] = {"d": today, "n": _DART_CALLS["n"]}
    if not stopped:
        st["last_sync"] = today
    if got:
        st["rev"] = int(st.get("rev", 0)) + 1
    dart_state(st)
    if todo:
        print(f"  [DART] {done}곳 확인, 새 보고서 {got}건 (오늘 요청 {_DART_CALLS['n']:,}번)")
    return cc


def dart_timeline(corp):
    """회사 한 곳의 [(쓸 수 있게 된 날, 최근 4개 분기 지배주주 순이익, 지배주주 자본)] — 공시 다음 날부터 쓴다."""
    try:
        c = json.loads((DART_DIR / f"{corp}.json").read_text(encoding="utf-8"))
    except Exception:
        return []
    if c.get("acc_mt") != "12":
        return []
    rep, fil = c.get("reports", {}), c.get("filings", {})

    def ni(y, rc):
        return (rep.get(f"{y}-{rc}") or {}).get("ni")

    def ttm_of(y, rc, frm=None):
        cur = ni(y, rc)
        if rc == "11011":
            return cur
        prev_fy, prev_cum = ni(y - 1, "11011"), ni(y - 1, rc)
        if prev_cum is None:
            prev_cum = frm
        return cur + prev_fy - prev_cum if None not in (cur, prev_fy, prev_cum) else None
    ev = []
    for kk, r in rep.items():
        if r.get("none") or kk not in fil:
            continue
        y, rc = kk.split("-")
        y = int(y)
        ttm, ttm_prev = ttm_of(y, rc, r.get("frm")), ttm_of(y - 1, rc)
        avail = ymd(dt.datetime.strptime(fil[kk], "%Y%m%d").date() + dt.timedelta(days=1))
        period = (y, {"11013": 1, "11012": 2, "11014": 3, "11011": 4}[rc])
        ev.append((avail, period, ttm, r.get("eq"), ttm_prev))
    ev.sort()
    out, best = [], None
    for avail, period, ttm, eq, ttm_prev in ev:
        if best is None or period >= best:  # 늦게 낸 옛 보고서가 새 보고서를 덮지 않게
            best = period
            out.append((avail, ttm, eq, ttm_prev))
    return out


def growth_of(now, prev):
    """(이익 성장률 %, 흑자전환 1/0). 1년 전 이익이 0 이하면 성장률 대신 흑자전환 여부만."""
    if now is None or prev is None or now != now or prev != prev:
        return np.nan, 0.0
    if prev > 0:
        return (now / prev - 1) * 100, 0.0
    return np.nan, 1.0 if now > 0 else 0.0


def company_cap(cap):
    """종목코드별 시가총액(억) → 보통주 코드에 같은 회사 우선주 시가총액을 더한 회사 전체 시가총액."""
    cap = cap.fillna(0) if isinstance(cap, pd.Series) else cap.fillna(0)
    idx = cap.index if isinstance(cap, pd.Series) else cap.columns
    out = cap.copy()
    for c in idx:
        if c[-1] != "0":
            p = c[:5] + "0"
            if p in idx:
                if isinstance(cap, pd.Series):
                    out[p] = out[p] + cap[c]
                else:
                    out[p] = out[p] + cap[c]
    return out


def dart_apply_panel(P, cc):
    """과거 성과용 패널: 대상 종목의 PER·PBR·ROE를 그날 공시돼 있던 최근 4개 분기 실적으로 바꾼다."""
    if not cc:
        return 0
    capc = company_cap(P["시가총액(억)"]) * EOK
    dates = list(P["시가총액(억)"].index)
    n = 0
    for code in P["시가총액(억)"].columns:
        if code[-1] != "0" or code not in cc:
            continue
        tl = dart_timeline(cc[code]["c"])
        if not tl:
            continue
        s = pd.DataFrame(tl, columns=["d", "ttm", "eq", "tp"]).drop_duplicates("d", keep="last").set_index("d")
        s = s.reindex(sorted(set(s.index) | set(dates))).ffill().reindex(dates)
        ttm, eq, tp, mc = s["ttm"].astype(float), s["eq"].astype(float), s["tp"].astype(float), capc[code]
        has = ttm.notna() & eq.notna()
        if not has.any():
            continue
        P["PER"].loc[has, code] = (mc / ttm).where(ttm > 0)[has]
        P["PBR"].loc[has, code] = (mc / eq).where(eq > 0)[has]
        P["ROE"].loc[has, code] = (ttm / eq * 100).where(eq > 0)[has]
        hg = ttm.notna() & tp.notna()
        P["이익성장률"].loc[hg, code] = ((ttm / tp - 1) * 100).where(tp > 0)[hg]
        P["흑자전환"].loc[hg, code] = ((tp <= 0) & (ttm > 0)).astype(float)[hg]
        n += 1
    return n


def dart_apply_today(df, cc, day):
    """오늘 화면(CSV): 대상 종목의 PER·PBR·ROE·EPS·BPS를 오늘까지 공시된 최근 4개 분기 실적으로 바꾼다."""
    df["재무기준"] = "KRX"
    if not cc:
        return 0
    capc = company_cap(df.set_index("종목코드")["시가총액(억)"]) * EOK
    n = 0
    for i, row in df.iterrows():
        code = row["종목코드"]
        if code[-1] != "0" or code not in cc:
            continue
        tl = [x for x in dart_timeline(cc[code]["c"]) if x[0] <= day]
        if not tl or tl[-1][1] is None or tl[-1][2] is None:
            continue
        _, ttm, eq, tp = tl[-1]
        df.at[i, "이익성장률"], df.at[i, "흑자전환"] = growth_of(ttm, tp)
        mc = capc.get(code, np.nan)
        per = mc / ttm if ttm > 0 else np.nan
        pbr = mc / eq if eq > 0 else np.nan
        df.at[i, "PER"], df.at[i, "PBR"] = per, pbr
        df.at[i, "ROE"] = ttm / eq * 100 if eq > 0 else np.nan
        px = row["종가"]
        df.at[i, "EPS"] = px / per if per and per == per else (np.nan if ttm > 0 else df.at[i, "EPS"])
        df.at[i, "BPS"] = px / pbr if pbr and pbr == pbr else df.at[i, "BPS"]
        df.at[i, "재무기준"] = "DART"
        n += 1
    return n


def dart_universe(add=None):
    """DART 대상 종목 목록(과거 5년 중 한 번이라도 시총 4.5조 이상이었던 보통주)."""
    f = DART_DIR / "universe.json"
    try:
        cur = set(json.loads(f.read_text(encoding="utf-8")))
    except Exception:
        cur = set()
    if add:
        cur |= set(add)
        DART_DIR.mkdir(parents=True, exist_ok=True)
        f.write_text(json.dumps(sorted(cur)), encoding="utf-8")
    return cur


def dart_check(key):
    """실제 OpenDART 응답 모양을 확인하는 점검(검색기 계산에는 아직 쓰지 않는다). 결과는 바탕화면 텍스트 파일."""
    lines = []

    def out(x=""):
        print(x)
        lines.append(str(x))
    out(f"OpenDART 점검 결과 ({dt.datetime.now():%Y-%m-%d %H:%M}) · 검색기 v{VERSION}")
    out("인증키는 이 파일에 적지 않습니다.")
    out("=" * 60)
    t0 = time.time()
    try:
        cc = dart_corp_codes(key)
    except Exception as e:
        out(f"[1] 회사 목록(corpCode.xml) 실패: {e}")
        return lines
    out(f"[1] 회사 목록: 종목코드 있는 회사 {len(cc):,}개 ({time.time() - t0:.1f}초)")
    picks = ["005930", "000660", "005380", "105560", "032830", "035420", "000880", "207940"]
    codes = [cc[s]["c"] for s in picks if s in cc]
    names = {cc[s]["c"]: f"{s} {cc[s]['n']}" for s in picks if s in cc}
    this = dt.date.today().year
    reports = [(this, "11014", "3분기"), (this, "11012", "반기"), (this, "11013", "1분기"), (this - 1, "11011", "사업보고서")]
    out("")
    out("[2] 다중회사 주요계정(fnlttMultiAcnt) - 회사 8곳 한 번에")
    for yr, rc, nm in reports:
        t0 = time.time()
        try:
            js = dart_get("fnlttMultiAcnt.json", key, corp_code=",".join(codes), bsns_year=str(yr), reprt_code=rc)
        except Exception as e:
            out(f"  {yr} {nm}: {e}")
            continue
        rows = js.get("list", [])
        out(f"  {yr} {nm}: {len(rows)}줄 ({time.time() - t0:.1f}초)")
        if rc in ("11014", "11011"):
            keep = ("당기순이익", "자본총계", "지배", "비지배")
            for r in rows:
                if any(k in (r.get("account_nm") or "") for k in keep):
                    out(f"    {names.get(r.get('corp_code'), r.get('corp_code'))} | {r.get('fs_div')} {r.get('sj_div')} {r.get('account_nm')} | "
                        f"당기 {r.get('thstrm_amount')} 누적 {r.get('thstrm_add_amount')} | 전기 {r.get('frmtrm_amount')} | 접수 {str(r.get('rcept_no'))[:8]}")
            out("    항목 이름 목록: " + ", ".join(sorted({r.get('account_nm', '') for r in rows})))
    out("")
    out("[3] 단일회사 전체 재무제표(fnlttSinglAcntAll) - 순이익·자본 관련 항목만")
    for s in ("005930", "105560", "032830", "000880"):
        if s not in cc:
            continue
        for yr, rc, nm in reports[:1] + reports[-1:]:
            t0 = time.time()
            try:
                js = dart_get("fnlttSinglAcntAll.json", key, corp_code=cc[s]["c"], bsns_year=str(yr), reprt_code=rc, fs_div="CFS")
            except Exception as e:
                out(f"  {s} {cc[s]['n']} {yr} {nm}: {e}")
                continue
            rows = js.get("list", [])
            out(f"  {s} {cc[s]['n']} {yr} {nm}: {len(rows)}줄 ({time.time() - t0:.1f}초) 접수 {str(rows[0].get('rcept_no'))[:8] if rows else '-'}")
            for r in rows:
                aid, anm = r.get("account_id") or "", r.get("account_nm") or ""
                if r.get("sj_div") in ("IS", "CIS", "BS") and (
                        "ProfitLoss" in aid or "Equity" in aid and r.get("sj_div") == "BS" or "순이익" in anm or "지배" in anm):
                    out(f"    {r.get('sj_div')} {aid} | {anm} | 당기 {r.get('thstrm_amount')} 누적 {r.get('thstrm_add_amount')}")
    out("")
    out("[4] 100곳 한 번에 조회(지난해 사업보고서)")
    allc = [v["c"] for v in cc.values()][:100]
    t0 = time.time()
    try:
        js = dart_get("fnlttMultiAcnt.json", key, corp_code=",".join(allc), bsns_year=str(this - 1), reprt_code="11011")
        got = {r.get("corp_code") for r in js.get("list", [])}
        out(f"  {len(allc)}곳 요청 → {len(got)}곳 응답, {len(js.get('list', []))}줄 ({time.time() - t0:.1f}초)")
    except Exception as e:
        out(f"  실패: {e}")
    return lines


def dart_setup():
    """시작 메뉴 'DART 키 설정': OpenDART 인증키를 받아 확인한 뒤 암호화 저장하고, 점검 결과를 바탕화면에 만든다."""
    print("OpenDART 인증키 설정\n" + "=" * 40)
    old = dart_key()
    if old:
        ans = input("이미 저장된 키가 있습니다. 1) 다시 입력  2) 키 지우기  3) 점검만 다시 하기  (Enter = 그만두기): ").strip()
        if ans == "2":
            DART_DAT.unlink()
            print("\n지웠습니다.")
            return
        if ans == "3":
            key = old
        elif ans != "1":
            return
        else:
            old = None
    if not old:
        print("opendart.fss.or.kr > 인증키 신청/관리 > 인증키 관리 > 상세보기에 있는 40자리 키를 붙여 넣으세요.")
        print("(마우스 오른쪽 클릭 또는 Ctrl+V. 화면에 보이지 않아도 들어가고 있습니다.)")
        key = getpass.getpass("  인증키: ").strip()
        if len(key) != 40:
            print(f"\n키 길이가 40자가 아닙니다({len(key)}자). 앞뒤 공백 없이 다시 붙여 넣어 주세요.")
            return
        try:
            dart_get("company.json", key, corp_code="00126380")  # 삼성전자 기업개황으로 키 확인
        except Exception as e:
            print(f"\n키를 확인하지 못했습니다: {e}\n저장하지 않았습니다.")
            return
        save_secret(DART_DAT, {"key": key})
        print("\n키가 맞습니다. 이 PC의 내 사용자 계정에서만 풀 수 있게 암호화해 저장했습니다.")
    print("\n이어서 실제 데이터 모양을 점검합니다(1분 안팎)…\n")
    lines = dart_check(key)
    desk = desktop_dir()
    f = desk / "주식검색기_DART점검결과.txt"
    f.write_text("\n".join(lines), encoding="utf-8")
    print(f"\n결과를 저장했습니다: {f}\n이 파일을 Claude에게 보내 주세요.")
    try:
        os.startfile(f)  # type: ignore[attr-defined]
    except Exception:
        pass


# ------------------------------------------------------------ 클라우드 서버 ----
# PC에서 '클라우드 서버 설정'을 한 번 실행하면 서버에 검색기·지금까지 쌓인 데이터·로그인 정보를 옮긴다.
# 그 뒤로는 서버가 평일 정해진 시각에 수집해 휴대폰 페이지(GitHub Pages)에 올리므로 PC는 꺼 둬도 된다.
# PC에서 설치 파일을 실행하면 새 버전이 서버로 전달된다.
SERVER_DIR = "screener"          # 서버 홈 폴더 아래 설치 폴더
CRON_MARK = "# stock-screener"   # 서버 예약(crontab)에서 이 검색기 줄을 알아보는 표시
REMOTE_RUN = f"cd ~/{SERVER_DIR} && PYTHONIOENCODING=utf-8 ~/.local/bin/uv run -q --python 3.12 krx_screener_data.py"
MOVE_KEYS = ['wl', 'custom', 'flow', 'reg', 'sugDone', 'mkt', 'exPref', 'exSpac', 'exLoss', 'topN', 'sort', 'autoReload',
             'anaPer', 'anaInd', 'mk', 'themes', 'wgrp', 'wgo', 'wsort', 'wcols']  # 검색기 화면의 XKEYS와 같게

SETUP_SH = r'''#!/bin/bash
set -e
cd ~/screener
echo "[서버] 시간대를 한국 시간으로 맞춥니다."
sudo timedatectl set-timezone Asia/Seoul 2>/dev/null || { sudo ln -sf /usr/share/zoneinfo/Asia/Seoul /etc/localtime && echo Asia/Seoul | sudo tee /etc/timezone >/dev/null; } || true
if ! command -v crontab >/dev/null 2>&1; then
  echo "[서버] 예약 실행 도구(cron)를 설치합니다."
  sudo apt-get update -qq && sudo apt-get install -y -qq cron
fi
sudo systemctl restart cron 2>/dev/null || sudo systemctl restart crond 2>/dev/null || true
if [ ! -x ~/.local/bin/uv ]; then
  echo "[서버] 실행 도구(uv)를 내려받습니다."
  curl -LsSf https://astral.sh/uv/install.sh | sh >/dev/null
fi
echo "[서버] 파이썬과 필요한 프로그램을 준비합니다(처음에는 1~3분)."
PYTHONIOENCODING=utf-8 ~/.local/bin/uv run -q --python 3.12 krx_screener_data.py --server-setup
'''

REDIRECT_HTML = '''<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>국내주식 조건 검색기</title></head>
<body style="font-family:system-ui,sans-serif;padding:24px;line-height:1.6">
<p>검색기는 클라우드 서버가 갱신합니다. 휴대폰과 같은 주소로 이동합니다…</p>
<p><a id="go" href="#">바로 이동</a></p>
<script>
const DEST=__URL__,K=__KEYS__;let d=DEST;
/* 처음 한 번은 이 PC 검색기에 저장된 관심종목·설정을 주소 뒤에 붙여 넘긴다(인터넷으로 보내지 않음: # 뒤는 서버에 전송되지 않는다) */
try{if(!localStorage.getItem('krxMoved')){const s=JSON.parse(localStorage.getItem('krxScreener')||'null');
 if(s){const o={v:1};for(const k of K)if(s[k]!==undefined)o[k]=s[k];d+='#ks='+encodeURIComponent('KS1:'+btoa(unescape(encodeURIComponent(JSON.stringify(o)))))}
 localStorage.setItem('krxMoved','1')}}catch(e){}
document.getElementById('go').href=d;location.replace(d);
</script></body></html>
'''


def server_cfg():
    try:
        return json.loads(SERVER_CFG.read_text(encoding="utf-8")) if SERVER_CFG.exists() else None
    except Exception:
        return None


def ssh_exe():
    import shutil
    win = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "OpenSSH" / "ssh.exe"
    return shutil.which("ssh") or (str(win) if win.exists() else None)


def ssh_cmd(cfg, remote, tty=False):
    # 키·known_hosts는 설치 폴더 기준 상대 경로로 준다(사용자 이름이 한글이어도 SSH가 경로를 읽도록). 실행은 cwd=HERE
    return ([ssh_exe() or "ssh", "-i", SERVER_KEY.name, "-o", "StrictHostKeyChecking=accept-new",
             "-o", "UserKnownHostsFile=server_known_hosts", "-o", "ConnectTimeout=20",
             "-o", "ServerAliveInterval=30", "-o", "BatchMode=yes"]
            + (["-t"] if tty else []) + [f"{cfg['user']}@{cfg['host']}", remote])


def ssh_run(cfg, remote, tty=False, data=None, capture=False, timeout=None):
    """서버에서 명령 실행. tty=True면 서버 출력이 이 창에 그대로 보인다."""
    import subprocess
    try:
        return subprocess.run(ssh_cmd(cfg, remote, tty), input=data, capture_output=capture, timeout=timeout, cwd=str(HERE))
    except subprocess.TimeoutExpired:
        return subprocess.CompletedProcess([], 255, b"", b"timeout")
    except OSError as e:
        return subprocess.CompletedProcess([], 255, b"", str(e).encode())


def _err(r):
    return ((r.stderr or b"") + (r.stdout or b"")).decode("utf-8", "replace").strip()[-400:]


def find_key():
    """다운로드 폴더의 서버 접속 키. 오라클(ssh-key-날짜.key)·라이트세일(LightsailDefaultKey-….pem)을 먼저 고르고,
    그 밖의 .pem(예: 오라클 API 키)은 그런 키가 없을 때만 고른다. 같은 종류면 가장 최근 것."""
    dl = Path.home() / "Downloads"
    found = []
    for f in list(dl.glob("*.key")) + list(dl.glob("*.pem")):
        try:
            if b"PRIVATE KEY" in f.read_bytes()[:200]:
                n = f.name.lower()
                found.append((n.startswith("ssh-key") or n.startswith("lightsaildefaultkey"), f.stat().st_mtime, f))
        except OSError:
            pass
    return max(found, key=lambda x: (x[0], x[1]))[2] if found else None


def protect_key(path):
    """SSH는 다른 사용자도 읽을 수 있는 키를 거부하므로 내 계정만 읽게 한다."""
    import subprocess
    if sys.platform == "win32":
        subprocess.run(["icacls", str(path), "/inheritance:r", "/grant:r", f"{os.environ.get('USERNAME', '')}:F"],
                       capture_output=True)
    else:
        os.chmod(path, 0o600)


def state_files():
    """서버로 옮길 파일: 시세 캐시·DART 캐시·추천 기록 등. 비밀 정보·실행 도구·바로 가기·버전별 계산 캐시는 뺀다."""
    skip = {LOGIN_DAT.name, LOGIN_FILE.name, MOBILE_DAT.name, DART_DAT.name, SERVER_CFG.name, SERVER_KEY.name,
            "server_known_hosts", LOCK_FILE.name, ".setup_done", LOG_FILE.name,
            "oci_config", "oci_api_key.pem", "oracle_retry.json", "oracle_server.json", "oracle_retry.py",
            "notify.dat", "pagekey.dat", "actions.json", "alarm.dat"}
    for f in HERE.rglob("*"):
        rel = f.relative_to(HERE)
        if rel.parts[0] in ("uv", "__pycache__", ".venv") or not f.is_file() or rel.name in skip:
            continue
        if len(rel.parts) == 1 and f.suffix.lower() in (".bat", ".lnk", ".txt"):
            continue
        if rel.parts[0] == "krx_cache" and rel.name.startswith("build_"):
            continue
        yield f, rel.as_posix()


def upload_state(cfg, extra):
    """파일을 압축해 SSH로 흘려보내 서버에서 바로 푼다(한글 파일 이름도 그대로)."""
    import io
    import subprocess
    import tarfile
    files = list(state_files())
    total = sum(f.stat().st_size for f, _ in files)
    print(f"  파일 {len(files):,}개, {total / 1e6:,.0f}MB를 압축해 올립니다. 인터넷 속도에 따라 몇 분 걸립니다…")
    p = subprocess.Popen(ssh_cmd(cfg, f"mkdir -p ~/{SERVER_DIR} && tar -xzf - -C ~/{SERVER_DIR}"), stdin=subprocess.PIPE, cwd=str(HERE))
    try:
        with tarfile.open(fileobj=p.stdin, mode="w|gz", format=tarfile.PAX_FORMAT, encoding="utf-8") as t:
            for name, data in extra.items():
                ti = tarfile.TarInfo(name)
                ti.size, ti.mtime, ti.mode = len(data), int(time.time()), 0o644
                t.addfile(ti, io.BytesIO(data))
            done, step = 0, max(total // 5, 1)
            nxt = step
            for f, name in files:
                ti = t.gettarinfo(str(f), arcname=name)
                ti.mode, ti.uid, ti.gid, ti.uname, ti.gname = 0o644, 0, 0, "", ""
                with open(f, "rb") as fh:
                    t.addfile(ti, fh)
                done += ti.size
                if done >= nxt and done < total:
                    print(f"    {done * 100 // total}%")
                    nxt += step
        p.stdin.close()
    except OSError as e:
        print(f"  [경고] 올리는 중 연결이 끊겼습니다: {e}")
        p.kill()
        return False
    return p.wait() == 0


def push_secrets(cfg):
    """KRX 로그인·GitHub 설정·DART 키를 서버로 옮긴다. 암호화된 SSH 연결로만 보내고 화면·기록에는 남기지 않는다."""
    data = {"krx": load_login(), "mobile": load_secret(MOBILE_DAT), "dart": load_secret(DART_DAT)}
    r = ssh_run(cfg, REMOTE_RUN + " --server-import", data=json.dumps(data).encode("utf-8"), capture=True, timeout=900)
    if r.returncode != 0:
        print("  [경고] 서버로 로그인 정보를 옮기지 못했습니다:", _err(r))
        return False
    out = (r.stdout or b"").decode("utf-8", "replace").strip().splitlines()
    print("  " + (out[-1] if out else "옮겼습니다."))
    return True


def server_import():
    """(서버) PC가 보낸 로그인 정보를 서버 사용자만 읽을 수 있는 파일로 저장한다."""
    d = json.loads(sys.stdin.buffer.read().decode("utf-8") or "{}")
    got = []
    if d.get("krx"):
        save_login(*d["krx"])
        got.append("KRX 로그인")
    if d.get("mobile"):
        save_secret(MOBILE_DAT, d["mobile"])
        got.append("휴대폰 보기(GitHub)")
    if d.get("dart"):
        save_secret(DART_DAT, d["dart"])
        got.append("DART 키")
    print("서버에 저장했습니다(서버 사용자만 읽을 수 있는 파일): " + (", ".join(got) or "없음"))


def cron_lines():
    """PC 작업 스케줄러와 같은 시각(평일 07:30, 09:10, 장중 30분마다, 15:40, 20:30 / 화~토 06:10 야간선물)."""
    import shlex
    uv = os.environ.get("UV") or str(Path.home() / ".local" / "bin" / "uv")
    base = f"cd {shlex.quote(str(HERE))} && {shlex.quote(uv)} run -q --python 3.12 krx_screener_data.py"
    hours = {}
    for t in TASK_TIMES:
        hours.setdefault(int(t[:2]), []).append(int(t[3:]))
    lines = [f"{','.join(map(str, ms))} {h} * * 1-5 {base} --auto >/dev/null 2>&1 {CRON_MARK}" for h, ms in sorted(hours.items())]
    lines.append(f"10 6 * * 2-6 {base} --night >/dev/null 2>&1 {CRON_MARK}")
    lines.append(f"@reboot sleep 300; {base} --auto >/dev/null 2>&1 {CRON_MARK}")  # 서버가 다시 켜지면 한 번 따라잡기
    return lines


def set_cron(lines):
    import subprocess
    r = subprocess.run(["crontab", "-l"], capture_output=True, text=True)
    keep = [ln for ln in (r.stdout if r.returncode == 0 else "").splitlines() if CRON_MARK not in ln]
    body = "\n".join(keep + lines)
    subprocess.run(["crontab", "-"], input=body + "\n" if body else "", text=True, check=True)


def server_setup():
    """(서버) 예약 수집 등록과 상태 확인."""
    import shutil
    import subprocess
    set_cron(cron_lines())
    print("[서버] 평일 예약 수집을 등록했습니다(아침 6:10·7:30, 9:10, 장중 30분마다, 15:40, 20:30).")
    env = {k: v for k, v in os.environ.items() if k != "TZ"}
    z = subprocess.run(["date", "+%z"], capture_output=True, text=True, env=env).stdout.strip()
    print("[서버] 시간대: 한국 시간" if z == "+0900" else f"[경고] 서버 시간대가 한국 시간이 아닙니다({z}). 예약 시각이 어긋납니다.")
    try:
        mem = {ln.split(":")[0]: int(ln.split()[1]) for ln in open("/proc/meminfo") if ln.split()}
        print(f"[서버] 메모리 {mem['MemTotal'] / 1048576:.1f}GB, 디스크 남은 공간 {shutil.disk_usage(HERE).free / 1e9:.0f}GB")
    except Exception:
        pass


def write_redirect(mob):
    """PC의 검색기.html을 휴대폰 주소로 넘어가는 페이지로 바꾼다(바탕화면 '오늘의 추천 종목'이 그대로 동작)."""
    page = HERE / "검색기.html"
    page.write_text(REDIRECT_HTML.replace("__URL__", json.dumps(mobile_url(mob))).replace("__KEYS__", json.dumps(MOVE_KEYS)),
                    encoding="utf-8")
    return page


def server_sync(cfg):
    """PC에 새 버전이 설치돼 있으면 서버 검색기도 같은 버전으로 바꾼다."""
    import hashlib
    mine = Path(__file__).read_bytes()
    r = ssh_run(cfg, f"sha1sum ~/{SERVER_DIR}/krx_screener_data.py", capture=True, timeout=60)
    if r.returncode != 0:
        print(f"  [경고] 서버에 접속하지 못했습니다: {_err(r)}")
        print("  오라클 콘솔에서 서버가 '실행 중(Running)'인지 확인하세요.")
        return False
    if hashlib.sha1(mine).hexdigest() in r.stdout.decode("utf-8", "replace"):
        return True
    r = ssh_run(cfg, f"cd ~/{SERVER_DIR} && cat > krx_screener_data.py.new && mv krx_screener_data.py.new krx_screener_data.py",
                data=mine, capture=True, timeout=120)
    if r.returncode != 0:
        print(f"  [경고] 서버 업데이트에 실패했습니다: {_err(r)}")
        return False
    ssh_run(cfg, REMOTE_RUN + " --server-setup", capture=True, timeout=900)  # 예약 시각이 바뀌었을 수 있으니 다시 등록
    print(f"  서버 검색기를 v{VERSION}(으)로 업데이트했습니다.")
    return True


def server_revert(cfg, quiet=False):
    """서버 예약 수집을 끄고 PC 자동 수집을 다시 켠다."""
    r = ssh_run(cfg, REMOTE_RUN + " --server-stop", capture=True, timeout=300)
    if r.returncode != 0:
        print("  [참고] 서버에 접속하지 못해 서버 예약은 그대로입니다. 오라클 콘솔에서 서버를 중지(Stop)하세요.")
    try:
        SERVER_CFG.unlink()
    except OSError:
        pass
    register_task()
    if not quiet:
        print("\n서버 수집을 끄고 PC 자동 수집을 다시 켰습니다.\n'추천 종목 새로 받기'를 한 번 실행하면 PC 검색기 화면도 다시 만들어집니다.")


MIG_TASK = "주식검색기 클라우드 서버 옮기기"
MIG_LOG = HERE / "클라우드_서버_옮기기_기록.txt"


def server_install(unattended=False):
    """시작 메뉴 '클라우드 서버 설정'(PC에서 실행). unattended=True: '오라클 서버 자동 시도'가 서버를 잡은 뒤
    사람 없이 이어서 실행(질문 없음, 키·IP는 oracle_server.json에서). 돌려주는 값: 옮기기 성공 여부."""
    print("클라우드 서버 설정" + (" (자동)" if unattended else "") + "\n" + "=" * 40)
    if ACTIONS_CFG.exists():
        print("지금은 GitHub 자동 실행이 수집하고 있습니다(PC를 꺼도 갱신됨). 서버로 옮기려면 먼저 'PC 꺼도 자동 갱신 설정'에서 끄세요.")
        return False
    old = server_cfg()
    if old and unattended:
        print(f"이미 서버 {old['host']}이(가) 수집하고 있습니다.")
        return True
    if old:
        print(f"지금은 서버 {old['host']}이(가) 수집하고 있습니다.")
        ans = input("1) 서버에 다시 설치  2) 서버 수집을 끄고 PC 수집으로 되돌리기  (Enter = 그만두기): ").strip()
        if ans == "2":
            server_revert(old)
            return False
        if ans != "1":
            return False
    if not ssh_exe():
        print("\n이 PC에 SSH 프로그램이 없습니다.\n설정 > 시스템 > 선택적 기능 > 기능 추가에서 'OpenSSH 클라이언트'를 설치한 뒤 다시 실행하세요.")
        return False
    mob = load_secret(MOBILE_DAT)
    if not mob:
        print("\n휴대폰 보기 설정이 먼저 필요합니다. 시작 메뉴 > 주식검색기 > 휴대폰 보기 설정을 먼저 해 주세요.")
        return False
    if not load_login():
        print("\nKRX 로그인 정보가 없습니다. '추천 종목 새로 받기'를 먼저 한 번 실행해 주세요.")
        return False
    # 접속 키와 주소
    if unattended:
        try:
            o = json.loads((HERE / "oracle_server.json").read_text(encoding="utf-8"))
            key, host = Path(o["key"]), o["host"]
        except Exception:
            print("자동 시도 결과(oracle_server.json)에 키나 IP가 없습니다.")
            return False
        if not key.exists():
            print(f"서버 접속 키 파일이 없습니다: {key}")
            return False
        print(f"서버 {host}, 키 {key.name}")
    elif old and SERVER_KEY.exists():
        key, host = SERVER_KEY, old["host"]
        print(f"\n지난번 키와 주소({host})를 그대로 씁니다.")
    else:
        key = find_key()
        if key:
            a = input(f"\n서버 접속 키: 다운로드 폴더의 {key.name}\n  맞으면 Enter, 다른 파일이면 그 파일을 이 창에 끌어다 놓고 Enter: ").strip().strip('"')
        else:
            a = input("\n오라클에서 받은 개인 키 파일(ssh-key-날짜.key)을 이 창에 끌어다 놓고 Enter: ").strip().strip('"')
        if a:
            key = Path(a)
        if not key or not key.exists():
            print("\n키 파일을 찾지 못했습니다. 다시 실행해 주세요.")
            return False
        import re
        auto = None
        try:  # '오라클 서버 자동 시도'가 서버를 잡았으면 IP를 기억해 둔다
            auto = json.loads((HERE / "oracle_server.json").read_text(encoding="utf-8")).get("host")
        except Exception:
            pass
        if auto:
            host = input(f"서버의 공용 IP 주소: {auto} (자동 시도가 잡은 서버). 맞으면 Enter, 다르면 입력: ").strip() or auto
        else:
            host = input("서버의 공용 IP 주소(Public IP address, 예: 203.0.113.10): ").strip()
        if not re.fullmatch(r"\d{1,3}(\.\d{1,3}){3}", host):
            print("\nIP 주소 모양이 아닙니다(숫자 네 묶음). 오라클 콘솔의 인스턴스 화면에서 'Public IP address'를 복사해 주세요.")
            return False
    data = key.read_bytes()
    if b"PRIVATE KEY" not in data[:200]:
        print("\n개인 키가 아닙니다. 이름 끝이 .pub가 아닌 파일(ssh-key-날짜.key)을 골라 주세요.")
        return False
    if key != SERVER_KEY:
        if SERVER_KEY.exists():
            SERVER_KEY.unlink()
        SERVER_KEY.write_bytes(data)
    protect_key(SERVER_KEY)

    print("\n[1/5] 서버에 접속합니다…")
    cfg, err = None, ""
    for n in range(20 if unattended else 1):  # 막 만든 서버는 부팅에 몇 분 걸린다(자동이면 최대 15분 기다림)
        for user in ("ubuntu", "opc"):  # 우분투 이미지는 ubuntu, 오라클 리눅스 이미지는 opc
            c = {"host": host, "user": user}
            r = ssh_run(c, "echo ok", capture=True, timeout=90)
            if r.returncode == 0 and b"ok" in (r.stdout or b""):
                cfg = c
                break
            err = _err(r)
        if cfg:
            break
        if unattended:
            time.sleep(45)
    if not cfg:
        print(f"  접속하지 못했습니다: {err}")
        print("  - 오라클 콘솔에서 서버가 '실행 중(Running)'인지, IP 주소가 맞는지 확인하세요.")
        print("  - 서버를 방금 만들었다면 1~2분 뒤 다시 실행해 보세요.")
        print("  - 키 파일이 이 서버를 만들 때 받은 것인지 확인하세요.")
        return False
    print(f"  접속했습니다({cfg['user']}@{host}).")

    print("\n[2/5] 검색기와 지금까지 쌓인 데이터(시세·추천 기록)를 서버로 올립니다.")
    if unattended:  # PC 수집이 돌고 있으면 끝날 때까지 기다렸다가 올린다(쓰는 중인 파일을 올리지 않게)
        for _ in range(60):
            if not (LOCK_FILE.exists() and time.time() - LOCK_FILE.stat().st_mtime < 900):
                break
            time.sleep(30)
    moved = {"id": "moved-" + dt.datetime.now().strftime("%Y%m%d%H%M"),
             "m": f"검색기를 클라우드 서버로 옮겼습니다({dt.datetime.now():%m.%d %H:%M}). 이제 PC를 꺼도 정해진 시각에 갱신됩니다.",
             "until": (dt.date.today() + dt.timedelta(days=3)).isoformat()}
    if not upload_state(cfg, {"server_setup.sh": SETUP_SH.encode("utf-8"),
                              "notice.json": json.dumps(moved, ensure_ascii=False).encode("utf-8")}):
        print("\n올리지 못했습니다. 인터넷 연결을 확인하고 다시 실행해 주세요.")
        return False

    print("\n[3/5] 서버를 준비합니다(시간대·실행 도구·예약 수집).")
    r = ssh_show(cfg, f"bash ~/{SERVER_DIR}/server_setup.sh", unattended, 1800)
    if r.returncode != 0:
        print("\n서버 준비에 실패했습니다. 이 창의 메시지를 캡처해 Claude에게 보내 주세요.")
        ssh_run(cfg, REMOTE_RUN + " --server-stop", capture=True, timeout=300)
        return False

    print("\n[4/5] 로그인 정보와 키를 서버로 옮깁니다(암호화된 연결로만 보냅니다).")
    if not push_secrets(cfg):
        ssh_run(cfg, REMOTE_RUN + " --server-stop", capture=True, timeout=300)
        return False
    SERVER_CFG.write_text(json.dumps(cfg), encoding="utf-8")
    unregister_tasks()
    print("  PC 자동 수집을 껐습니다. 이제 서버가 수집합니다.")

    print("\n[5/5] 서버에서 첫 수집을 해 봅니다(몇 분 걸립니다).\n")
    r = ssh_show(cfg, REMOTE_RUN + " --no-open", unattended, 5400)
    if r.returncode != 0:
        print("\n서버에서 수집하지 못했습니다. 이 창의 메시지를 캡처해 Claude에게 보내 주세요.")
        server_revert(cfg, quiet=True)
        print("PC 자동 수집을 다시 켰습니다. 원인을 고칠 때까지는 예전처럼 PC가 수집합니다.")
        return False
    page = write_redirect(mob)
    print("\n" + "=" * 40)
    print("완료했습니다. 이제 PC를 꺼 둬도 서버가 평일 정해진 시각에 갱신합니다.")
    print(f"  주소(휴대폰과 같음): {mobile_url(mob)}")
    print("  바탕화면 '오늘의 추천 종목'을 열면 이 주소로 넘어갑니다. 처음 한 번은 PC 검색기의 관심종목·설정도 함께 옮겨집니다.")
    print("  검색기 업데이트가 나오면 PC에서 설치 파일만 실행하면 서버에도 전달됩니다.")
    if not unattended:
        try:
            webbrowser.open(page.as_uri())
        except Exception:
            pass
    return True


def ssh_show(cfg, remote, unattended, timeout):
    """서버 명령 실행. 사람이 보고 있으면 출력을 창에 그대로, 자동 실행이면 모아서 기록 파일로."""
    if not unattended:
        return ssh_run(cfg, remote, tty=True)
    import re
    r = ssh_run(cfg, remote, capture=True, timeout=timeout)
    out = ((r.stdout or b"") + (r.stderr or b"")).decode("utf-8", "replace")
    print(re.sub(r"(ID:\s*)\S+", r"\1***", out)[-20000:])
    return r


def schedule_migration():
    """'오라클 서버 자동 시도'가 서버를 잡으면 부른다: 1분 뒤 자동 옮기기를 한 번 실행하는 일정(최대 3시간)."""
    uv = HERE / "uv" / "uv.exe"
    if uv.exists():
        exe = "powershell.exe"
        arg = ('-NoProfile -WindowStyle Hidden -Command '
               '"& .\\uv\\uv.exe run --python 3.12 krx_screener_data.py --server-install --unattended"')
    else:
        exe, arg = sys.executable, "krx_screener_data.py --server-install --unattended"
    return ps(f"$a=New-ScheduledTaskAction -Execute {q(exe)} -Argument {q(arg)} -WorkingDirectory {q(HERE)};"
              "$t=New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1);"
              "$s=New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Hours 3) "
              "-AllowStartIfOnBatteries -DontStopIfGoingOnBatteries;"
              f"Register-ScheduledTask -TaskName {q(MIG_TASK)} -Action $a -Trigger $t -Settings $s -Force | Out-Null")


def after_unattended(ok):
    """자동 옮기기를 마친 뒤: 결과를 바탕화면에 남기고 알림 창을 띄우고, 한 번짜리 일정을 지운다."""
    if ok:
        text = ("검색기를 클라우드 서버로 옮겼습니다.\n\n이제 PC를 꺼 둬도 서버가 평일 정해진 시각에 갱신합니다.\n"
                "휴대폰 주소는 그대로입니다. 휴대폰 화면 위쪽에도 사흘 동안 안내가 표시됩니다.")
    else:
        text = ("오라클 서버는 잡았지만 자동으로 옮기지 못했습니다. 지금은 예전처럼 PC가 수집합니다.\n\n"
                "시작 메뉴 > 주식검색기 > '클라우드 서버 설정'을 직접 실행해 보시고, 안 되면 설치 폴더의\n"
                f"'{MIG_LOG.name}' 내용을 Claude에게 보내 주세요.")
    try:
        (desktop_dir() / "클라우드_서버_옮기기_결과.txt").write_text(text, encoding="utf-8")
    except OSError:
        pass
    ps(f"Unregister-ScheduledTask -TaskName {q(MIG_TASK)} -Confirm:$false -ErrorAction SilentlyContinue")
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, text, "주식검색기 - 클라우드 서버", 0x40 | 0x40000)
    except Exception:
        pass


def server_pc_run():
    """서버 수집 모드의 PC에서 '추천 종목 새로 받기'(또는 설치 파일): 서버 업데이트 → 서버에서 지금 수집 → 주소 열기."""
    cfg, mob = server_cfg(), load_secret(MOBILE_DAT)
    print(f"이 PC는 클라우드 서버({cfg['host']})가 갱신하는 페이지를 봅니다.")
    if server_sync(cfg):
        print("서버에서 지금 최신 데이터를 받습니다(1~5분)…\n")
        r = ssh_run(cfg, REMOTE_RUN + " --no-open", tty=True)
        if r.returncode != 0:
            print("\n[경고] 서버 수집이 끝나지 않았습니다. 시작 메뉴 > 주식검색기 자가 진단으로 확인해 주세요.")
    page = write_redirect(mob) if mob else HERE / "검색기.html"
    first_run_setup(page)
    if "--no-open" not in sys.argv:
        webbrowser.open(page.as_uri())  # 넘어가는 페이지를 거쳐야 처음 한 번 설정이 옮겨진다


def server_diagnose():
    """서버 수집 모드의 PC에서 자가 진단: 서버의 진단 결과를 받아 바탕화면에 저장한다."""
    cfg = server_cfg()
    print(f"클라우드 서버({cfg['host']})를 진단합니다(1분 안팎)…\n")
    r = ssh_run(cfg, REMOTE_RUN + " --diagnose", capture=True, timeout=900)
    import re
    txt = (r.stdout or b"").decode("utf-8", "replace")
    k = txt.find("주식검색기 자가 진단 결과")
    txt = re.sub(r"(ID:\s*)\S+", r"\1***", txt[k:] if k >= 0 else txt).strip()  # KRX 아이디는 가림
    if not txt:
        txt = ("[확인 필요] 서버에 접속하지 못했습니다: " + _err(r) +
               "\n오라클 콘솔에서 서버가 '실행 중(Running)'인지 확인하세요. 꺼져 있었다면 [Start]로 다시 켜면 됩니다.")
    text = f"PC v{VERSION} · 클라우드 서버 {cfg['user']}@{cfg['host']}\n{txt}"
    print(text)
    f = desktop_dir() / "주식검색기_진단결과.txt"
    f.write_text(text, encoding="utf-8")
    print(f"\n결과를 저장했습니다: {f}")
    try:
        os.startfile(f)  # type: ignore[attr-defined]
    except Exception:
        pass


def desktop_dir():
    if sys.platform != "win32":
        return HERE
    try:
        d = Path(ps_out("[Environment]::GetFolderPath('Desktop')") or HERE)
        return d if d.exists() else HERE
    except Exception:
        return HERE


def _pause_win():
    if sys.platform == "win32":
        input("\nEnter를 누르면 창이 닫힙니다.")


# ------------------------------------------------- PC 꺼도 자동 갱신(GitHub Actions) ----
# 휴대폰 보기에 쓰는 GitHub 저장소의 'Actions'(GitHub 서버의 예약 실행, 공개 저장소는 무료)가 PC 대신 정해진 시각에 수집·업로드한다.
# PC는 설정·업데이트 전달·진단만 한다. 비밀 정보(KRX 로그인·토큰·DART 키)는 저장소의 암호화된 비밀값(Secrets)으로만 넘기고,
# 실행 기록에서는 GitHub이 그 값을 가린다. 쌓인 데이터는 GitHub 캐시에 두고 실행마다 이어 쓴다.
ACTIONS_CFG = HERE / "actions.json"   # PC에만: GitHub이 수집을 맡고 있음(저장소 이름·켠 날, 비밀 아님)
GHA_FILE = "screener.yml"
GHA_WF = ".github/workflows/" + GHA_FILE
GHA_SCRIPT = ".github/screener/krx_screener_data.py"
SEED_TAG, REC_TAG = "screener-seed", "screener-records"   # 처음 옮길 데이터·기록 백업(초안 릴리스: 저장소 관리자만 보임)
SEED_PART = 90 * 1024 * 1024
REC_FILES = ("추천기록.csv", "신뢰계수_기록.csv", "한장_기록.json", "추천값.json", "추천값_기록.csv")
GH_UPLOADS = os.environ.get("SCREENER_GH_UPLOADS") or "https://uploads.github.com"
NIGHT_CRON = "13 21 * * 1-5"
TOKEN_HELP = """  GitHub 토큰에 권한을 더해야 합니다(토큰 값은 그대로라 다시 붙여 넣지 않아도 됩니다).
    1) github.com 오른쪽 위 프로필 사진 > Settings > 왼쪽 맨 아래 Developer settings
       > Personal access tokens > Fine-grained tokens
    2) 휴대폰 보기에 쓰는 토큰 이름을 누르고 [Edit]
    3) Repository permissions에서 다음 네 가지를 'Read and write'로 바꿉니다.
         Actions · Contents(이미 되어 있음) · Secrets · Workflows
    4) 맨 아래 [Update]를 누른 뒤 이 설정을 다시 실행하세요."""

WF_TEXT = r'''# 주식검색기 자동 수집 — PC의 'PC 꺼도 자동 갱신 설정'이 만든 파일입니다. 고치지 마세요(설정·업데이트 때 덮어씁니다).
# 비밀 정보는 이 파일에 없고 저장소 Settings > Secrets에 암호화돼 있습니다.
name: 주식검색기 자동 수집
run-name: ${{ github.event_name == 'schedule' && '예약 수집' || (inputs.tag == 'ext' && format('{0} 알람', inputs.mode)) || format('{0} {1}', inputs.mode, inputs.tag) }}
on:
  workflow_dispatch:
    inputs:
      mode:
        description: "run(수집) / test(접속 시험) / night(야간선물) / ping(알람 확인, 아무것도 안 함)"
        required: false
        default: "run"
      tag:
        description: "PC가 이 실행을 알아보는 표시(ext = 바깥 알람)"
        required: false
        default: ""
__SCHEDULE__permissions:
  contents: read
concurrency:  # 수집은 한 번에 하나씩(겹치면 뒤의 것이 기다림). 알람 확인(ping)은 기다리는 수집을 밀어내지 않게 따로
  group: ${{ inputs.mode == 'ping' && 'screener-ping' || 'screener' }}
  cancel-in-progress: false
jobs:
  collect:
    runs-on: ubuntu-latest
    timeout-minutes: 330
    env:
      TZ: Asia/Seoul
      PYTHONIOENCODING: utf-8
      PYTHONUNBUFFERED: "1"
    steps:
      - name: 실행할지 확인
        id: gate
        env:
          GH_TOKEN: ${{ github.token }}
          EVENT: ${{ github.event_name }}
          IN_MODE: ${{ inputs.mode }}
          IN_TAG: ${{ inputs.tag }}
          EXT_OK: "__EXTOK__"
        run: |
          # 바깥 알람(tag=ext)과 GitHub 예약(schedule)이 같은 시각에 둘 다 오면 한 번만 수집한다.
          # PC가 시킨 실행은 언제나 수집한다. 확인이 안 되면(접속 실패 등) 수집하는 쪽으로 둔다.
          go=1
          if [ "$IN_MODE" = "ping" ]; then
            go=0; echo "알람 확인용 실행입니다. 아무것도 하지 않고 끝냅니다."
          elif [ "$IN_TAG" = "ext" ] && [ "$EXT_OK" != "1" ]; then
            go=0; echo "GitHub 자동 수집이 꺼져 있어 바깥 알람을 무시합니다."
          elif [ "$EVENT" = "schedule" ] || [ "$IN_TAG" = "ext" ]; then
            last=$(curl -fsS -m 20 --retry 2 -H "Authorization: Bearer $GH_TOKEN" -H "Accept: application/vnd.github+json" \
              "$GITHUB_API_URL/repos/$GITHUB_REPOSITORY/commits/$GITHUB_REF_NAME" \
              | python3 -c 'import json,sys; c=json.load(sys.stdin)["commit"]; print(c["committer"]["date"] if c["message"].startswith("검색기 20") else "")' 2>/dev/null || true)
            ts=""
            if [ -n "$last" ]; then ts=$(date -u -d "$last" +%s 2>/dev/null || true); fi
            if [ -n "$ts" ]; then
              age=$(( $(date -u +%s) - ts ))
              if [ "$age" -ge -120 ] && [ "$age" -lt 900 ]; then
                go=0; echo "$(( (age < 0 ? 0 : age) / 60 ))분 전에 이미 수집해 올렸으므로 건너뜁니다(같은 시각 중복 방지)."
              fi
            fi
          fi
          echo "go=$go" >> "$GITHUB_OUTPUT"
      - name: 검색기 프로그램 받기
        if: ${{ steps.gate.outputs.go == '1' }}
        env:
          GH_TOKEN: ${{ github.token }}
        run: |
          mkdir -p work
          curl -fsSL --retry 3 -H "Authorization: Bearer $GH_TOKEN" -H "Accept: application/vnd.github.raw" \
            "$GITHUB_API_URL/repos/$GITHUB_REPOSITORY/contents/.github/screener/krx_screener_data.py?ref=$GITHUB_REF_NAME" \
            -o krx_screener_data.py
          pipx install uv >/dev/null 2>&1 || python3 -m pip install --user --break-system-packages -q uv
      - name: 지난 데이터 불러오기
        if: ${{ steps.gate.outputs.go == '1' && inputs.mode != 'test' }}
        uses: actions/cache/restore@v5
        with:
          path: work
          key: screener-${{ github.run_id }}
          restore-keys: screener-
      - name: 수집
        if: ${{ steps.gate.outputs.go == '1' }}
        timeout-minutes: 300
        env:
          KRX_ID: ${{ secrets.KRX_ID }}
          KRX_PW: ${{ secrets.KRX_PW }}
          PUB_TOKEN: ${{ secrets.PUB_TOKEN }}
          PUB_PATH: ${{ secrets.PUB_PATH }}
          DART_KEY: ${{ secrets.DART_KEY }}
          NTFY_TOPIC: ${{ secrets.NTFY_TOPIC }}
          PAGE_KEY: ${{ secrets.PAGE_KEY }}
          MODE: ${{ inputs.mode || (github.event.schedule == '__NIGHT__' && 'night') || 'run' }}
        run: |
          cp krx_screener_data.py work/
          cd work
          rm -f save.flag .running notified.flag
          uv run -q --python 3.12 krx_screener_data.py --actions "$MODE"
      - name: 실패 알림
        if: ${{ failure() && hashFiles('work/notified.flag') == '' }}
        env:
          NTFY_TOPIC: ${{ secrets.NTFY_TOPIC }}
        run: |
          if [ -n "$NTFY_TOPIC" ]; then
            printf '{"topic":"%s","title":"주식검색기 수집이 비정상 종료","message":"GitHub 실행이 중간에 멈췄습니다(시간 초과 등). 다음 예약 때 다시 시도합니다. 계속되면 PC에서 자가 진단을 실행하세요.","tags":["warning"]}' "$NTFY_TOPIC" \
              | curl -fsS -m 20 -H "Content-Type: application/json" -d @- https://ntfy.sh >/dev/null || true
          fi
      - name: 데이터 저장
        if: ${{ always() && hashFiles('work/save.flag') != '' }}
        uses: actions/cache/save@v5
        with:
          path: work
          key: screener-${{ github.run_id }}-${{ github.run_attempt }}
'''
WF_SCHEDULE = '''  schedule:  # 한국 시간 = 세계 표준시(UTC) + 9시간. GitHub 예약 실행은 몇 분~수십 분 늦거나 드물게 건너뛸 수 있다
    - cron: "27 22 * * 0-4"     # 월~금 07:27
    - cron: "7,37 0-5 * * 1-5"  # 09:07 ~ 14:37, 30분마다
    - cron: "7 6 * * 1-5"       # 15:07
    - cron: "43 6 * * 1-5"      # 15:43 장 마감 뒤
    - cron: "33 11 * * 1-5"     # 20:33 확정 자료(월간 추천 교체일 목록은 이 자료로 고정)
    - cron: "__NIGHT__"     # 화~토 06:13 지난밤 야간선물
'''


def actions_yaml(schedule=True):
    """예약 실행 파일. schedule=False면 직접 실행(시험·첫 수집)만 되는 판(바깥 알람도 무시)."""
    return (WF_TEXT.replace("__SCHEDULE__", WF_SCHEDULE if schedule else "").replace("__NIGHT__", NIGHT_CRON)
            .replace("__EXTOK__", "1" if schedule else "0"))


def actions_cfg():
    try:
        return json.loads(ACTIONS_CFG.read_text(encoding="utf-8")) if ACTIONS_CFG.exists() else None
    except Exception:
        return None


import urllib.request  # noqa: E402


class _GhNoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):  # 내려받기 주소로 넘길 때 토큰을 따라 보내지 않게 직접 처리
        return None


def gh_call(method, path, token, body=None, data=None, ctype="application/json", accept="application/vnd.github+json",
            timeout=60, host=None):
    """GitHub API 호출. 오류를 던지지 않고 (상태 번호, 헤더, 바이트)를 돌려준다(접속 실패는 상태 0). 토큰은 헤더에만 쓴다."""
    import urllib.error
    import urllib.request
    global GH_TOKEN_EXP
    url = path if path.startswith("http") else (host or GH_API) + path
    if body is not None:
        data = json.dumps(body).encode("utf-8")
    h = {"Accept": accept, "X-GitHub-Api-Version": "2022-11-28", "User-Agent": "stock-screener"}
    if token:
        h["Authorization"] = f"Bearer {token}"
    if data is not None:
        h["Content-Type"] = ctype
    req = urllib.request.Request(url, method=method, data=data, headers=h)
    try:
        with urllib.request.build_opener(_GhNoRedirect).open(req, timeout=timeout) as r:
            GH_TOKEN_EXP = r.headers.get("github-authentication-token-expiration") or GH_TOKEN_EXP
            return r.status, r.headers, r.read()
    except urllib.error.HTTPError as e:
        try:
            raw = e.read()
        except Exception:
            raw = b""
        return e.code, e.headers, raw
    except Exception as e:  # 접속 실패·시간 초과
        return 0, {}, f"{type(e).__name__}: {e}".encode("utf-8", "replace")


def gh_j(method, path, token, body=None, ok=(200, 201, 204), what="GitHub", **kw):
    """JSON API. 실패하면 사람이 읽을 수 있는 이유로 RuntimeError."""
    st, hd, raw = gh_call(method, path, token, body=body, **kw)
    if st in ok:
        try:
            return json.loads(raw.decode("utf-8")) if raw else {}
        except ValueError:
            return {}
    msg = ""
    try:
        msg = json.loads(raw.decode("utf-8")).get("message", "")
    except Exception:
        msg = raw.decode("utf-8", "replace")[:200]
    raise GhError(st, f"{what}: HTTP {st} {msg}".strip())


class GhError(RuntimeError):
    def __init__(self, status, msg):
        self.status = status
        super().__init__(msg)


def gh_fetch(url, timeout=600):
    """다른 주소로 넘겨받은 내려받기 주소(서명이 들어 있음)를 토큰 없이 받는다."""
    import urllib.request
    with urllib.request.urlopen(urllib.request.Request(url, headers={"User-Agent": "stock-screener"}), timeout=timeout) as r:
        return r.read()


def gh_download(path, token, accept="application/vnd.github+json", timeout=600):
    """302로 넘겨주는 API(실행 기록·릴리스 파일)를 받아 바이트로."""
    for _ in range(3):
        st, hd, raw = gh_call("GET", path, token, accept=accept, timeout=timeout)
        if st in (301, 302, 303, 307, 308) and hd.get("Location"):
            return gh_fetch(hd["Location"], timeout)
        if st == 200:
            return raw
        if st in (0, 404, 500, 502, 503):  # 막 끝난 실행의 기록은 잠깐 404일 수 있다
            time.sleep(5)
            continue
        break
    raise GhError(st, f"내려받기 실패: HTTP {st}")


def gh_repo(mob):
    return f"/repos/{mob['owner']}/{mob['repo']}"


def gh_branch(mob):
    return gh_j("GET", gh_repo(mob), mob["token"], what="저장소 확인").get("default_branch") or "main"


def gh_author(owner):
    """공개 저장소의 커밋 기록에 가입 메일이 드러나지 않게, 작성자를 GitHub 익명 주소로 적는다."""
    return {"name": "stock-screener", "email": f"{owner}@users.noreply.github.com"}


def gh_commit(mob, files, message, branch=None):
    """저장소에 파일을 올리는 커밋 하나(지금 내용 위에 덧붙임). files: {경로: 바이트}. 휴대폰 페이지 올리기와 겹치면 다시 시도."""
    import base64
    tok, rp = mob["token"], gh_repo(mob)
    branch = branch or gh_branch(mob)
    for attempt in range(3):
        head = gh_j("GET", f"{rp}/git/ref/heads/{branch}", tok, what="브랜치 확인")["object"]["sha"]
        base = gh_j("GET", f"{rp}/git/commits/{head}", tok, what="커밋 확인")["tree"]["sha"]
        entries = []
        for path, data in files.items():
            sha = gh_j("POST", f"{rp}/git/blobs", tok, {"content": base64.b64encode(data).decode(), "encoding": "base64"},
                       what="파일 올리기", timeout=300)["sha"]
            entries.append({"path": path, "mode": "100644", "type": "blob", "sha": sha})
        tree = gh_j("POST", f"{rp}/git/trees", tok, {"base_tree": base, "tree": entries}, what="파일 목록 만들기")["sha"]
        commit = gh_j("POST", f"{rp}/git/commits", tok, {"message": message, "tree": tree, "parents": [head],
                                                        "author": gh_author(mob["owner"]), "committer": gh_author(mob["owner"])},
                      what="커밋 만들기")["sha"]
        st, _, raw = gh_call("PATCH", f"{rp}/git/refs/heads/{branch}", tok, body={"sha": commit, "force": False})
        if st == 200:
            return commit
        if st == 422 and attempt < 2:  # 그사이 휴대폰 페이지가 올라가 브랜치가 바뀜 → 처음부터 다시
            time.sleep(3)
            continue
        msg = ""
        try:
            msg = json.loads(raw.decode("utf-8")).get("message", "")
        except Exception:
            pass
        raise GhError(st, f"저장소에 올리지 못했습니다: HTTP {st} {msg}".strip())
    raise GhError(422, "저장소에 올리지 못했습니다(다른 업로드와 계속 겹침)")


def gh_file_sha(mob, path, branch):
    st, _, raw = gh_call("GET", f"{gh_repo(mob)}/contents/{path}?ref={branch}", mob["token"])
    if st != 200:
        return None
    try:
        return json.loads(raw.decode("utf-8")).get("sha")
    except ValueError:
        return None


def gh_set_secrets(mob, values):
    """저장소 비밀값 등록(GitHub 공개 키로 암호화해서 보낸다. 등록한 값은 GitHub에서도 다시 볼 수 없다)."""
    import base64
    from nacl import encoding, public
    rp, tok = gh_repo(mob), mob["token"]
    key = gh_j("GET", f"{rp}/actions/secrets/public-key", tok, what="비밀값 열쇠 받기")
    box = public.SealedBox(public.PublicKey(key["key"].encode(), encoding.Base64Encoder()))
    for name, val in values.items():
        enc = base64.b64encode(box.encrypt(str(val).encode("utf-8"))).decode()
        gh_j("PUT", f"{rp}/actions/secrets/{name}", tok, {"encrypted_value": enc, "key_id": key["key_id"]}, what=f"비밀값 {name} 등록")


def gh_dispatch(mob, mode, branch, wait_new=60):
    """예약 실행 파일을 지금 한 번 실행. 돌려주는 값: 그 실행(run) 정보."""
    import secrets as _sec
    rp, tok = gh_repo(mob), mob["token"]
    tag = _sec.token_hex(4)
    t_end = time.time() + wait_new
    while True:  # 방금 올린 실행 파일은 GitHub이 알아보기까지 몇 초 걸린다
        st, _, raw = gh_call("POST", f"{rp}/actions/workflows/{GHA_FILE}/dispatches", tok,
                             body={"ref": branch, "inputs": {"mode": mode, "tag": tag}})
        if st == 204 or st == 200:
            break
        if st in (404, 422) and time.time() < t_end:
            time.sleep(5)
            continue
        msg = ""
        try:
            msg = json.loads(raw.decode("utf-8")).get("message", "")
        except Exception:
            pass
        raise GhError(st, f"GitHub 실행을 시작하지 못했습니다: HTTP {st} {msg}".strip())
    title = f"{mode} {tag}"
    for _ in range(36):  # 실행 목록에 나타날 때까지(최대 3분)
        time.sleep(5)
        runs = gh_j("GET", f"{rp}/actions/workflows/{GHA_FILE}/runs?event=workflow_dispatch&per_page=20", tok,
                    what="실행 목록").get("workflow_runs", [])
        for r in runs:
            if (r.get("display_title") or r.get("name") or "").strip() == title:
                return r
    raise GhError(0, "GitHub 실행이 목록에 나타나지 않았습니다. 잠시 뒤 다시 해 보세요.")


def gh_wait(mob, run, minutes, label):
    """실행이 끝날 때까지 기다리며 진행 단계를 보여 준다. 돌려주는 값: 끝난 실행 정보(시간 초과면 그때 상태)."""
    rp, tok = gh_repo(mob), mob["token"]
    t0, shown, last_tick = time.time(), None, 0
    while time.time() - t0 < minutes * 60:
        try:
            run = gh_j("GET", f"{rp}/actions/runs/{run['id']}", tok, what="실행 상태")
        except Exception as e:
            print(f"  (상태 확인 실패, 다시 봅니다: {e})")
            time.sleep(15)
            continue
        if run.get("status") == "completed":
            print(f"  {label}: 끝났습니다({(time.time() - t0) / 60:.0f}분).")
            return run
        step = "GitHub 서버 차례를 기다리는 중" if run.get("status") in ("queued", "waiting", "pending", "requested") else "실행 중"
        try:
            jobs = gh_j("GET", f"{rp}/actions/runs/{run['id']}/jobs", tok, what="작업 상태").get("jobs", [])
            for s in (jobs[0].get("steps") or []) if jobs else []:
                if s.get("status") == "in_progress":
                    step = f"실행 중: {s.get('name')}"
        except Exception:
            pass
        if step != shown or time.time() - last_tick > 180:
            print(f"  [{(time.time() - t0) / 60:3.0f}분] {step}")
            shown, last_tick = step, time.time()
        time.sleep(10)
    print(f"  {label}: {minutes}분이 지나도 끝나지 않았습니다.")
    return run


def gh_run_log(mob, run, keep=("[시험]", "[경고]", "[오류]", "[KRX", "Error", "error:", "실패", "Traceback")):
    """실행 기록에서 사람이 볼 줄만 골라 준다."""
    import re
    try:
        jobs = gh_j("GET", f"{gh_repo(mob)}/actions/runs/{run['id']}/jobs", mob["token"], what="작업 목록").get("jobs", [])
        if not jobs:
            return []
        txt = gh_download(f"{gh_repo(mob)}/actions/jobs/{jobs[0]['id']}/logs", mob["token"]).decode("utf-8", "replace")
    except Exception as e:
        return [f"(실행 기록을 받지 못했습니다: {e})"]
    out = []
    for ln in txt.splitlines():
        ln = re.sub(r"^\S*Z ", "", ln).rstrip()
        if any(k in ln for k in keep) and not ln.startswith("##[group]"):
            out.append(ln[:300])
    return out[-40:]


def gh_releases(mob, tag):
    try:
        rs = gh_j("GET", f"{gh_repo(mob)}/releases?per_page=100", mob["token"], what="릴리스 목록")
    except Exception:
        return []
    return [r for r in rs if r.get("tag_name") == tag]


def gh_release_drop(mob, tag):
    for r in gh_releases(mob, tag):
        gh_call("DELETE", f"{gh_repo(mob)}/releases/{r['id']}", mob["token"])


def gh_release_put(mob, tag, title, note, parts):
    """초안 릴리스(저장소 관리자만 보임)를 새로 만들어 파일들을 올린다. parts: [(이름, 바이트 또는 파일 경로)]."""
    gh_release_drop(mob, tag)
    rel = gh_j("POST", f"{gh_repo(mob)}/releases", mob["token"],
               {"tag_name": tag, "name": title, "body": note, "draft": True}, what="릴리스 만들기")
    for k, (name, src) in enumerate(parts, 1):
        data = src if isinstance(src, (bytes, bytearray)) else Path(src).read_bytes()
        for attempt in range(3):
            st, _, raw = gh_call("POST", f"{GH_UPLOADS}/repos/{mob['owner']}/{mob['repo']}/releases/{rel['id']}/assets?name={name}",
                                 mob["token"], data=data, ctype="application/octet-stream", timeout=3600)
            if st in (200, 201):
                break
            if attempt == 2:
                raise GhError(st, f"{name} 올리기 실패: HTTP {st} {raw[:200].decode('utf-8', 'replace')}")
            time.sleep(10)
        if len(parts) > 1:
            print(f"    {k}/{len(parts)} 올림")
    return rel


def gh_release_get(mob, tag, dest_dir):
    """초안 릴리스의 파일들을 이름순으로 받아 dest_dir에 쓴다. 돌려주는 값: [파일 경로]."""
    out = []
    for r in gh_releases(mob, tag)[:1]:
        for a in sorted(r.get("assets", []), key=lambda a: a["name"]):
            data = gh_download(f"{gh_repo(mob)}/releases/assets/{a['id']}", mob["token"], accept="application/octet-stream", timeout=1800)
            p = Path(dest_dir) / a["name"]
            p.write_bytes(data)
            out.append(p)
    return out


def seed_files():
    """처음 옮길 파일: 시세·DART 캐시, 추천·월간 추천·신뢰 기록, 검색기 화면 등. 비밀 정보·실행 파일은 뺀다(state_files 규칙 + 이 프로그램)."""
    skip = {Path(__file__).name, ACTIONS_CFG.name, "oracle_retry.py", "save.flag", "notice.json"}  # 안내는 새로 만들어 넣는다
    return [(f, n) for f, n in state_files() if n not in skip]


def seed_pack(tmpdir):
    """옮길 파일을 하나로 압축해 SEED_PART씩 나눈다. 돌려주는 값: [(이름, 경로)], 원래 크기."""
    import io
    import tarfile
    files = seed_files()
    total = sum(f.stat().st_size for f, _ in files)
    big = Path(tmpdir) / "seed.tar.gz"
    moved = {"id": "actions-" + dt.datetime.now().strftime("%Y%m%d%H%M"),
             "m": f"검색기를 GitHub 자동 실행으로 옮겼습니다({dt.datetime.now():%m.%d %H:%M}). 이제 PC를 꺼도 정해진 시각에 갱신됩니다.",
             "until": (dt.date.today() + dt.timedelta(days=3)).isoformat()}
    with tarfile.open(big, "w:gz", compresslevel=6, format=tarfile.PAX_FORMAT, encoding="utf-8") as t:
        data = json.dumps(moved, ensure_ascii=False).encode("utf-8")
        ti = tarfile.TarInfo("notice.json")
        ti.size, ti.mtime, ti.mode = len(data), int(time.time()), 0o644
        t.addfile(ti, io.BytesIO(data))
        for f, name in files:
            t.add(str(f), arcname=name, recursive=False)
    parts, size = [], big.stat().st_size
    with open(big, "rb") as fh:
        while True:
            chunk = fh.read(SEED_PART)
            if not chunk:
                break
            p = Path(tmpdir) / f"seed.tar.gz.part{len(parts) + 1:03d}"
            p.write_bytes(chunk)
            parts.append((p.name, p))
    big.unlink()
    return parts, total, size, len(files)


def actions_setup():
    """시작 메뉴 'PC 꺼도 자동 갱신 설정'(PC에서 실행). 시험이 통과할 때만 옮기고, 실패하면 지금처럼 PC가 수집한다."""
    import tempfile
    print("PC 꺼도 자동 갱신 설정 (GitHub 자동 실행)\n" + "=" * 44)
    old = actions_cfg()
    mob = load_secret(MOBILE_DAT)
    if old:
        print(f"지금은 GitHub({old.get('owner')}/{old.get('repo')})이 정해진 시각에 수집하고 있습니다(켠 날 {old.get('since', '-')}).")
        ans = input("1) 다시 설치(설정·데이터는 그대로 두고 프로그램만 새로)  2) 끄고 PC 수집으로 되돌리기  (Enter = 그만두기): ").strip()
        if ans == "2":
            return actions_off(mob)
        if ans != "1":
            return False
        return actions_pc_run(force_sync=True, open_page=False)
    if SERVER_CFG.exists():
        print("\n지금은 클라우드 서버(오라클)가 수집하고 있습니다. 먼저 시작 메뉴 > '클라우드 서버 설정'에서 2번(PC로 되돌리기)을 한 뒤 다시 실행하세요.")
        return False
    if not mob:
        print("\n휴대폰 보기 설정이 먼저 필요합니다. 시작 메뉴 > 주식검색기 > '휴대폰 보기 설정'을 먼저 해 주세요.")
        return False
    login = load_login()
    if not login:
        print("\nKRX 로그인 정보가 없습니다. '추천 종목 새로 받기'를 먼저 한 번 실행해 주세요.")
        return False
    if not (HERE / "검색기.html").exists() or not any(CACHE.glob("ohlcv_*.pkl")):
        print("\n아직 쌓인 데이터가 없습니다. '추천 종목 새로 받기'를 먼저 한 번 끝까지 실행해 주세요.")
        return False
    dkey = dart_key()
    print(f"""
이 설정은 휴대폰 보기에 쓰는 GitHub 저장소({mob['owner']}/{mob['repo']})의 'Actions'(GitHub 서버의 예약 실행, 공개 저장소는 무료)가
PC 대신 평일 정해진 시각에 데이터를 받아 휴대폰 페이지를 올리게 합니다. 하는 일:
  1) 저장소에 예약 실행 파일과 이 검색기 프로그램을 올립니다. 공개 저장소라 누구나 볼 수 있지만 비밀 정보는 들어 있지 않습니다.
  2) KRX 아이디·비밀번호, 휴대폰 보기 토큰{', DART 키' if dkey else ''}를 저장소의 '비밀값(Secrets)'으로 암호화해 등록합니다.
     등록한 값은 GitHub 화면에서도 다시 볼 수 없고, 실행 기록에서도 가려집니다.
  3) 먼저 GitHub 서버에서 KRX 접속을 시험합니다. 성공할 때만 지금까지 쌓인 데이터를 옮기고 첫 수집을 해 봅니다.
     어느 단계든 실패하면 지금처럼 PC가 수집합니다(PC 쪽은 아무것도 바꾸지 않음).""")
    if not input("\n진행할까요? (y/n): ").strip().lower().startswith("y"):
        print("그만뒀습니다.")
        return False
    rp, tok = gh_repo(mob), mob["token"]

    print("\n[1/6] GitHub 토큰 권한을 확인합니다…")
    try:
        branch = gh_branch(mob)
    except Exception as e:
        print(f"  저장소에 접속하지 못했습니다: {e}")
        return False
    need = []
    for what, path in (("Secrets", f"{rp}/actions/secrets/public-key"), ("Actions", f"{rp}/actions/workflows")):
        st, _, _ = gh_call("GET", path, tok)
        if st in (401, 403, 404):
            need.append(what)
        elif st != 200:
            print(f"  GitHub이 응답하지 않습니다(HTTP {st}). 잠시 뒤 다시 실행해 주세요.")
            return False
    if need:
        print(f"  토큰에 {', '.join(need)} 권한이 없습니다.\n" + TOKEN_HELP)
        return False
    print(f"  확인했습니다(저장소 {mob['owner']}/{mob['repo']}, 기본 브랜치 {branch}).")

    print("\n[2/6] 비밀값을 등록합니다(암호화해서 보냅니다)…")
    vals = {"KRX_ID": login[0], "KRX_PW": login[1], "PUB_TOKEN": tok, "PUB_PATH": mob["path"]}
    if dkey:
        vals["DART_KEY"] = dkey
    try:
        gh_set_secrets(mob, vals)
    except GhError as e:
        print(f"  등록하지 못했습니다: {e}")
        if e.status in (403, 404):
            print(TOKEN_HELP)
        return False
    print("  " + ", ".join(vals) + " 등록")

    print("\n[3/6] 예약 실행 파일과 검색기 프로그램을 저장소에 올립니다(아직 예약은 켜지 않음)…")
    wait_pc_idle()
    try:
        gh_commit(mob, {GHA_WF: actions_yaml(schedule=False).encode("utf-8"), GHA_SCRIPT: Path(__file__).read_bytes()},
                  f"주식검색기 자동 실행 준비 v{VERSION}", branch)
    except GhError as e:
        print(f"  올리지 못했습니다: {e}")
        if e.status in (403, 404, 422):
            print("  (예약 실행 파일은 토큰에 Workflows 권한이 있어야 올릴 수 있습니다.)\n" + TOKEN_HELP)
        return False
    print("  올렸습니다.")

    print("\n[4/6] GitHub 서버에서 KRX 접속을 시험합니다(1~5분)…")
    try:
        run = gh_wait(mob, gh_dispatch(mob, "test", branch), 25, "접속 시험")
    except GhError as e:
        print(f"  시험을 시작하지 못했습니다: {e}")
        if e.status in (403, 404):
            print(TOKEN_HELP)
        return False
    lines = gh_run_log(mob, run)
    for ln in lines:
        if "[시험]" in ln:
            print("  " + ln[ln.index("[시험]"):])
    if run.get("conclusion") != "success":
        print(f"\n  시험이 실패했습니다({run.get('conclusion') or run.get('status')}). PC 수집은 그대로입니다.")
        for ln in lines:
            if "[시험]" not in ln:
                print("    " + ln)
        print("  GitHub 서버(미국)에서 KRX에 접속하지 못하면 이 방법은 쓸 수 없습니다. 위 내용을 캡처해 Claude에게 보내 주세요.")
        print(f"  실행 기록: https://github.com/{mob['owner']}/{mob['repo']}/actions")
        return False
    print("  시험 통과: GitHub 서버에서 KRX 자료를 받을 수 있습니다.")
    if not input("\n지금 옮길까요? y = 데이터를 옮기고 첫 수집까지 진행(10~40분) / n = 시험만 하고 멈춤: ").strip().lower().startswith("y"):
        print("\n시험만 하고 멈췄습니다. PC 수집은 그대로입니다. 나중에 이 설정을 다시 실행하면 이어서 옮길 수 있습니다.")
        return False

    print("\n[5/6] 지금까지 쌓인 데이터(시세·추천 기록·월간 추천 기록)를 GitHub으로 옮깁니다.")
    wait_pc_idle()
    with tempfile.TemporaryDirectory() as td:
        try:
            print("  압축하는 중…")
            parts, total, packed, nfiles = seed_pack(td)
            print(f"  파일 {nfiles:,}개, {total / 1e6:,.0f}MB → 압축 {packed / 1e6:,.0f}MB를 올립니다"
                  f"(인터넷 속도에 따라 몇 분 걸립니다)…")
            gh_release_put(mob, SEED_TAG, "검색기 데이터 옮기기(자동으로 지워짐)",
                           "PC에 쌓인 시세·기록을 GitHub 자동 실행으로 옮기는 임시 파일입니다. 옮긴 뒤 자동으로 지웁니다.", parts)
        except Exception as e:
            print(f"  올리지 못했습니다: {e}\n  인터넷 연결을 확인하고 다시 실행해 주세요. PC 수집은 그대로입니다.")
            gh_release_drop(mob, SEED_TAG)
            return False
    print("  올렸습니다.")

    print("\n[6/6] GitHub 서버에서 첫 수집을 합니다. 과거 성과 데이터를 다시 계산해 10~40분 걸립니다.")
    print("  (이 창을 닫아도 GitHub에서는 계속 진행되지만, 옮기기 마무리는 이 창이 해야 합니다.)")
    try:
        run = gh_wait(mob, gh_dispatch(mob, "run", branch), 150, "첫 수집")
    except GhError as e:
        print(f"  첫 수집을 시작하지 못했습니다: {e}")
        gh_release_drop(mob, SEED_TAG)
        return False
    if run.get("conclusion") != "success":
        print(f"\n  첫 수집이 실패했습니다({run.get('conclusion') or run.get('status')}). PC 수집은 그대로입니다.")
        for ln in gh_run_log(mob, run):
            print("    " + ln)
        print("  위 내용을 캡처해 Claude에게 보내 주세요. 실행 기록: " + f"https://github.com/{mob['owner']}/{mob['repo']}/actions")
        gh_release_drop(mob, SEED_TAG)
        return False
    cache_ok = False
    for _ in range(12):  # 저장한 데이터(캐시)가 보이는지 확인한 뒤에 옮길 파일을 지운다
        st, _, raw = gh_call("GET", f"{rp}/actions/caches?key=screener-&per_page=5", tok)
        try:
            cache_ok = st == 200 and json.loads(raw.decode("utf-8")).get("total_count", 0) > 0
        except ValueError:
            cache_ok = False
        if cache_ok:
            break
        time.sleep(10)
    if not cache_ok:
        print("  [참고] GitHub에 저장된 데이터가 아직 보이지 않습니다. 옮길 파일은 지우지 않고 남겨 둡니다(다음 실행이 다시 씁니다).")
    wait_pc_idle()
    unregister_tasks()  # 이제부터 PC는 수집하지 않는다(예약을 켠 뒤 PC가 같은 저장소에 올리며 겹치지 않게 먼저 끈다)
    wf = actions_yaml(schedule=True).encode("utf-8")
    for attempt in range(3):
        try:
            gh_commit(mob, {GHA_WF: wf}, "주식검색기 예약 실행 켜기", branch)
        except GhError as e:
            print(f"  예약을 켜지 못했습니다: {e}\n  PC 수집으로 되돌립니다. 다시 실행해 주세요.")
            register_task()
            return False
        time.sleep(5)
        if gh_file_sha(mob, GHA_WF, branch) == git_blob_sha(wf):  # 휴대폰 페이지 올리기와 겹쳐 지워지지 않았는지 확인
            break
    else:
        print("  예약 실행 파일이 저장소에 남지 않았습니다. PC 수집으로 되돌립니다. 다시 실행해 주세요.")
        register_task()
        return False
    if cache_ok:
        gh_release_drop(mob, SEED_TAG)
    ACTIONS_CFG.write_text(json.dumps({"owner": mob["owner"], "repo": mob["repo"], "branch": branch,
                                       "since": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}), encoding="utf-8")
    unregister_tasks()
    stop_cloud_tasks()
    page = write_redirect(mob)
    first_run_setup(page)
    print("\n" + "=" * 44)
    print("완료했습니다. 이제 PC를 꺼 둬도 GitHub이 평일 정해진 시각에 갱신합니다.")
    print("  시각(한국 시간): 07:27, 09:07~15:07 30분마다, 15:43, 20:33, 화~토 06:13(야간선물)")
    print("  GitHub 예약 실행은 몇 분~수십 분 늦거나 건너뛸 수 있고, 새 저장소에서는 아예 돌지 않는 일도 있습니다.")
    if ALARM_DAT.exists():
        alarm_sync(True, mob)
    else:
        print("  → 시작 메뉴 > 주식검색기 > 'GitHub 알람 설정'으로 바깥 알람(cron-job.org, 무료)을 함께 켜 두기를 권합니다.")
    print(f"  주소(휴대폰과 같음): {mobile_url(mob)}")
    print("  바탕화면 '오늘의 추천 종목'을 열면 이 주소로 넘어갑니다. '추천 종목 새로 받기'는 GitHub에 지금 한 번 수집을 시킵니다.")
    print("  수집이 실패하면 GitHub이 가입 메일로 알려 줍니다. 되돌리려면 이 설정을 다시 실행해 2번을 고르세요.")
    try:
        webbrowser.open(page.as_uri())
    except Exception:
        pass
    return True


def wait_pc_idle():
    """PC 자동 수집이 돌고 있으면 끝날 때까지(최대 30분) 기다린다(쓰는 중인 파일을 올리거나, 같은 저장소에 동시에 올리지 않게)."""
    for k in range(60):
        if not lock_busy_quick():
            return
        if k == 0:
            print("  PC 자동 수집이 끝나기를 기다립니다(보통 1~5분)…")
        time.sleep(30)


def lock_busy_quick():
    try:
        return LOCK_FILE.exists() and time.time() - LOCK_FILE.stat().st_mtime < 900
    except OSError:
        return False


def stop_cloud_tasks():
    """오라클 서버 자동 시도·자동 옮기기 일정을 끈다(GitHub이 수집하므로 더는 필요 없음)."""
    if sys.platform != "win32":
        return
    for name in ("주식검색기 오라클 서버 자동 시도", MIG_TASK):
        ps(f"Unregister-ScheduledTask -TaskName {q(name)} -Confirm:$false -ErrorAction SilentlyContinue")


def actions_off(mob=None):
    """GitHub 예약을 끄고 PC 자동 수집으로 되돌린다. GitHub에 쌓인 기록(추천·월간 추천·신뢰 계수)은 PC로 받아 온다."""
    import tempfile
    import zipfile
    mob = mob or load_secret(MOBILE_DAT)
    print("\nGitHub 자동 실행을 끄고 PC 자동 수집으로 되돌립니다…")
    ok = True
    if mob:
        try:
            branch = gh_branch(mob)
            gh_commit(mob, {GHA_WF: actions_yaml(schedule=False).encode("utf-8")}, "주식검색기 예약 실행 끄기", branch)
            print("  GitHub 예약 실행을 껐습니다.")
            if ALARM_DAT.exists():  # 끈 판의 실행 파일은 바깥 알람을 무시하지만, 쓸데없는 실행이 생기지 않게 알람도 끈다
                alarm_sync(False, mob)
        except Exception as e:
            ok = False
            print(f"  [주의] GitHub 예약을 끄지 못했습니다: {e}")
            st, _, _ = gh_call("PUT", f"{gh_repo(mob)}/actions/workflows/{GHA_FILE}/disable", mob["token"])
            print("  대신 실행 파일을 멈췄습니다." if st == 204 else
                  f"  저장소 Actions 화면에서 '주식검색기 자동 수집'을 직접 끄세요(… > Disable workflow): "
                  f"https://github.com/{mob['owner']}/{mob['repo']}/actions")
        try:
            with tempfile.TemporaryDirectory() as td:
                got = gh_release_get(mob, REC_TAG, td)
                for p in got:
                    with zipfile.ZipFile(p) as z:
                        for n in z.namelist():
                            if n in REC_FILES:
                                (HERE / n).write_bytes(z.read(n))
                if got:
                    print("  GitHub에 쌓인 추천·월간 추천·신뢰 계수 기록을 PC로 받아 왔습니다.")
        except Exception as e:
            print(f"  [참고] GitHub의 기록을 받아 오지 못했습니다(PC에 있던 기록으로 이어 갑니다): {e}")
    try:
        ACTIONS_CFG.unlink()
    except OSError:
        pass
    register_task()
    print("\nPC 자동 수집을 다시 켰습니다. '추천 종목 새로 받기'를 한 번 실행하면 PC 검색기 화면도 다시 만들어집니다."
          + ("" if ok else "\n(GitHub 예약이 아직 켜져 있으면 두 곳에서 올리게 됩니다. 위 안내대로 꺼 주세요.)"))
    (HERE / ".setup_done").unlink(missing_ok=True)  # 다음 실행 때 바로 가기·메뉴를 PC 모드로 다시 만든다
    return ok


# --------------------------------------------- GitHub 예약 보완: 바깥 알람(cron-job.org) ----
# GitHub 자체 예약(schedule)이 새 저장소에서 아예 돌지 않는 일이 있다(2026년 9~11월 여러 건 보고, GitHub 답 없음).
# 그래서 cron-job.org(무료 알람 사이트)가 정해진 시각에 GitHub에 '지금 실행'(workflow_dispatch, tag=ext)을 요청하게 한다.
# 알람에는 이 저장소의 실행 시작만 할 수 있는 전용 토큰(Actions 권한 하나)을 쓴다. 수집 자체는 그대로 GitHub에서 돈다.
# GitHub 예약이 되살아나 같은 시각에 둘 다 와도 실행 파일의 '실행할지 확인' 단계가 한 번만 수집하게 한다.
ALARM_DAT = HERE / "alarm.dat"   # PC에만, 암호화: cron-job.org API 키와 알람 전용 GitHub 토큰
CJ_API = os.environ.get("SCREENER_CJ_API") or "https://api.cron-job.org"
CJ_CONSOLE = "https://console.cron-job.org/"
ALARM_PREFIX = "주식검색기 "
ALARM_JOBS = (  # (이름, 시, 분, 요일 0=일요일, 모드): WF_SCHEDULE과 같은 시각(한국 시간). test_alarm.py가 둘이 같은지 확인한다
    ("주식검색기 07:27", [7], [27], [1, 2, 3, 4, 5], "run"),
    ("주식검색기 09:07~14:37", [9, 10, 11, 12, 13, 14], [7, 37], [1, 2, 3, 4, 5], "run"),
    ("주식검색기 15:07·15:43", [15], [7, 43], [1, 2, 3, 4, 5], "run"),
    ("주식검색기 20:33", [20], [33], [1, 2, 3, 4, 5], "run"),
    ("주식검색기 06:13 야간선물", [6], [13], [2, 3, 4, 5, 6], "night"),
)
CJ_STATUS = {0: "아직 안 울림", 1: "성공", 2: "실패(주소 찾기)", 3: "실패(접속)", 4: "실패(GitHub 거절)", 5: "실패(시간 초과)",
             6: "실패(응답 너무 큼)", 7: "실패(주소 오류)", 8: "실패(cron-job.org 내부)", 9: "실패"}


def cj_call(method, path, key, body=None, timeout=30):
    """cron-job.org API. 돌려주는 값: (상태 번호, JSON). 접속 실패는 상태 0. 키는 헤더에만 쓴다."""
    import urllib.error
    data = json.dumps(body).encode("utf-8") if body is not None else None
    h = {"Authorization": f"Bearer {key}", "User-Agent": "stock-screener", "Accept": "application/json"}
    if data is not None:
        h["Content-Type"] = "application/json"
    req = urllib.request.Request(CJ_API + path, method=method, data=data, headers=h)
    try:
        with urllib.request.build_opener(_GhNoRedirect).open(req, timeout=timeout) as r:
            st, raw = r.status, r.read()
    except urllib.error.HTTPError as e:
        st = e.code
        try:
            raw = e.read()
        except Exception:
            raw = b""
    except Exception as e:
        return 0, {"error": f"{type(e).__name__}: {e}"}
    try:
        return st, (json.loads(raw.decode("utf-8")) if raw else {})
    except ValueError:
        return st, {}


def alarm_job(spec, tok, mob, branch):
    """cron-job.org 알람 하나: 정해진 시각(한국 시간)에 GitHub에 '지금 실행'(tag=ext)을 요청한다."""
    title, hours, minutes, wdays, mode = spec
    return {"title": title, "enabled": True, "saveResponses": False, "requestMethod": 1,  # 1 = POST
            "url": f"{GH_API}{gh_repo(mob)}/actions/workflows/{GHA_FILE}/dispatches",
            "schedule": {"timezone": "Asia/Seoul", "expiresAt": 0, "hours": hours, "minutes": minutes,
                         "mdays": [-1], "months": [-1], "wdays": wdays},
            "extendedData": {"headers": {"Authorization": f"Bearer {tok}", "Accept": "application/vnd.github+json",
                                         "X-GitHub-Api-Version": "2022-11-28", "Content-Type": "application/json"},
                             "body": json.dumps({"ref": branch, "inputs": {"mode": mode, "tag": "ext"}})},
            "notification": {"onFailure": True, "onFailureCount": 2, "onSuccess": False, "onDisable": True}}


def alarm_list(key):
    """cron-job.org에 있는 이 검색기의 알람: ({이름: 알람}, 상태 번호). 읽지 못하면 ({} 대신) None."""
    st, js = cj_call("GET", "/jobs", key)
    if st != 200:
        return None, st
    return {j.get("title"): j for j in js.get("jobs", []) if str(j.get("title", "")).startswith(ALARM_PREFIX)}, st


def alarm_sync(enable=True, mob=None, quiet=False):
    """저장해 둔 설정으로 cron-job.org 알람을 이 버전의 시각에 맞춰 만들거나 고친다. enable=False면 끈다.
    돌려주는 값: None(알람 설정 없음) / True / False(실패, 이유는 출력)."""
    a = load_secret(ALARM_DAT)
    if not a:
        return None
    out = (lambda *x: None) if quiet else print
    mob = mob or load_secret(MOBILE_DAT)
    if not mob:
        out("  [주의] 휴대폰 보기 설정(저장소 정보)을 읽지 못해 바깥 알람을 고치지 못했습니다.")
        return False
    mine, st = alarm_list(a["cj"])
    if mine is None:
        out(f"  [주의] cron-job.org에 접속하지 못했습니다(HTTP {st}). "
            + ("API 키가 지워졌거나 바뀌었습니다. 'GitHub 알람 설정'을 다시 해 주세요." if st in (401, 403) else "잠시 뒤 다시 해 주세요."))
        return False
    ok = True
    if not enable:
        for j in mine.values():
            s, _ = cj_call("PATCH", f"/jobs/{j['jobId']}", a["cj"], {"job": {"enabled": False}})
            ok = ok and s == 200
        out("  바깥 알람(cron-job.org)을 껐습니다." if ok else
            f"  [주의] 바깥 알람 일부를 끄지 못했습니다. cron-job.org 화면에서 직접 꺼 주세요: {CJ_CONSOLE}")
        return ok
    branch = (actions_cfg() or {}).get("branch") or gh_branch(mob)
    made = 0
    for spec in ALARM_JOBS:
        job = alarm_job(spec, a["tok"], mob, branch)
        if spec[0] in mine:
            s, _ = cj_call("PATCH", f"/jobs/{mine[spec[0]]['jobId']}", a["cj"], {"job": job})
        else:
            for wait in (1.2, 65):  # 새로 만들기는 1초에 1번·1분에 5번까지
                time.sleep(wait)
                s, _ = cj_call("PUT", "/jobs", a["cj"], {"job": job})
                if s != 429:
                    break
            made += s in (200, 201)
        if s not in (200, 201):
            ok = False
            out(f"  [주의] 알람 '{spec[0]}'을(를) 맞추지 못했습니다(HTTP {s}).")
    want = {sp[0] for sp in ALARM_JOBS}
    for t, j in mine.items():  # 이 버전에 없는 옛 알람은 지운다
        if t not in want:
            cj_call("DELETE", f"/jobs/{j['jobId']}", a["cj"])
    if ok:
        out(f"  바깥 알람 {len(ALARM_JOBS)}개를 이 버전 시각에 맞췄습니다" + (f"(새로 만듦 {made}개)." if made else "."))
    return ok


def alarm_status_lines(a=None):
    """진단용: 바깥 알람 상태 몇 줄."""
    a = a or load_secret(ALARM_DAT)
    if not a:
        return []
    mine, st = alarm_list(a["cj"])
    if mine is None:
        return [f"[확인 필요] 바깥 알람(cron-job.org)을 확인하지 못했습니다(HTTP {st}). API 키가 지워졌으면 'GitHub 알람 설정'을 다시 해 주세요."]
    kst = dt.timezone(dt.timedelta(hours=9))
    when = lambda x: dt.datetime.fromtimestamp(x, kst).strftime("%m.%d %H:%M") if x else "-"
    on = [j for t, j in mine.items() if j.get("enabled")]
    out = [("[정상] " if len(on) == len(ALARM_JOBS) else "[확인 필요] ") + f"바깥 알람(cron-job.org): {len(on)}/{len(ALARM_JOBS)}개 켜짐"]
    for t in [sp[0] for sp in ALARM_JOBS]:
        j = mine.get(t)
        if not j:
            out.append(f"  {t}: 없음 → 'GitHub 알람 설정'에서 3번(다시 맞추기)")
            continue
        s = CJ_STATUS.get(j.get("lastStatus"), f"코드 {j.get('lastStatus')}")
        out.append(f"  {t}: {'켜짐' if j.get('enabled') else '꺼짐'} · 마지막 {when(j.get('lastExecution'))} {s} · 다음 {when(j.get('nextExecution'))}")
        if j.get("lastStatus") == 4:
            out.append("    → GitHub이 알람 요청을 거절했습니다. 알람 전용 토큰이 만료됐거나 지워졌을 수 있습니다. 'GitHub 알람 설정'을 다시 해 주세요.")
    if a.get("exp"):
        out.append(f"[참고] 알람 전용 토큰 만료: {a['exp']} — 그 전에 'GitHub 알람 설정'을 다시 해 새 토큰을 넣어 주세요.")
    return out


def gh_schedule_count(mob):
    """GitHub 자체 예약(schedule)으로 돈 실행이 지금까지 몇 번인지(확인 못 하면 None)."""
    st, _, raw = gh_call("GET", f"{gh_repo(mob)}/actions/workflows/{GHA_FILE}/runs?event=schedule&per_page=1", mob["token"])
    try:
        return json.loads(raw.decode("utf-8")).get("total_count") if st == 200 else None
    except ValueError:
        return None


def alarm_check_token(tok, mob, branch):
    """알람 전용 토큰 확인: 이 저장소의 실행을 시작할 수 있고, 그보다 넓은 권한(비밀값)은 없어야 한다.
    돌려주는 값: (통과 여부, 안내 문장, 만료일 또는 None)."""
    global GH_TOKEN_EXP
    keep = GH_TOKEN_EXP  # gh_call이 이 토큰의 만료일로 덮어쓰지 않게(휴대폰 보기 토큰 만료 안내용 값)
    try:
        if tok.startswith(("ghp_", "gho_", "ghu_", "ghs_")):
            return False, ("전체 권한(클래식) 토큰입니다. 바깥 사이트에 맡기기엔 권한이 너무 넓습니다. "
                           "안내대로 'Fine-grained' 토큰을 새로 만들어 주세요."), None
        if not tok.startswith("github_pat_") or len(tok) < 40:
            return False, "'github_pat_'로 시작하는 토큰이 아닙니다(복사가 덜 됐을 수 있습니다). 다시 복사해 붙여 넣어 주세요.", None
        rp = gh_repo(mob)
        st, hd, _ = gh_call("GET", f"{rp}/actions/workflows/{GHA_FILE}", tok)
        if st == 401:
            return False, "GitHub이 토큰을 거절했습니다(잘못 복사했거나 지운 토큰). 다시 복사해 주세요.", None
        if st in (403, 404):
            return False, (f"이 토큰으로 '{mob['repo']}' 저장소를 볼 수 없습니다. Repository access에서 'Only select repositories' > "
                           f"'{mob['repo']}'를 골랐는지, Permissions에 Actions가 있는지 확인해 주세요."), None
        if st != 200:
            return False, f"GitHub이 응답하지 않습니다(HTTP {st}). 잠시 뒤 다시 해 주세요.", None
        exp = hd.get("github-authentication-token-expiration")
        if gh_call("GET", f"{rp}/actions/secrets/public-key", tok)[0] == 200:
            return False, ("이 토큰에는 비밀값(Secrets) 권한까지 있습니다. 알람용은 Actions 하나만 있어야 합니다. "
                           "GitHub에서 이 토큰을 지우고(Delete) 안내대로 다시 만들어 주세요."), None
        st, _, _ = gh_call("POST", f"{rp}/actions/workflows/{GHA_FILE}/dispatches", tok,
                           body={"ref": branch, "inputs": {"mode": "ping", "tag": "alarmcheck"}})
        if st in (403, 404):
            return False, "실행을 시작할 권한이 없습니다. 토큰 화면 > Edit > Permissions의 Actions를 'Read and write'로 바꿔 주세요.", None
        if st not in (200, 204):
            return False, f"시험 실행을 시작하지 못했습니다(HTTP {st}). 잠시 뒤 다시 해 주세요.", None
        return True, "", exp
    finally:
        GH_TOKEN_EXP = keep


def alarm_setup():
    """시작 메뉴 'GitHub 알람 설정': cron-job.org가 정해진 시각에 GitHub에 수집을 시키게 한다(GitHub 자체 예약 보완)."""
    from urllib.parse import quote
    print("GitHub 알람 설정 (GitHub 예약 보완 · cron-job.org)\n" + "=" * 44)
    cfg, mob = actions_cfg(), load_secret(MOBILE_DAT)
    if not cfg or not mob:
        print("\nGitHub 자동 실행('PC 꺼도 자동 갱신 설정')을 쓰고 있을 때만 필요한 설정입니다. 지금은 PC가 수집하고 있어 할 일이 없습니다.")
        return False
    old = load_secret(ALARM_DAT)
    if old:
        print("이미 설정돼 있습니다.\n" + "\n".join(alarm_status_lines(old)))
        ans = input("\n1) 다시 설정(토큰·키 바꾸기)  2) 알람 끄기  3) 알람 다시 켜기·시각 맞추기  (Enter = 그만두기): ").strip()
        if ans == "2":
            return bool(alarm_sync(False, mob))
        if ans == "3":
            return bool(alarm_sync(True, mob))
        if ans != "1":
            return False
    try:
        branch = cfg.get("branch") or gh_branch(mob)
        n = gh_schedule_count(mob)
        actions_sync(mob, branch)  # GitHub의 실행 파일이 알람을 받을 수 있는 판인지 먼저 맞춘다
    except Exception as e:
        print(f"\nGitHub에 접속하지 못했습니다: {e}\n인터넷 연결을 확인하고 다시 실행해 주세요.")
        return False
    print(f"""
GitHub 자체 예약으로 돈 실행: {'확인 못 함' if n is None else f'{n}번'} (GitHub 자동 실행을 켠 날 {cfg.get('since', '-')})
GitHub의 예약 기능이 새 저장소에서 아예 돌지 않는 일이 2026년 9~11월 여러 건 보고됐고, 아직 GitHub이 고치지 않았습니다.
그래서 무료 알람 사이트(cron-job.org)가 정해진 시각에 GitHub에 '지금 수집'을 요청하게 합니다.
  · 수집은 지금처럼 GitHub에서 돕니다. 알람은 '시작하라'는 요청만 보냅니다.
  · 알람에는 이 저장소의 '실행 시작'만 할 수 있는 전용 토큰을 씁니다(비밀값 읽기·코드 바꾸기·다른 저장소는 불가).
  · GitHub 예약이 되살아나 같은 시각에 둘 다 와도 한 번만 수집합니다.
준비물(둘 다 무료): ① GitHub 전용 토큰 ② cron-job.org 가입과 API 키""")
    if not input("\n진행할까요? (y/n): ").strip().lower().startswith("y"):
        print("그만뒀습니다.")
        return False

    desc = f"주식검색기 바깥 알람(cron-job.org)용: {mob['repo']} 실행 시작만"
    url = (f"https://github.com/settings/personal-access-tokens/new?name={quote('stock-alarm')}&description={quote(desc)}"
           f"&target_name={quote(mob['owner'])}&expires_in=none&actions=write")
    print(f"""
[1/3] GitHub 전용 토큰 만들기 — 브라우저에 만들기 화면을 엽니다(로그인 화면이 나오면 로그인).
  ① 이름·설명·만료(No expiration)·권한(Actions: Read and write)은 이미 채워져 있습니다.
  ② Repository access에서 'Only select repositories'를 누르고 '{mob['repo']}' 하나만 고릅니다.
  ③ Permissions에 Actions 말고 다른 권한은 더하지 마세요(Metadata: Read-only는 자동으로 붙습니다).
  ④ 맨 아래 [Generate token] → 'github_pat_'로 시작하는 토큰을 복사합니다(이 화면을 벗어나면 다시 볼 수 없습니다).
  (만료 없음이 불안하면 1년으로 정해도 됩니다. 그때는 만료 전에 이 설정을 다시 해야 알람이 멈추지 않습니다.)""")
    try:
        webbrowser.open(url)
    except Exception:
        pass
    print(f"  화면이 안 열리면 이 주소를 브라우저에 붙여 넣으세요:\n  {url}")
    for _ in range(3):
        print("\n  토큰을 붙여 넣으세요(마우스 오른쪽 클릭 또는 Ctrl+V). 화면에 보이지 않아도 들어가고 있습니다.")
        tok = getpass.getpass("  토큰: ").strip()
        good, why, exp = alarm_check_token(tok, mob, branch)
        if good:
            break
        print("  " + why)
    else:
        print("\n토큰 확인을 세 번 실패해 멈췄습니다. 바뀐 것은 없습니다.")
        return False
    print("  확인했습니다: 이 저장소의 실행만 시작할 수 있는 토큰입니다" + (f"(만료 {exp})." if exp else "(만료 없음)."))

    print("""
[2/3] cron-job.org API 키 — 브라우저에 cron-job.org를 엽니다.
  ① 처음이면 [Sign up]으로 무료 가입하고, 받은 확인 메일의 링크를 누릅니다.
  ② 로그인 → Settings(설정) → API 항목에서 새 API 키를 만듭니다(IP 제한 칸은 비워 둡니다).
  ③ 만들어진 키를 복사합니다.
  (권장) 같은 Settings에서 2단계 인증을 켜 두면 계정이 더 안전합니다.""")
    try:
        webbrowser.open(CJ_CONSOLE)
    except Exception:
        pass
    for _ in range(3):
        print("\n  API 키를 붙여 넣으세요. 화면에 보이지 않아도 들어가고 있습니다.")
        key = getpass.getpass("  API 키: ").strip()
        mine, st = alarm_list(key) if key else (None, 401)
        if mine is not None:
            break
        print("  cron-job.org가 키를 거절했습니다. 다시 복사해 주세요." if st in (401, 403) else
              f"  cron-job.org에 접속하지 못했습니다(HTTP {st}). 인터넷 연결을 확인해 주세요.")
    else:
        print("\nAPI 키 확인을 세 번 실패해 멈췄습니다. GitHub 토큰은 저장하지 않았습니다.")
        return False

    print(f"\n[3/3] 알람 {len(ALARM_JOBS)}개를 만듭니다…")
    save_secret(ALARM_DAT, {"cj": key, "tok": tok, "exp": exp, "at": dt.datetime.now().strftime("%Y-%m-%d %H:%M")})
    if not alarm_sync(True, mob):
        print("\n알람을 다 만들지 못했습니다. 잠시 뒤 이 설정을 다시 실행해 3번(다시 맞추기)을 골라 주세요.")
        return False
    print("\n" + "\n".join(alarm_status_lines()))
    print(f"""
{'=' * 44}
완료했습니다. 이제 cron-job.org가 아래 시각(한국 시간)에 GitHub에 수집을 시킵니다.
  평일 07:27, 09:07~14:37 30분마다, 15:07, 15:43, 20:33 / 화~토 06:13(야간선물)
  · 알람이 두 번 연달아 실패하면 cron-job.org가 가입 메일로 알려 줍니다.
  · 알람 기록은 cron-job.org 화면(Dashboard)에서, 수집 기록은 GitHub Actions 화면에서 볼 수 있습니다.
  · 끄거나 다시 맞추려면 이 설정을 다시 실행하세요. 'PC 꺼도 자동 갱신'을 끄면 알람도 함께 꺼집니다.""")
    return True


def actions_sync(mob, branch, force=False):
    """PC에 새 버전이 설치돼 있으면 GitHub의 검색기 프로그램(과 예약 파일)도 바꾼다. 돌려주는 값: 바꿨는지."""
    files = {}
    if force or gh_file_sha(mob, GHA_SCRIPT, branch) != git_blob_sha(Path(__file__).read_bytes()):
        files[GHA_SCRIPT] = Path(__file__).read_bytes()
    wf = actions_yaml(schedule=True).encode("utf-8")
    if force or gh_file_sha(mob, GHA_WF, branch) != git_blob_sha(wf):
        files[GHA_WF] = wf
    if files:
        gh_commit(mob, files, f"주식검색기 v{VERSION}", branch)
        print(f"  GitHub의 검색기를 v{VERSION}(으)로 바꿨습니다.")
    return bool(files)


def alarm_hint(mob, cfg):
    """설치 때: 바깥 알람이 있으면 이 버전 시각에 맞추고, 없는데 GitHub 예약이 한 번도 안 돌았으면 알람 설정을 권한다."""
    try:
        if ALARM_DAT.exists():
            alarm_sync(True, mob)
            return
        since = dt.datetime.strptime((cfg or {}).get("since", "2000-01-01 00:00"), "%Y-%m-%d %H:%M")
        if dt.datetime.now() - since > dt.timedelta(hours=20) and gh_schedule_count(mob) == 0:
            print("\n[중요] GitHub 자체 예약이 켠 뒤로 한 번도 돌지 않았습니다(GitHub 쪽 문제로 새 저장소에서 생기는 일).")
            print("  지금은 PC가 시킬 때만 갱신됩니다. 시작 메뉴 > 주식검색기 > 'GitHub 알람 설정'을 실행해 바깥 알람을 켜 주세요.\n")
    except Exception as e:
        print(f"  [참고] 바깥 알람 상태를 확인하지 못했습니다: {e}")


def actions_pc_run(force_sync=False, open_page=True):
    """GitHub 수집 모드의 PC에서 '추천 종목 새로 받기'(또는 설치 파일): 새 버전 전달 → GitHub에서 지금 수집 → 주소 열기."""
    cfg, mob = actions_cfg(), load_secret(MOBILE_DAT)
    if not mob:
        print("휴대폰 보기 설정(토큰)을 읽지 못했습니다. 시작 메뉴 > '휴대폰 보기 설정'을 다시 해 주세요.")
        return False
    print(f"이 PC는 GitHub({cfg.get('owner')}/{cfg.get('repo')})이 갱신하는 페이지를 봅니다.")
    ok = False
    try:
        branch = gh_branch(mob)
        if actions_sync(mob, branch, force_sync) or force_sync:  # 새 버전을 올렸을 때만(cron-job.org API는 하루 100번까지)
            alarm_hint(mob, cfg)
        print("GitHub에서 지금 최신 데이터를 받습니다(보통 3~10분, 앞선 수집이 돌고 있으면 그 뒤에)…\n")
        run = gh_wait(mob, gh_dispatch(mob, "run", branch), 60, "수집")
        ok = run.get("conclusion") == "success"
        if not ok and run.get("status") == "completed":
            print("\n[경고] GitHub 수집이 실패했습니다:")
            for ln in gh_run_log(mob, run):
                print("    " + ln)
            print(f"  실행 기록: https://github.com/{mob['owner']}/{mob['repo']}/actions")
    except GhError as e:
        print(f"\n[경고] GitHub에 수집을 시키지 못했습니다: {e}")
        if e.status in (401, 403, 404):
            print("  토큰이 만료됐거나 권한이 바뀌었을 수 있습니다. 시작 메뉴 > 주식검색기 자가 진단으로 확인해 주세요.")
    page = write_redirect(mob)
    first_run_setup(page)
    if open_page and "--no-open" not in sys.argv:
        webbrowser.open(page.as_uri())
    return ok


def actions_diagnose():
    """GitHub 수집 모드의 PC에서 자가 진단: 예약 상태·최근 실행·토큰 만료를 보고 바탕화면에 저장한다."""
    cfg, mob = actions_cfg(), load_secret(MOBILE_DAT)
    out = [f"주식검색기 자가 진단 결과 (PC v{VERSION} · GitHub 자동 실행 {cfg.get('owner')}/{cfg.get('repo')}, 켠 날 {cfg.get('since', '-')})", ""]
    if not mob:
        out.append("[확인 필요] 휴대폰 보기 설정(토큰)을 읽지 못했습니다. '휴대폰 보기 설정'을 다시 해 주세요.")
    else:
        rp, tok = gh_repo(mob), mob["token"]
        st, _, raw = gh_call("GET", f"{rp}/actions/workflows/{GHA_FILE}", tok)
        if st != 200:
            out.append(f"[확인 필요] 예약 실행 파일을 확인하지 못했습니다(HTTP {st}). 토큰 만료·권한을 확인하세요.")
        else:
            wf = json.loads(raw.decode("utf-8"))
            state = {"active": "켜짐", "disabled_inactivity": "꺼짐(60일 활동 없음으로 GitHub이 끔)",
                     "disabled_manually": "꺼짐(직접 끔)"}.get(wf.get("state"), wf.get("state"))
            out.append(("[정상] " if wf.get("state") == "active" else "[확인 필요] ") + f"예약 실행: {state}")
            if wf.get("state") != "active":
                out.append("  → 저장소 Actions 화면에서 '주식검색기 자동 수집' > Enable workflow, 또는 '추천 종목 새로 받기'를 한 번 실행하세요.")
            runs = gh_j("GET", f"{rp}/actions/workflows/{GHA_FILE}/runs?per_page=15", tok, what="실행 목록").get("workflow_runs", [])
            now = dt.datetime.now(dt.timezone.utc)
            last_ok = None
            out.append("\n최근 실행(한국 시간):")
            for r in runs:
                t = dt.datetime.fromisoformat(r["created_at"].replace("Z", "+00:00"))
                kst = t.astimezone(dt.timezone(dt.timedelta(hours=9)))
                res = {"success": "성공", "failure": "실패", "cancelled": "취소", "skipped": "건너뜀"}.get(r.get("conclusion"), r.get("status"))
                out.append(f"  {kst:%m.%d %H:%M}  {res:4}  {r.get('display_title', '')}")
                if r.get("conclusion") == "success" and last_ok is None:
                    last_ok = t
            if last_ok is None:
                out.append("[확인 필요] 최근 성공한 실행이 없습니다. 아래 실패 내용을 Claude에게 보내 주세요.")
            elif (now - last_ok).total_seconds() > 26 * 3600 and dt.datetime.now().weekday() < 5:
                out.append(f"[확인 필요] 마지막 성공이 {(now - last_ok).total_seconds() / 3600:.0f}시간 전입니다.")
            else:
                out.append("[정상] 최근에 성공한 수집이 있습니다.")
            bad = next((r for r in runs if r.get("conclusion") == "failure"), None)
            if bad:
                out.append("\n가장 최근 실패의 기록:")
                out += ["  " + ln for ln in gh_run_log(mob, bad)]
            n = gh_schedule_count(mob)
            if n == 0:
                out.append("[확인 필요] GitHub 자체 예약으로 돈 실행이 0번입니다(GitHub 쪽 문제)."
                           + (" 바깥 알람이 대신 시킵니다." if ALARM_DAT.exists() else " 시작 메뉴 > 'GitHub 알람 설정'으로 바깥 알람을 켜 주세요."))
            elif n is not None:
                out.append(f"[정상] GitHub 자체 예약으로 돈 실행: {n}번")
            out += alarm_status_lines()
            sha = gh_file_sha(mob, GHA_SCRIPT, cfg.get("branch") or gh_branch(mob))
            out.append(("[정상] " if sha == git_blob_sha(Path(__file__).read_bytes()) else "[참고] ")
                       + ("GitHub의 검색기가 PC와 같은 버전입니다." if sha == git_blob_sha(Path(__file__).read_bytes())
                          else "GitHub의 검색기가 PC와 다릅니다. '추천 종목 새로 받기'를 실행하면 맞춰집니다."))
        if GH_TOKEN_EXP:
            out.append(f"[참고] 휴대폰 보기 토큰 만료: {GH_TOKEN_EXP} — 만료 전에 새 토큰을 만들어 '휴대폰 보기 설정'으로 넣으면 GitHub에도 함께 바뀝니다.")
        out.append(f"\n실행 기록: https://github.com/{mob['owner']}/{mob['repo']}/actions")
    text = "\n".join(out)
    print(text)
    f = desktop_dir() / "주식검색기_진단결과.txt"
    f.write_text(text, encoding="utf-8")
    print(f"\n결과를 저장했습니다: {f}")
    try:
        os.startfile(f)  # type: ignore[attr-defined]
    except Exception:
        pass


# ---- (GitHub 서버) 예약 실행 안에서 ----
def actions_prepare():
    """비밀값(환경변수)을 이번 실행 동안만 쓰는 임시 파일로 둔다. 작업 폴더(캐시로 저장됨) 밖이라 저장되지 않는다."""
    global MOBILE_DAT, DART_DAT
    tmp = Path(os.environ.get("RUNNER_TEMP") or "/tmp")
    MOBILE_DAT, DART_DAT = tmp / "screener_mobile.json", tmp / "screener_dart.json"
    for f in (MOBILE_DAT, DART_DAT):
        f.unlink(missing_ok=True)
    owner, _, repo = (os.environ.get("GITHUB_REPOSITORY") or "/").partition("/")
    if os.environ.get("PUB_TOKEN") and os.environ.get("PUB_PATH"):
        save_secret(MOBILE_DAT, {"owner": owner, "repo": repo, "token": os.environ["PUB_TOKEN"], "path": os.environ["PUB_PATH"]})
    if os.environ.get("DART_KEY"):
        save_secret(DART_DAT, {"key": os.environ["DART_KEY"]})
    for f in (LOCK_FILE, HERE / "krx_login.txt", HERE / "krx_login.dat", HERE / "mobile.dat", HERE / "dart.dat",
              HERE / "notify.dat", HERE / "pagekey.dat", HERE / "alarm.dat", HERE / "notified.flag"):
        f.unlink(missing_ok=True)  # 혹시 캐시에 섞여 들어온 비밀 파일·남은 '수집 중' 표시는 지운다


def actions_cleanup():
    for f in (MOBILE_DAT, DART_DAT):
        try:
            f.unlink(missing_ok=True)
        except OSError:
            pass


def actions_mode():
    i = sys.argv.index("--actions")
    return sys.argv[i + 1] if i + 1 < len(sys.argv) else "run"


def actions_test():
    """(GitHub 서버) 접속 시험: KRX 시세·재무·수급·지수, DART, 휴대폰 보기 토큰. KRX 핵심 자료를 받으면 성공(0)."""
    res = {}

    def step(name, fn):
        try:
            v = fn()
            res[name] = bool(v)
            print(f"[시험] {name}: {'성공' if v else '실패'}" + (f" ({v})" if isinstance(v, str) and v else ""), flush=True)
        except Exception as e:
            res[name] = False
            print(f"[시험] {name}: 실패 — {type(e).__name__}: {str(e)[:200]}", flush=True)

    d = dt.date.today()
    day, err = None, ""
    for _ in range(10):  # 가장 최근 거래일
        if d.weekday() < 5:
            try:
                x = stock.get_market_ohlcv(ymd(d), market="ALL")
                pause()
                if not is_holiday(x):
                    day = ymd(d)
                    break
            except Exception as e:
                err = f"{type(e).__name__}: {str(e).splitlines()[-1][:200] if str(e) else ''}"
        d -= dt.timedelta(days=1)
    if not day:
        print(f"[시험] KRX 접속: 실패 — {err or '최근 열흘 동안 시세가 비어 있음'}", flush=True)
    step("KRX 전종목 시세", lambda: f"{day}, {len(stock.get_market_ohlcv(day, market='ALL')):,}종목" if day else "")
    step("KRX 재무(PER·PBR)", lambda: f"{len(stock.get_market_fundamental(day, market='ALL')):,}종목" if day else "")
    step("KRX 외국인 순매수", lambda: f"{len(net_buy(day, day, '외국인')):,}종목" if day else "")
    step("KRX 코스피 지수", lambda: "있음" if day and load_kospi([day]) is not None else "")
    if _krx is not None and day:
        step("KRX 공매도", lambda: f"{len(_krx.get_shorting_trading_value_and_volume_by_ticker(day, 'KOSPI', ['주식'])):,}종목")
    key = dart_key()
    if key:
        step("DART", lambda: "인증키 정상" if dart_get("company.json", key, corp_code="00126380") is not None else "")
    mob = load_secret(MOBILE_DAT)
    step("휴대폰 보기 토큰", lambda: "저장소에 쓸 수 있음" if mob and gh_j("GET", gh_repo(mob), mob["token"]).get("permissions", {}).get("push") else "")
    core = all(res.get(k) for k in ("KRX 전종목 시세", "KRX 재무(PER·PBR)", "휴대폰 보기 토큰"))
    print(f"[시험] 결과: {'통과' if core else '실패'}", flush=True)
    return 0 if core else 1


def seed_restore():
    """(GitHub 서버) 저장된 데이터가 없으면 PC가 올려 둔 데이터를 받아 푼다. 돌려주는 값: 받았는지."""
    import tarfile
    import tempfile
    mob = load_secret(MOBILE_DAT)
    if not mob:
        return False
    with tempfile.TemporaryDirectory(dir=os.environ.get("RUNNER_TEMP")) as td:
        parts = gh_release_get(mob, SEED_TAG, td)
        if not parts:
            return False
        big = Path(td) / "seed.tar.gz"
        with open(big, "wb") as w:
            for p in parts:
                w.write(p.read_bytes())
                p.unlink()
        n = 0
        skip = {Path(__file__).name, "krx_login.txt", "krx_login.dat", "mobile.dat", "dart.dat", "notify.dat", "pagekey.dat", ".running", "save.flag"}
        with tarfile.open(big, "r:gz") as t:
            for m in t.getmembers():
                p = Path(m.name)
                if not m.isfile() or p.is_absolute() or ".." in p.parts or p.name in skip:
                    continue
                t.extract(m, HERE, filter="data")
                n += 1
    print(f"[처음 실행] PC가 올려 둔 데이터를 받았습니다(파일 {n:,}개).")
    return True


def records_backup():
    """(GitHub 서버) 추천·월간 추천·신뢰 계수 기록을 저장소의 초안 릴리스로 백업(PC로 되돌릴 때 받아 감)."""
    import io
    import zipfile
    mob = load_secret(MOBILE_DAT)
    if not mob:
        return
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for n in REC_FILES:
            if (HERE / n).exists():
                z.write(HERE / n, n)
    try:
        gh_release_put(mob, REC_TAG, "검색기 기록 백업(자동)", "GitHub 자동 실행이 쌓은 추천·월간 추천·신뢰 계수 기록. PC로 되돌릴 때 받아 갑니다.",
                       [("records.zip", buf.getvalue())])
    except Exception as e:
        print(f"  [참고] 기록 백업 실패(다음에 다시): {e}")


def actions_entry():
    """(GitHub 서버) 예약 실행의 시작점."""
    mode = actions_mode()
    if mode == "test":
        return actions_test()
    if mode == "night":
        night_only()
        return 0
    flag = HERE / "save.flag"
    fresh = not (HERE / "검색기.html").exists() and not any(CACHE.glob("ohlcv_*.pkl"))
    seeded = False
    if fresh:
        try:
            seeded = seed_restore()
        except Exception as e:
            print(f"[경고] PC가 올려 둔 데이터를 받지 못했습니다: {e}")
        if not seeded:
            print("[처음 실행] 저장된 데이터가 없어 KRX에서 처음부터 받습니다(1~3시간).")
    now = dt.datetime.now()
    intraday = now.weekday() < 5 and 900 <= now.hour * 100 + now.minute < 1530
    if fresh or not intraday:  # 장중에는 매번 저장하지 않는다(저장은 하루 몇 번이면 충분하고 GitHub 캐시를 아낀다)
        flag.write_text("1", encoding="utf-8")
    before = {p.name for p in CACHE.glob("*.pkl")} if CACHE.exists() else set()
    tok_exp = None
    mob = load_secret(MOBILE_DAT)
    if mob:
        gh_call("GET", gh_repo(mob), mob["token"])  # 토큰 만료일(응답 헤더)을 알아 둔다
        tok_exp = GH_TOKEN_EXP
    if tok_exp:
        os.environ["SCREENER_TOKEN_EXP"] = str(tok_exp)
    sys.argv = [sys.argv[0], "--auto", "--no-open"]
    code, err = 0, ""
    try:
        main()
    except SystemExit as e:
        code = e.code if isinstance(e.code, int) else 1
        err = "" if isinstance(e.code, int) else str(e.code)
    except Exception as e:
        import traceback
        traceback.print_exc()
        mark_failure(f"{type(e).__name__}: {e}")
        code, err = 1, f"{type(e).__name__}: {e}"
    if CACHE.exists() and ({p.name for p in CACHE.glob("*.pkl")} - before):
        flag.write_text("1", encoding="utf-8")  # 새로 받은 시세·새 과거 성과 계산은 잃지 않게 저장
    if flag.exists() and code == 0:
        records_backup()
    if code == 0 and not PUB_STATE.get("ok"):
        print("[오류] 휴대폰 페이지를 올리지 못했습니다(위 경고 참고).")
        code, err = 1, "휴대폰 페이지 올리기 실패"
    if notify_topic():  # 연속 실패·복구는 GitHub 실행 목록으로 센다(저장 없이도 정확)
        try:
            notify_result(code == 0, err, fails_before=gh_fails_before(mob) if mob else 0)
        except Exception as e:
            print(f"  [참고] 알림 판단 실패: {e}")
        (HERE / "notified.flag").write_text("1", encoding="utf-8")  # 예약 실행 파일의 실패 알림 단계는 건너뛴다(중복 방지)
        try:
            exp = str(tok_exp or "")[:10]
            left = (dt.date.fromisoformat(exp) - dt.date.today()).days if exp else None
            if left is not None and left in (21, 14, 7, 3, 1) and now.hour >= 20:
                notify("GitHub 토큰 만료 임박", f"휴대폰 보기 토큰이 {exp[5:7]}월 {exp[8:10]}일에 만료됩니다({left}일 남음). 만료되면 자동 갱신이 멈춥니다. "
                       "PC에서 새 토큰을 만들어 '휴대폰 보기 설정'으로 넣어 주세요.", "key", 4)
        except Exception:
            pass
    return code


# ---------------------------------------------------------------- 휴대폰 알림(ntfy) ----
# 무료 알림 앱 ntfy(ntfy.sh): 주제(topic) 이름을 아는 사람은 누구나 받고 보낼 수 있어 긴 무작위 이름을 쓰고 비밀처럼 다룬다.
# 보내는 내용: 교체일 새 목록, 2번 연속 수집 실패·복구, 토큰 만료 임박. 종목 이름 정도만 담고 투자금 같은 개인 정보는 담지 않는다.
NOTIFY_DAT = HERE / "notify.dat"
NTFY_URL = os.environ.get("SCREENER_NTFY_URL") or "https://ntfy.sh"
NOTIFY_STATE = CACHE / "notify_state.json"   # (PC) 연속 실패 횟수


def notify_topic():
    t = os.environ.get("NTFY_TOPIC")  # (GitHub 서버) 비밀값
    if t:
        return t.strip()
    cfg = load_secret(NOTIFY_DAT)
    return (cfg or {}).get("topic")


def notify(title, msg, tags=None, priority=None, click=None):
    """휴대폰 알림 하나. 실패해도 수집은 계속(False). click: 알림을 누르면 열 주소."""
    topic = notify_topic()
    if not topic:
        return False
    import urllib.request
    body = {"topic": topic, "title": title, "message": msg}
    if tags:
        body["tags"] = [tags] if isinstance(tags, str) else list(tags)
    if priority:
        body["priority"] = priority
    if click:
        body["click"] = click
    try:
        req = urllib.request.Request(NTFY_URL, data=json.dumps(body, ensure_ascii=False).encode("utf-8"), method="POST",
                                     headers={"Content-Type": "application/json", "User-Agent": "stock-screener"})
        with urllib.request.urlopen(req, timeout=20) as r:
            return 200 <= r.status < 300
    except Exception as e:
        print(f"  [참고] 휴대폰 알림을 보내지 못했습니다: {type(e).__name__}: {str(e)[:120]}")
        return False


def notify_result(ok, err=None, fails_before=None):
    """수집 결과를 보고 2번 연속 실패와 그 뒤 복구를 알린다. fails_before: 이번 전까지 연속 실패 횟수(GitHub은 실행 목록에서, PC는 파일에서)."""
    if not notify_topic():
        return
    if fails_before is None:
        try:
            st = json.loads(NOTIFY_STATE.read_text(encoding="utf-8")) if NOTIFY_STATE.exists() else {}
        except Exception:
            st = {}
        fails_before = int(st.get("fails", 0))
        try:
            CACHE.mkdir(exist_ok=True)
            NOTIFY_STATE.write_text(json.dumps({"fails": 0 if ok else fails_before + 1, "t": f"{dt.datetime.now():%Y-%m-%d %H:%M}"}), encoding="utf-8")
        except OSError:
            pass
    if ok:
        if fails_before >= 2:
            notify("주식검색기 수집 복구", f"{fails_before}번 실패한 뒤 다시 성공했습니다.", "white_check_mark")
    elif fails_before + 1 == 2:
        where = "GitHub 자동 실행" if ACT else "PC"
        notify("주식검색기 수집 2번 연속 실패", f"{where}에서 수집이 연속으로 실패했습니다.\n{str(err or '')[:160]}\n"
               "KRX 비밀번호 만료·KRX 점검일 수 있습니다. PC에서 '자가 진단'을 실행해 보세요.", "warning", 4)


def notify_one(day, new_top, prev_top, n=20):
    """교체일: 새 목록이 정해졌을 때(들어옴·빠짐 포함)."""
    cur = one_select(new_top, n)
    prev = one_select(prev_top, n) if prev_top else None
    names = lambda ts: ", ".join(t[1] for t in ts)
    if prev is None:
        body = f"{day[4:6]}.{day[6:]} 장 마감 자료로 {n}개를 정했습니다(기록 시작).\n{names(cur)}"
    else:
        ps, cs = {t[0] for t in prev}, {t[0] for t in cur}
        ins, outs = [t for t in cur if t[0] not in ps], [t for t in prev if t[0] not in cs]
        body = (f"{day[4:6]}.{day[6:]} 장 마감 자료로 {n}개를 정했습니다. 다음 거래일 시가에 바꿉니다.\n"
                f"새로 {len(ins)}개: {names(ins) or '없음'}\n빠짐 {len(outs)}개: {names(outs) or '없음'}")
    # 알림 주제 이름을 아는 사람은 알림 내용을 볼 수 있으므로, 페이지 주소는 휴대폰 암호를 켠 경우에만 넣는다
    click = None
    try:
        mob = load_secret(MOBILE_DAT)
        if mob and mob.get("owner") and mob.get("path") and pagekey():
            click = mobile_url(mob) + "#order"
    except Exception:
        click = None
    tail = "\n알림을 누르면 주문표가 열립니다." if click else "\n휴대폰 페이지의 '교체일 주문표'에서 수량을 확인하세요."
    notify(f"월간 추천 {int(day[4:6])}월 목록", body + tail, "calendar", **({"click": click} if click else {}))


def gh_fails_before(mob):
    """(GitHub 서버) 끝난 실행 목록에서 바로 앞의 연속 실패 횟수(이번 실행 제외)."""
    try:
        runs = gh_j("GET", f"{gh_repo(mob)}/actions/workflows/{GHA_FILE}/runs?status=completed&per_page=10", mob["token"],
                    what="실행 목록").get("workflow_runs", [])
    except Exception:
        return 0
    n = 0
    for r in runs:
        if r.get("conclusion") == "failure":
            n += 1
        elif r.get("conclusion") == "success":
            break
    return n


def notify_setup():
    """시작 메뉴 '휴대폰 알림 설정'."""
    import secrets as _sec
    print("휴대폰 알림 설정\n" + "=" * 40)
    cur = load_secret(NOTIFY_DAT) or {}
    print("""무료 알림 앱 'ntfy'로 휴대폰에 알립니다: 교체일의 새 목록(들어옴·빠짐), 수집 2번 연속 실패와 복구, GitHub 토큰 만료 임박.
알림에는 종목 이름만 담기고 투자금 같은 개인 정보는 담지 않습니다.""")
    if cur.get("topic"):
        print(f"\n지금 알림 주제: {cur['topic']}")
        ans = input("1) 시험 알림 보내기  2) 알림 끄기  3) 새 주제로 바꾸기  (Enter = 그만두기): ").strip()
        if ans == "1":
            ok = notify("주식검색기 시험 알림", f"PC에서 보낸 시험 알림입니다({dt.datetime.now():%m.%d %H:%M}).", "bell")
            print("  보냈습니다. 휴대폰에 떴는지 확인하세요." if ok else "  보내지 못했습니다(인터넷 연결 확인).")
            return
        if ans == "2":
            NOTIFY_DAT.unlink(missing_ok=True)
            if ACTIONS_CFG.exists():
                mob = load_secret(MOBILE_DAT)
                st = gh_call("DELETE", f"{gh_repo(mob)}/actions/secrets/NTFY_TOPIC", mob["token"])[0] if mob else 0
                print("  GitHub의 알림 주제도 지웠습니다." if st in (204, 404) else "  [참고] GitHub의 알림 주제(비밀값 NTFY_TOPIC)는 저장소 Settings > Secrets에서 직접 지우세요.")
            print("  알림을 껐습니다. 휴대폰 ntfy 앱의 구독도 지우면 됩니다.")
            return
        if ans != "3":
            return
    topic = "jusik-" + "".join(_sec.choice("abcdefghjkmnpqrstuvwxyz23456789") for _ in range(14))
    save_secret(NOTIFY_DAT, {"topic": topic, "since": dt.datetime.now().strftime("%Y-%m-%d")})
    print(f"""
휴대폰에서 할 일:
  1) 'ntfy' 앱을 설치합니다(Play 스토어·App Store, 무료, 가입 없음).
  2) 앱에서 + (구독 / Subscribe to topic)를 누르고 주제 이름에 아래 값을 정확히 넣습니다(서버는 기본 ntfy.sh 그대로).

       주제: {topic}

     또는 휴대폰 브라우저에서 https://ntfy.sh/{topic} 을 열어 둬도 알림이 보입니다.
  주제 이름을 아는 사람은 누구나 알림을 볼 수 있으니 다른 사람에게 알리지 마세요.""")
    if ACTIONS_CFG.exists():
        mob = load_secret(MOBILE_DAT)
        try:
            gh_set_secrets(mob, {"NTFY_TOPIC": topic})
            branch = gh_branch(mob)
            actions_sync(mob, branch)
            print("\nGitHub 자동 실행에도 알림 주제를 등록했습니다(다음 수집부터 알립니다).")
        except Exception as e:
            print(f"\n[주의] GitHub에 알림 주제를 등록하지 못했습니다: {e}\n  '추천 종목 새로 받기'를 한 번 실행하거나 이 설정을 다시 해 주세요.")
    input("\n앱에서 구독을 마쳤으면 Enter를 누르세요. 시험 알림을 보냅니다…")
    ok = notify("주식검색기 알림 연결됨", "이 알림이 보이면 설정이 끝난 것입니다. 교체일(매달 첫 거래일 저녁)에 새 목록을 알려 드립니다.", "tada")
    print("  보냈습니다. 휴대폰에 떴는지 확인하세요." if ok else "  보내지 못했습니다(인터넷 연결 확인). 주제는 저장돼 있으니 나중에 '시험 알림 보내기'로 확인하세요.")


# ---------------------------------------------------------------- KRX 로그인 바꾸기 ----
def recent_trading_day():
    d, err = dt.date.today(), ""
    for _ in range(10):
        if d.weekday() < 5:
            try:
                x = stock.get_market_ohlcv(ymd(d), market="ALL")
                pause()
                if not is_holiday(x):
                    return ymd(d), len(x), ""
            except Exception as e:
                err = f"{type(e).__name__}: {str(e).splitlines()[-1][:160] if str(e) else ''}"
        d -= dt.timedelta(days=1)
    return None, 0, err


def login_setup_ask():
    """(시작 메뉴 'KRX 로그인 바꾸기' 1/2) 새 아이디·비밀번호를 받아 환경변수에 둔다. 그 뒤 프로그램이 평소처럼 KRX에 로그인한다."""
    import getpass
    print("KRX 로그인 바꾸기\n" + "=" * 40)
    print("KRX 정보데이터시스템 비밀번호를 바꿨거나 다른 계정을 쓰려면 여기서 바꿉니다. 먼저 접속해 보고 맞을 때만 저장합니다.")
    uid = input("\nKRX 아이디: ").strip()
    pw = getpass.getpass("KRX 비밀번호(입력해도 화면에 표시되지 않습니다): ")
    if not uid or not pw:
        print("그만뒀습니다.")
        _pause_win()
        sys.exit(0)
    os.environ["KRX_ID"], os.environ["KRX_PW"] = uid, pw
    print("\nKRX에 접속해 봅니다(접속에 실패하면 아이디·비밀번호가 틀렸을 수 있습니다)…")
    return uid, pw


def login_setup_finish(uid, pw):
    """(2/2) 시세를 받아 보고 맞으면 저장. GitHub 자동 실행·클라우드 서버에도 전달."""
    day, n, err = recent_trading_day()
    if not day or n < 100:
        print(f"  시세를 받지 못했습니다({err or '자료 없음'}). 아이디·비밀번호를 확인하세요. 저장하지 않았습니다.")
        return False
    print(f"  접속 성공({day}, {n:,}종목). 저장합니다.")
    save_login(uid, pw)
    if ACTIONS_CFG.exists():
        mob = load_secret(MOBILE_DAT)
        try:
            gh_set_secrets(mob, {"KRX_ID": uid, "KRX_PW": pw})
            print("  GitHub 자동 실행의 로그인 정보도 바꿨습니다. GitHub에서 접속 시험을 합니다…")
            run = gh_wait(mob, gh_dispatch(mob, "test", gh_branch(mob)), 25, "접속 시험")
            for ln in [ln[ln.index("[시험]"):] for ln in gh_run_log(mob, run) if "[시험]" in ln]:
                print("    " + ln)
            print("  GitHub에서도 접속됩니다." if run.get("conclusion") == "success" else "  [주의] GitHub에서는 접속 시험이 실패했습니다. 위 내용을 Claude에게 보내 주세요.")
        except Exception as e:
            print(f"  [주의] GitHub에 전달하지 못했습니다: {e}\n" + TOKEN_HELP)
    if SERVER_CFG.exists():
        try:
            push_secrets(server_cfg())
            print("  클라우드 서버에도 옮겼습니다.")
        except Exception as e:
            print(f"  [주의] 서버에 옮기지 못했습니다: {e}")
    return True


# ---------------------------------------------------------------- 휴대폰 페이지 암호 ----
# 휴대폰 페이지의 데이터(종목 CSV·기록·과거 데이터 파일)를 AES-GCM으로 잠근다. 페이지 틀(프로그램)은 그대로라 누구나 열 수 있지만
# 데이터는 암호를 넣은 휴대폰에서만 풀린다(키는 그 휴대폰에만 저장). 암호 → PBKDF2(30만 번) → 키. 같은 내용은 같은 암호문이 되게
# 자료마다 번호(IV)를 내용 해시로 정해, 안 바뀐 파일은 휴대폰이 다시 받지 않는다.
PAGEKEY_DAT = HERE / "pagekey.dat"
PAGEKEY_ITER = 300000


def pagekey_derive(password, salt):
    import hashlib
    return hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), bytes.fromhex(salt), PAGEKEY_ITER, dklen=32).hex()


def pagekey():
    """{'salt': hex, 'key': hex} 또는 None. (GitHub 서버) 비밀값 PAGE_KEY = 'salt:key'."""
    v = os.environ.get("PAGE_KEY", "")
    if ":" in v:
        s, k = v.strip().split(":", 1)
        return {"salt": s, "key": k}
    return load_secret(PAGEKEY_DAT)


def page_encrypt(key, data, raw=False):
    """gzip → AES-GCM. 돌려주는 값: iv(12바이트)+암호문+태그를 raw면 바이트로, 아니면 base64 글자로.
    iv는 키와 내용의 해시로 정한다(같은 내용 → 같은 암호문. 다른 내용에 같은 iv가 겹칠 확률은 무시할 만큼 작다)."""
    import base64
    import gzip
    import hashlib
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    plain = data if isinstance(data, (bytes, bytearray)) else str(data).encode("utf-8")
    k = bytes.fromhex(key["key"])
    iv = hashlib.sha256(k + plain).digest()[:12]
    out = iv + AESGCM(k).encrypt(iv, gzip.compress(plain, 6, mtime=0), None)
    return out if raw else base64.b64encode(out).decode()


def page_lock(html, key):
    """올리기 직전: 페이지 안의 데이터(종목 CSV·기록·추천값)를 잠근 글자로 바꾸고 잠금 표시(/*LK*/)를 넣는다."""
    dec = json.JSONDecoder()
    out = html

    def lock_at(i):
        nonlocal out
        val, end = dec.raw_decode(out[i:])
        if val is None:
            return
        s = val if isinstance(val, str) else json.dumps(val, ensure_ascii=False)
        out = out[:i] + json.dumps(page_encrypt(key, s)) + out[i + end:]
    lock_at(out.index("let EMB=") + len("let EMB="))
    i = out.index("let SUG=")
    lock_at(i + len("let SUG="))
    lock_at(out.index(",PERF=", i) + len(",PERF="))
    return out.replace("/*LK*/null/*LK*/", "/*LK*/" + json.dumps({"salt": key["salt"], "iter": PAGEKEY_ITER}) + "/*LK*/", 1)


def pagekey_setup():
    """시작 메뉴 '휴대폰 암호 설정'."""
    import getpass
    import secrets as _sec
    print("휴대폰 페이지 암호 설정\n" + "=" * 40)
    print("""휴대폰 페이지의 데이터(종목·기록)를 암호로 잠급니다. 주소를 아는 사람도 암호 없이는 내용을 볼 수 없습니다.
휴대폰(브라우저)마다 처음 한 번 암호를 넣고, 그 뒤로는 그 휴대폰에 키가 남아 다시 묻지 않습니다.
암호를 잊으면 여기서 새로 정하면 됩니다(그러면 모든 휴대폰에서 다시 넣어야 합니다).""")
    cur = pagekey()
    if cur:
        print("\n지금 암호가 걸려 있습니다.")
        ans = input("1) 암호 바꾸기  2) 암호 끄기  (Enter = 그만두기): ").strip()
        if ans == "2":
            PAGEKEY_DAT.unlink(missing_ok=True)
            if ACTIONS_CFG.exists():
                mob = load_secret(MOBILE_DAT)
                gh_call("DELETE", f"{gh_repo(mob)}/actions/secrets/PAGE_KEY", mob["token"])
            _page_republish("암호를 껐습니다")
            return
        if ans != "1":
            return
    while True:
        pw = getpass.getpass("\n새 암호(6자 이상, 화면에 표시되지 않음): ")
        if len(pw) < 6:
            print("  6자 이상이어야 합니다.")
            continue
        if pw != getpass.getpass("한 번 더: "):
            print("  두 입력이 다릅니다.")
            continue
        break
    salt = _sec.token_hex(16)
    key = {"salt": salt, "key": pagekey_derive(pw, salt)}
    save_secret(PAGEKEY_DAT, key)
    _page_republish("암호를 걸었습니다", key)


def _page_republish(what, key=None):
    """암호 설정을 바꾼 뒤 휴대폰 페이지를 새 상태로 다시 올린다."""
    if ACTIONS_CFG.exists():
        mob = load_secret(MOBILE_DAT)
        try:
            if key:
                gh_set_secrets(mob, {"PAGE_KEY": f"{key['salt']}:{key['key']}"})
            print(f"\n{what}. GitHub에서 페이지를 다시 올립니다…")
            actions_pc_run(open_page=False)
        except Exception as e:
            print(f"  [주의] GitHub에 전달하지 못했습니다: {e}\n  '추천 종목 새로 받기'를 한 번 실행해 주세요.")
    elif SERVER_CFG.exists():
        print(f"\n{what}. 클라우드 서버는 아직 이 기능을 지원하지 않습니다. PC 수집으로 되돌리거나 GitHub 자동 실행으로 옮겨 주세요.")
    else:
        page = HERE / "검색기.html"
        if page.exists() and load_secret(MOBILE_DAT):
            print(f"\n{what}. 휴대폰 페이지를 다시 올립니다…")
            maybe_publish(page)
        else:
            print(f"\n{what}. 다음 수집 때부터 적용됩니다.")
    print("휴대폰에서 페이지를 새로 고치면 암호를 묻습니다." if key else "휴대폰에서 페이지를 새로 고치면 암호 없이 열립니다.")


if ACT:
    actions_prepare()
if "--uninstall" in sys.argv:
    uninstall()
if "--notify-setup" in sys.argv or "--pagekey-setup" in sys.argv or "--alarm-setup" in sys.argv:
    try:
        if "--alarm-setup" in sys.argv:
            alarm_setup()
        else:
            notify_setup() if "--notify-setup" in sys.argv else pagekey_setup()
    except Exception:
        import traceback
        traceback.print_exc()
        print("\n오류가 났습니다. 이 창을 캡처해 Claude에게 보내 주세요.")
    finally:
        _pause_win()
    sys.exit(0)
LOGIN_NEW = login_setup_ask() if "--login-setup" in sys.argv else None  # 아래에서 평소처럼 KRX에 로그인한 뒤 맨 끝에서 저장한다
if "--actions-setup" in sys.argv or "--actions-off" in sys.argv:
    try:
        if "--actions-off" in sys.argv:
            actions_off()
        else:
            actions_setup()
    except Exception:
        import traceback
        traceback.print_exc()
        print("\n오류가 났습니다. 이 창을 캡처해 Claude에게 보내 주세요. PC 수집은 그대로입니다.")
    finally:
        _pause_win()
    sys.exit(0)
if __name__ == "__main__" and sys.platform == "win32" and ACTIONS_CFG.exists() and "--diagnose" in sys.argv:
    try:  # GitHub이 수집하므로 PC에서 KRX에 접속할 필요 없이 GitHub 실행 상태를 본다
        actions_diagnose()
    except Exception as e:
        print(f"\n[오류] {type(e).__name__}: {e}")
    finally:
        _pause_win()
    sys.exit(0)
if (__name__ == "__main__" and sys.platform == "win32" and ACTIONS_CFG.exists()
        and not any(x in sys.argv for x in ("--diagnose", "--mobile-setup", "--dart-setup"))):
    if AUTO:  # GitHub이 수집하므로 PC 예약이 남아 있었다면 지우고 끝낸다
        print("GitHub 자동 실행이 수집하므로 PC 자동 수집은 건너뜁니다.")
        unregister_tasks()
        sys.exit(0)
    try:
        actions_pc_run()
    except Exception as e:
        print(f"\n[오류] {type(e).__name__}: {e}")
        _pause_win()
        sys.exit(1)
    sys.exit(0)

if "--server-install" in sys.argv:
    _un = "--unattended" in sys.argv
    _ok = False
    if _un:  # 사람 없이 실행: 화면 대신 기록 파일로
        _lf = open(MIG_LOG, "a", encoding="utf-8", buffering=1)
        sys.stdout = sys.stderr = _lf
        print(f"\n===== {dt.datetime.now():%Y-%m-%d %H:%M} 자동 옮기기 =====")
    try:
        _ok = server_install(_un) is not False
    except Exception:
        import traceback
        traceback.print_exc()
    finally:
        if not _un:
            _pause_win()
    if _un:
        after_unattended(_ok)
    sys.exit(0 if _ok else 1)
if "--server-import" in sys.argv:
    server_import()
    sys.exit(0)
if "--server-setup" in sys.argv:
    server_setup()
    sys.exit(0)
if "--server-stop" in sys.argv:
    set_cron([])
    print("서버 예약 수집을 껐습니다.")
    sys.exit(0)
if __name__ == "__main__" and sys.platform == "win32" and SERVER_CFG.exists() and "--diagnose" in sys.argv:
    try:  # PC에서 KRX에 접속할 필요 없이 서버의 진단 결과만 받아 온다
        server_diagnose()
    finally:
        _pause_win()
    sys.exit(0)
if (__name__ == "__main__" and sys.platform == "win32" and SERVER_CFG.exists()
        and not any(x in sys.argv for x in ("--diagnose", "--mobile-setup", "--dart-setup"))):
    if AUTO:  # 서버가 수집하므로 PC 예약이 남아 있었다면 지우고 끝낸다
        print("클라우드 서버가 수집하므로 PC 자동 수집은 건너뜁니다.")
        unregister_tasks()
        sys.exit(0)
    try:
        server_pc_run()
    except Exception as e:
        print(f"\n[오류] {type(e).__name__}: {e}")
        _pause_win()
        sys.exit(1)
    sys.exit(0)

if "--dart-setup" in sys.argv:
    try:
        dart_setup()
        if sys.platform == "win32" and SERVER_CFG.exists() and DART_DAT.exists():
            print("\n클라우드 서버에도 키를 옮깁니다…")
            push_secrets(server_cfg())
        if sys.platform == "win32" and ACTIONS_CFG.exists() and DART_DAT.exists():
            print("\nGitHub 자동 실행의 비밀값에도 키를 넣습니다…")
            try:
                gh_set_secrets(load_secret(MOBILE_DAT), {"DART_KEY": dart_key()})
                print("  넣었습니다. 다음 수집부터 쓰입니다.")
            except Exception as e:
                print(f"  넣지 못했습니다: {e}\n" + TOKEN_HELP)
    finally:
        if sys.platform == "win32":
            input("\nEnter를 누르면 창이 닫힙니다.")
    sys.exit(0)

if "--mobile-setup" in sys.argv:
    try:
        mobile_setup()
    finally:
        if sys.platform == "win32":
            input("\nEnter를 누르면 창이 닫힙니다.")
    sys.exit(0)


def night_expected(now):
    """지금 볼 수 있어야 하는 가장 최근 야간장(시작일). 야간장은 평일 18:00 시작, 다음 날 06:00 끝."""
    d = (now - dt.timedelta(hours=6)).date() - dt.timedelta(days=1)
    while d.weekday() >= 5:
        d -= dt.timedelta(days=1)
    return d


def missed_schedule(name, last, on_at, now):
    """예약 시각을 건너뛰었는지. (False, 설명)=PC가 켜져 있는데도 안 돎, (None, 설명)=PC가 꺼져 있던 동안 건너뜀, None=문제없음."""
    try:
        last = dt.datetime.fromisoformat(last) if last else None
    except ValueError:
        last = None
    if last is None or last.year < 2000:
        return None
    if name == NIGHT_TASK:
        times, days = ["06:10"], (1, 2, 3, 4, 5)
    else:
        times, days = TASK_TIMES, (0, 1, 2, 3, 4)
    sched, d = [], last.date()
    while d <= now.date():
        if d.weekday() in days:
            for t in times:
                x = dt.datetime.combine(d, dt.time(int(t[:2]), int(t[3:])))
                if last + dt.timedelta(minutes=1) < x <= now - dt.timedelta(minutes=15):
                    sched.append(x)
        d += dt.timedelta(days=1)
    if not sched:
        return None
    while_on = [x for x in sched if on_at is not None and x >= on_at + dt.timedelta(minutes=10)]
    if len(while_on) >= 2:
        return False, f"PC가 켜져 있는데도 예약 {len(while_on)}번이 실행되지 않음({while_on[-1]:%H:%M} 등)"
    if name == NIGHT_TASK:
        return None, f"{sched[-1]:%m.%d %H:%M} 예약은 PC가 꺼져 있어 건너뜀(야간선물은 PC를 켠 뒤 첫 자동 수집 때 함께 받음)"
    return None, f"PC가 꺼져 있던 동안 예약 {len(sched)}번 건너뜀(로그인 5분 뒤 따라잡기 수집)"


def server_sched_items(item, now):
    """(서버) 예약 등록 상태와 마지막 실행을 점검한다. 돌려주는 값: 서버가 켜진 시각."""
    import re
    import shutil
    import subprocess
    on_at = None
    try:
        on_at = dt.datetime.now() - dt.timedelta(seconds=float(open("/proc/uptime").read().split()[0]))
    except Exception:
        pass
    r = subprocess.run(["crontab", "-l"], capture_output=True, text=True)
    n = sum(CRON_MARK in ln for ln in r.stdout.splitlines()) if r.returncode == 0 else 0
    want = len(cron_lines())
    last = None
    if LOG_FILE.exists():
        hits = re.findall(r"^===== (\d{4}-\d{2}-\d{2} \d{2}:\d{2}) 자동 수집", LOG_FILE.read_text(encoding="utf-8", errors="replace"), flags=re.M)
        last = hits[-1].replace(" ", "T") if hits else None
    good = n == want
    hint = ""
    miss = missed_schedule(TASK_NAME, last, on_at, now)
    if miss:
        hint = " · " + miss[1].replace("PC가", "서버가")
        good = False if miss[0] is False else (None if good else good)
    item("서버 예약 수집", good, f"예약 {n}줄(기대 {want}줄), 마지막 자동 실행 {last or '-'}, 서버 켜진 시각 {on_at:%m.%d %H:%M}" + hint
         if on_at else f"예약 {n}줄(기대 {want}줄), 마지막 자동 실행 {last or '-'}" + hint)
    env = {k: v for k, v in os.environ.items() if k != "TZ"}
    z = subprocess.run(["date", "+%z"], capture_output=True, text=True, env=env).stdout.strip()
    item("서버 시간대", z == "+0900", "한국 시간" if z == "+0900" else f"{z}(예약 시각이 어긋남)")
    try:
        mem = {ln.split(":")[0]: int(ln.split()[1]) for ln in open("/proc/meminfo") if ln.split()}
        free = shutil.disk_usage(HERE).free / 1e9
        item("서버 자원", free > 3, f"메모리 {mem['MemTotal'] / 1048576:.1f}GB(지금 사용 가능 {mem['MemAvailable'] / 1048576:.1f}GB), 디스크 남은 공간 {free:.0f}GB")
    except Exception:
        pass
    return on_at


def diagnose():
    """시작 메뉴 '주식검색기 자가 진단': 설치 상태를 점검해 바탕화면에 결과 파일을 만든다. 아이디·비밀번호·토큰은 적지 않는다."""
    import platform
    import re
    if sys.platform == "win32" and SERVER_CFG.exists():
        return server_diagnose()
    lines, ok_all = [], True

    def out(s=""):
        print(s)
        lines.append(s)

    def item(name, ok, detail=""):
        nonlocal ok_all
        ok_all = ok_all and ok is not False
        mark = "정상" if ok is True else ("확인 필요" if ok is False else "참고")
        out(f"[{mark}] {name}" + (f" - {detail}" if detail else ""))

    now = dt.datetime.now()
    out(f"주식검색기 자가 진단 결과 ({now:%Y-%m-%d %H:%M})")
    osname = f"Windows {platform.release()}" if sys.platform == "win32" else f"서버 {platform.platform(terse=True)} {platform.machine()}"
    out(f"버전 v{VERSION} · 설치 폴더 {HERE} · {osname} · Python {platform.python_version()}")
    out("=" * 60)
    # 1) 로그인 정보
    saved = None
    if LOGIN_DAT.exists():
        try:
            saved = load_login()
        except Exception:
            saved = None
        item("KRX 로그인 정보", bool(saved), "암호화 저장됨, 풀기 성공" if saved else "암호화 파일을 풀지 못함(다른 Windows 계정?)")
    elif LOGIN_FILE.exists():
        saved = load_login()
        item("KRX 로그인 정보", True, "텍스트로 저장됨(다음 실행 때 암호화로 바뀜)" if sys.platform == "win32" else "서버 사용자만 읽을 수 있는 파일로 저장됨")
    else:
        item("KRX 로그인 정보", False, "저장된 정보 없음. '추천 종목 새로 받기'를 실행해 로그인하세요")
    # 2) 작업 스케줄러(Windows) / 예약 실행(서버)
    if sys.platform == "win32":
        on_at = None  # 이번에 PC를 켜고 로그인한 시각(탐색기 시작 시각)
        try:
            t_on = ps_out("(Get-Process explorer -ErrorAction SilentlyContinue | Sort-Object StartTime | Select-Object -First 1).StartTime.ToString('s')")
            on_at = dt.datetime.fromisoformat(t_on.strip()) if t_on.strip() else None
        except Exception:
            pass
        for name, want in ((TASK_NAME, len(TASK_TIMES) + 1), (NIGHT_TASK, 1)):
            js = ps_out(f"$t=Get-ScheduledTask -TaskName {q(name)} -ErrorAction SilentlyContinue; if(-not $t){{'없음'}} else {{"
                        f"$i=Get-ScheduledTaskInfo -TaskName {q(name)}; "
                        "[pscustomobject]@{State=[string]$t.State;Triggers=$t.Triggers.Count;Last=$(if($i.LastRunTime){$i.LastRunTime.ToString('s')}else{''});"
                        "Result=('0x{0:X}' -f $i.LastTaskResult);Next=$(if($i.NextRunTime){$i.NextRunTime.ToString('s')}else{''})} | ConvertTo-Json -Compress}")
            if js.startswith("{"):
                try:
                    d = json.loads(js)
                    res = d.get("Result", "")
                    if name == TASK_NAME and d.get("Triggers") == len(TASK_TIMES):
                        want = len(TASK_TIMES)  # 로그인 따라잡기를 등록하지 못한 PC(예전 방식)도 정상으로 본다
                    good = d.get("Triggers") == want and res in ("0x0", "0x41303", "0x41301")
                    hint = {"0x41303": "아직 한 번도 안 돎", "0x41301": "지금 실행 중", "0xC000013A": "중간에 강제 종료됨",
                            "0x1": "실행 중 오류(자동수집_기록.txt 확인)"}.get(res, "")
                    if not good and d.get("Triggers") == want and res in ("0xC000013A", "0x1"):
                        # 한 번 끊긴 기록인지, 계속 끊기는지: 그 뒤에 검색기 화면이 새로 저장됐거나 지금 다시 돌고 있으면 지난 일
                        try:
                            last = dt.datetime.fromisoformat(d.get("Last") or "")
                        except ValueError:
                            last = None
                        pg = HERE / "검색기.html"
                        later = last is not None and pg.exists() and dt.datetime.fromtimestamp(pg.stat().st_mtime) > last + dt.timedelta(minutes=1)
                        try:
                            running = LOCK_FILE.exists() and pid_alive(int(LOCK_FILE.read_text(encoding="utf-8").strip() or 0))
                        except (OSError, ValueError):
                            running = False
                        if later or running:
                            good = None
                            hint = ("한 번 강제 종료된 기록(설치·재설정 중이거나 PC를 끌 때 생김). " if res == "0xC000013A" else
                                    "지난번 실행이 오류로 끝난 기록(다른 수집과 겹쳐 건너뛰었거나 일시적인 접속 오류). ") + (
                                "그 뒤 정상 수집됐으므로 문제없음" if later else "지금 다시 수집 중")
                    miss = missed_schedule(name, d.get("Last"), on_at, now)
                    if miss:
                        hint = (hint + " · " if hint else "") + miss[1]
                        if miss[0] is False:
                            good = False
                        elif good:
                            good = None
                    item(f"자동 일정 '{name}'", good,
                         f"상태 {d.get('State')}, 일정 {d.get('Triggers')}개(기대 {want}개), 마지막 실행 {d.get('Last')} 결과 {res}{' ' + hint if hint else ''}, 다음 실행 {d.get('Next')}")
                except ValueError:
                    item(f"자동 일정 '{name}'", None, js[:200])
            else:
                item(f"자동 일정 '{name}'", False, "등록되어 있지 않음. 설치 파일을 다시 실행하세요" if "없음" in js else js[:200])
    else:
        on_at = server_sched_items(item, now)
    # 3) 수집 중 표시
    if LOCK_FILE.exists():
        try:
            pid = int(LOCK_FILE.read_text(encoding="utf-8").strip() or 0)
        except (OSError, ValueError):
            pid = 0
        item("'수집 중' 표시", None if pid_alive(pid) else False, "지금 수집 중" if pid_alive(pid) else "끊긴 수집이 남긴 표시(다음 실행 때 자동 정리)")
    else:
        item("'수집 중' 표시", True, "없음")
    # 4) 검색기 화면
    page = HERE / "검색기.html"
    if page.exists():
        html = page.read_text(encoding="utf-8", errors="replace")
        m = re.search(ASOF_RE, html, flags=re.S)
        asof = {}
        try:
            asof = json.loads(m.group(1)) if m else {}
        except ValueError:
            pass
        age = (now - dt.datetime.fromtimestamp(page.stat().st_mtime)).total_seconds() / 3600
        item("검색기.html", age < 30 or now.weekday() >= 5,
             f"마지막 수집 {asof.get('t', '?')}, 기준일 {asof.get('d', '?')} {asof.get('s', '')}, {age:.1f}시간 전 저장")
        fm = re.search(FAIL_RE, html, flags=re.S)
        if fm and "null" not in fm.group(0):
            item("최근 수집 실패 표시", False, fm.group(0)[:200])
        nm = (asof.get("mkt") or {}).get("night") if isinstance(asof, dict) else None
        exp = night_expected(now)
        got = re.search(r"(\d{2})\.(\d{2})", (nm or {}).get("when", "")) if nm else None
        fresh = bool(got) and got.group(0) == exp.strftime("%m.%d")
        late = on_at is None or now - on_at > dt.timedelta(minutes=20)
        item("야간선물", None if fresh or not late else False,
             (f"{nm['v']} ({nm['when']})" if nm else "값 없음(KRX 링크로 표시)") +
             ("" if fresh else f" · 최신은 {exp:%m.%d} 밤 값이어야 함" + ("(전날이 휴장일이었다면 정상)" if late else "(PC를 켠 지 얼마 안 돼 곧 받습니다)")))
    else:
        item("검색기.html", False, "아직 없음")
    # 5) 휴대폰 보기
    cfg = load_secret(MOBILE_DAT)
    if cfg:
        try:
            gh("GET", f"/repos/{cfg['owner']}/{cfg['repo']}", cfg["token"])
            item("휴대폰 보기(GitHub)", True, f"{mobile_url(cfg)} · 토큰 만료 {GH_TOKEN_EXP or '없음'}")
        except Exception as e:
            item("휴대폰 보기(GitHub)", False, f"{mobile_url(cfg)} · {e}")
    else:
        item("휴대폰 보기(GitHub)", None, "설정 안 함")
    # 5-1) OpenDART
    if DART_DAT.exists():
        stt = dart_state()
        nco = len(list(DART_DIR.glob("*.json"))) - sum((DART_DIR / x).exists() for x in ("state.json", "universe.json")) if DART_DIR.exists() else 0
        item("OpenDART 분기 실적", bool(dart_key()),
             f"키 저장됨, 대상 {len(dart_universe())}종목 중 {nco}곳 받음, 마지막 확인 {stt.get('last_sync', '-')}, 오늘 요청 {stt.get('calls', {}).get('n', 0)}번")
    else:
        item("OpenDART 분기 실적", None, "키 설정 안 함(KRX 연간 실적 사용)")
    # 6) KRX 연결
    if saved:
        try:
            import io
            import contextlib
            with contextlib.redirect_stdout(io.StringIO()):
                from pykrx import stock as _s
                k = _s.get_index_ohlcv_by_date(ymd(now.date() - dt.timedelta(days=10)), ymd(now.date()), "1001", name_display=False)
            item("KRX 연결", len(k) > 0, f"코스피 지수 {len(k)}일치 받음, 마지막 {str(k.index[-1])[:10] if len(k) else '-'}")
        except Exception as e:
            item("KRX 연결", False, f"{type(e).__name__}: {str(e)[:150]}")
        try:  # 공매도 자료(거래·순보유잔고)가 실제로 받아지는지
            import io
            import contextlib
            from pykrx.website import krx as _kx
            got_t = got_b = None
            for back in range(1, 9):
                d0 = ymd(now.date() - dt.timedelta(days=back))
                with contextlib.redirect_stdout(io.StringIO()):
                    if got_t is None:
                        x = _kx.get_shorting_trading_value_and_volume_by_ticker(d0, "KOSPI", ["주식"])
                        if x is not None and len(x) and x[("거래대금", "공매도")].sum() > 0:
                            got_t = (d0, len(x))
                    if got_b is None:
                        y = _kx.get_shorting_balance_by_ticker(d0, "KOSPI")
                        if y is not None and len(y) and y["공매도잔고"].sum() > 0:
                            got_b = (d0, len(y))
                if got_t and got_b:
                    break
            item("KRX 공매도 자료", bool(got_t and got_b),
                 f"거래 {f'{got_t[0]} {got_t[1]}종목' if got_t else '못 받음'} · 순보유잔고 {f'{got_b[0]} {got_b[1]}종목' if got_b else '못 받음'}")
        except Exception as e:
            item("KRX 공매도 자료", False, f"{type(e).__name__}: {str(e)[:150]}")
    # 7) 용량
    size = lambda ps_: sum(f.stat().st_size for f in ps_ if f.is_file()) / 1e6
    item("저장 용량", None, f"시세 캐시 {size(CACHE.glob('*')) if CACHE.exists() else 0:.0f}MB, "
                           f"CSV {len(list(HERE.glob('screener_*.csv')))}개 {size(HERE.glob('screener_*.csv')):.0f}MB, "
                           f"기록 파일 {LOG_FILE.stat().st_size / 1e6 if LOG_FILE.exists() else 0:.1f}MB")
    # 8) 기록 마지막 부분(KRX 아이디는 가림)
    out("")
    out("자동수집_기록.txt 마지막 40줄:")
    if LOG_FILE.exists():
        tail = LOG_FILE.read_text(encoding="utf-8", errors="replace").splitlines()[-40:]
        for ln in tail:
            out("  " + re.sub(r"(ID:\s*)\S+", r"\1***", ln))
    out("")
    out("종합: " + ("문제없어 보입니다." if ok_all else "'확인 필요' 항목을 확인해 주세요. 이 파일을 Claude에게 보내면 원인을 찾아 드립니다."))
    desk = desktop_dir()
    f = desk / "주식검색기_진단결과.txt"
    f.write_text("\n".join(lines), encoding="utf-8")
    print(f"\n결과를 저장했습니다: {f}")
    try:
        os.startfile(f)  # type: ignore[attr-defined]
    except Exception:
        pass


if "--diagnose" in sys.argv:  # 진단은 질문 없이, 저장된 로그인이 있으면 그걸로 접속해 본다
    try:
        _sv = load_login()
        if _sv:
            os.environ["KRX_ID"], os.environ["KRX_PW"] = _sv
    except Exception:
        pass
elif "--uninstall" not in sys.argv and "--mobile-setup" not in sys.argv:
    ensure_login_env()
try:  # KRX가 응답하지 않으면 끝없이 기다리지 않고 90초 뒤 오류로 넘어간다(pykrx는 시간 제한 없이 요청한다)
    import requests as _rq  # noqa: E402
    _orig_request = _rq.sessions.Session.request

    def _request_with_timeout(self, method, url, **kw):
        if kw.get("timeout") is None:
            kw["timeout"] = 90
        return _orig_request(self, method, url, **kw)
    _rq.sessions.Session.request = _request_with_timeout
except Exception:  # pragma: no cover
    pass


def _import_pykrx():
    """pykrx는 불러올 때 KRX에 로그인한다. KRX가 잠깐 접속을 거절하면(점검·일시 제한) 기다렸다가 다시 시도한다."""
    waits = (20, 60, 120)
    for attempt in range(len(waits) + 1):
        try:
            from pykrx import stock as _st
            return _st
        except Exception as e:  # SSLError, ConnectionError 등
            msg = f"{type(e).__name__}: {str(e).splitlines()[-1][:160] if str(e) else ''}"
            for k in [k for k in sys.modules if k == "pykrx" or k.startswith("pykrx.")]:
                del sys.modules[k]  # 반쯤 불러온 상태를 지우고 처음부터 다시
            if attempt == len(waits):
                print("\n[KRX 접속 실패] KRX 정보데이터시스템(data.krx.co.kr)에 접속하지 못했습니다.")
                print(f"  원인: {msg}")
                print("  KRX 점검이거나 일시적인 접속 제한일 수 있습니다. 브라우저에서 data.krx.co.kr이 열리는지 확인하고,")
                print("  10~30분 뒤 다시 실행해 주세요. 받아 둔 데이터와 설정은 그대로 남아 있습니다.")
                if "--diagnose" in sys.argv:
                    return None
                sys.exit(1)
            print(f"  [KRX 접속 실패] {msg}\n  {waits[attempt]}초 뒤 다시 시도합니다({attempt + 1}/{len(waits)})…")
            time.sleep(waits[attempt])


stock = _import_pykrx()  # noqa: E402

try:  # 종목명 일괄 조회(내부 함수). 없으면 종목별 조회로 대체
    from pykrx.website import krx as _krx
except Exception:  # pragma: no cover
    _krx = None


# ---------------------------------------------------------------- 유틸 ------
def ymd(d):
    return d.strftime("%Y%m%d")


def pause():
    time.sleep(SLEEP)
    try:  # 오래 걸리는 첫 수집 중에도 '진행 중' 표시가 낡지 않게
        if LOCK_FILE.exists():
            os.utime(LOCK_FILE, None)
    except OSError:
        pass


def is_holiday(df):
    if df is None or len(df) == 0:
        return True
    cols = [c for c in ("거래량", "거래대금") if c in df.columns]
    return bool(cols) and float(df[cols].abs().to_numpy().sum()) == 0.0


def load_day_ohlcv(day):
    """하루치 전종목 시세. 캐시가 있으면 캐시 사용. 휴장일이면 None."""
    CACHE.mkdir(exist_ok=True)
    f = CACHE / f"ohlcv_{day}.pkl"
    today = ymd(dt.date.today())
    # 오늘 데이터는 애프터마켓(~20:00)까지 바뀌므로 캐시하지 않고 매번 새로 받는다
    if f.exists() and day != today:
        df = pd.read_pickle(f)
        return None if df is None or len(df) == 0 else df
    df = stock.get_market_ohlcv(day, market="ALL")
    pause()
    if is_holiday(df):
        if day != today:  # 휴장일만 기록(오늘은 나중에 다시 받도록)
            pd.DataFrame().to_pickle(f)
        return None
    df = df[["시가", "고가", "저가", "종가", "거래량", "거래대금", "등락률"]].copy()
    df.index = df.index.astype(str)
    if day != today:
        df.to_pickle(f)
    return df


def collect_history(base_day, n_days):
    """기준일부터 거꾸로 n_days 영업일의 시세를 모은다."""
    frames, d = [], dt.datetime.strptime(base_day, "%Y%m%d").date()
    tries = 0
    while len(frames) < n_days and tries < n_days * 2 + 30:
        tries += 1
        if d.weekday() < 5:
            day = ymd(d)
            df = load_day_ohlcv(day)
            if df is not None:
                df = df.copy()
                df["날짜"] = day
                frames.append(df)
                if len(frames) % 20 == 0:
                    print(f"  시세 {len(frames)}/{n_days}일 ({day})")
        d -= dt.timedelta(days=1)
    if not frames:
        raise SystemExit("시세를 하나도 받지 못했습니다. KRX 로그인 정보를 확인하세요.")
    if n_days >= 100:
        print(f"  시세 {len(frames)}/{n_days}일 받음")
    hist = pd.concat(frames)
    hist.index.name = "종목코드"
    return hist.reset_index()


def ticker_names(day):
    """KOSPI/KOSDAQ 종목코드 → (종목명, 시장)."""
    rows = []
    for mkt in ("KOSPI", "KOSDAQ"):
        if _krx is not None:
            try:
                s = _krx.get_market_ticker_and_name(day, mkt)
                rows += [(str(t), str(n), mkt) for t, n in s.items()]
                pause()
                continue
            except Exception:
                pass
        for t in stock.get_market_ticker_list(day, market=mkt):
            rows.append((str(t), stock.get_market_ticker_name(t), mkt))
        pause()
    return pd.DataFrame(rows, columns=["종목코드", "종목명", "시장"]).drop_duplicates("종목코드")


def listed_codes(day):
    """그날 코스피·코스닥 종목코드(이름 없이, 시장마다 요청 한 번)."""
    out = set()
    for mkt in ("KOSPI", "KOSDAQ"):
        try:
            if _krx is None:
                raise RuntimeError("no krx")
            out |= {str(t) for t in _krx.get_market_ticker_and_name(day, mkt).index}
        except Exception:
            out |= {str(t) for t in stock.get_market_ticker_list(day, market=mkt)}
        pause()
    return out


def net_buy(from_day, to_day, investor):
    """기간 순매수거래대금(억원), 종목코드 인덱스."""
    parts = []
    for mkt in ("KOSPI", "KOSDAQ"):
        try:
            df = stock.get_market_net_purchases_of_equities(from_day, to_day, mkt, investor)
            pause()
            if df is not None and len(df):
                parts.append(df["순매수거래대금"])
        except Exception as e:
            print(f"  [경고] {mkt} {investor} 순매수 조회 실패: {e}")
    if not parts:
        return pd.Series(dtype=float)
    s = pd.concat(parts)
    s.index = s.index.astype(str)
    return (s / EOK).groupby(level=0).sum()


# ---------------------------------------------------------------- 지표 ------
def adjust_prices(g):
    """
    일별 전종목 시세는 수정주가가 아니므로, 액면분할·무상증자 등으로
    종가 비율과 KRX 등락률(기준가 대비)이 어긋나는 날을 찾아 과거 가격을 보정한다.
    """
    g = g.sort_values("날짜").copy()
    c = g["종가"].astype(float)
    prev = c.shift(1)
    raw = c / prev
    krx = 1 + g["등락률"].astype(float) / 100
    k = (raw / krx).where((prev > 0) & (krx > 0), 1.0)
    k = k.where((k - 1).abs() > 0.03, 1.0)  # 3% 넘게 어긋날 때만 기업행위로 판단
    # 날짜 t의 보정계수 = t 이후 모든 이벤트 k의 곱
    factor = k[::-1].cumprod()[::-1].shift(-1).fillna(1.0)
    g["_k"] = k  # 그날 일어난 주식 수 변경 배율(분할 0.2 등, 없으면 1) — 월초 재무값 보정에 쓴다
    for col in ("시가", "고가", "저가", "종가"):
        g[col] = g[col].astype(float) * factor
    g["거래량"] = g["거래량"].astype(float) / factor
    # 거래정지일: 시가·고가·저가가 0 → 종가로 채움
    for col in ("시가", "고가", "저가"):
        g[col] = g[col].where(g[col] > 0, g["종가"])
    return g


def rsi(close, n=14):
    diff = close.diff()
    up = diff.clip(lower=0).ewm(alpha=1 / n, adjust=False).mean()
    dn = (-diff.clip(upper=0)).ewm(alpha=1 / n, adjust=False).mean()
    rs = up / dn.replace(0, np.nan)
    out = 100 - 100 / (1 + rs)
    return out.where(dn > 0, 100.0)


def pct(a, b):
    return (a / b - 1) * 100 if b and b > 0 and not np.isnan(b) else np.nan


def tech_row(g):
    """g: adjust_prices()로 보정된 한 종목의 일별 시세."""
    c, h, v = g["종가"], g["고가"], g["거래량"]
    n = len(c)
    last = float(c.iloc[-1])

    def ma(w):
        return float(c.rolling(w).mean().iloc[-1]) if n >= w else np.nan

    ma5, ma20, ma60, ma120 = ma(5), ma(20), ma(60), ma(120)
    m5s, m20s = c.rolling(5).mean(), c.rolling(20).mean()
    above = (m5s > m20s)
    golden = bool(n >= 26 and above.iloc[-1] and (~above.iloc[-6:-1]).any())
    def crossed(w):
        """최근 3일 안에 종가가 w일선을 아래에서 위로 넘었고, 지금도 그 위에 있으면 1."""
        if n < w + 4:
            return 0
        m = c.rolling(w).mean()
        if not c.iloc[-1] > m.iloc[-1]:
            return 0
        return int(any(c.iloc[-k] > m.iloc[-k] and c.iloc[-k - 1] <= m.iloc[-k - 1] for k in (1, 2, 3)))

    hi52 = float(h.iloc[-250:].max())
    vol20 = float(v.iloc[-21:-1].mean()) if n >= 21 else np.nan
    ret = c.pct_change()

    def back(d):
        return pct(last, float(c.iloc[-1 - d])) if n > d else np.nan

    return {
        "종가": last,
        "MA5": ma5, "MA20": ma20, "MA60": ma60, "MA120": ma120,
        "정배열": int(all(not np.isnan(x) for x in (ma5, ma20, ma60, ma120))
                      and ma5 > ma20 > ma60 > ma120),
        "골든크로스5일": int(golden),
        "이격도20": last / ma20 * 100 if ma20 and not np.isnan(ma20) else np.nan,
        "이격도60": last / ma60 * 100 if ma60 and not np.isnan(ma60) else np.nan,
        "이격도120": last / ma120 * 100 if ma120 and not np.isnan(ma120) else np.nan,
        "20일선돌파": crossed(20), "60일선돌파": crossed(60), "120일선돌파": crossed(120),
        "RSI14": float(rsi(c).iloc[-1]) if n >= 15 else np.nan,
        "거래량배율": float(v.iloc[-1]) / vol20 if vol20 and vol20 > 0 else np.nan,
        "52주고가대비": last / hi52 * 100 if hi52 > 0 else np.nan,
        "52주신고가": int(n >= 120 and float(h.iloc[-1]) >= hi52 * 0.999),
        "수익률1M": back(20), "수익률3M": back(60), "수익률6M": back(120), "수익률12M": back(245),
        "변동성60일": float(ret.iloc[-60:].std() * np.sqrt(252) * 100) if n >= 61 else np.nan,
        "거래대금20일(억)": float(g["거래대금"].iloc[-20:].mean()) / EOK,
        "거래대금(억)": float(g["거래대금"].iloc[-1]) / EOK,
        "상장일수": n,
        "최근종가": "|".join(f"{x:.0f}" for x in c.iloc[-60:]),
    }


# ---------------------------------------------------------------- 전략 성과 기록 ----
REC_FILE = HERE / "추천기록.csv"
TOP_N = 20                 # 전략마다 기록할 종목 수(종합 점수 상위)
HORIZONS = (5, 20, 60, 120)  # 성과를 보는 보유 기간(영업일)
NOW_WINDOW = 20            # '최근 추천 현재 수익률'에 넣을 최근 기록일 수
WEIGHT_GROUPS = {          # 검색기 화면의 점수 계산과 같은 규칙
    "value": [("PER", True), ("PBR", True), ("배당수익률", False)],
    "quality": [("ROE", False)],
    "mom": [("수익률6M", False), ("수익률3M", False), ("52주고가대비", False)],
    "flow": [("수급강도20일", False)],
    "growth": [("이익성장률", False)],
}


def load_presets():
    """검색기 화면(TEMPLATE)에 들어 있는 전략 정의를 그대로 읽는다(한 곳에서만 관리)."""
    import re
    m = re.search(r"/\*PRESETS\*/(.*?)/\*PRESETS\*/", TEMPLATE, re.S)
    return json.loads(m.group(1))


def pct_rank(s, asc):
    """화면과 같은 백분위 점수: 가장 좋은 값 1, 가장 나쁜 값 0, 빈칸 0."""
    ok = s.notna()
    n = int(ok.sum())
    out = pd.Series(0.0, index=s.index)
    if n == 0:
        return out
    r = s[ok].rank(method="first", ascending=asc)
    out[ok] = (n - r) / (n - 1) if n > 1 else 1.0
    return out


def pick(df, preset):
    """전략 하나를 화면과 같은 방식(우선주·스팩 제외, 전 시장)으로 적용해 점수순 상위 종목을 돌려준다."""
    d = df[(df["우선주"] != 1) & (df["스팩"] != 1)]
    for c in preset["c"]:
        k = c[0]
        if k not in d.columns:
            continue
        v = d[k]
        if len(c) == 2:  # 예/아니오 조건
            d = d[v == c[1]]
        else:
            lo, hi = c[1], c[2]
            if lo is None and hi is None:
                continue
            m = v.notna()
            if lo is not None:
                m &= v >= lo
            if hi is not None:
                m &= v <= hi
            d = d[m]
    if d.empty:
        return d.assign(점수=[])
    w = preset["w"]
    tw = sum(w.get(g, 0) for g in WEIGHT_GROUPS) or 1
    score = pd.Series(0.0, index=d.index)
    for g, items in WEIGHT_GROUPS.items():
        if w.get(g, 0):
            score += w[g] * sum(pct_rank(d[k], asc) for k, asc in items) / len(items)
    raw = score / tw * 100  # 순서는 반올림 전 점수로(화면과 같게: 반올림하면 생기는 동점 때문에 순서가 달라지지 않게)
    d = d.assign(점수=raw.round(1), _raw=raw)
    return d.sort_values("_raw", ascending=False, kind="stable").head(TOP_N).drop(columns="_raw")


def load_kospi(dates):
    """코스피 지수 시가·종가(날짜 목록에 맞춤). 실패하면 None."""
    try:
        k = stock.get_index_ohlcv_by_date(dates[0], dates[-1], "1001", name_display=False)
        pause()
        k.index = pd.to_datetime(k.index).strftime("%Y%m%d")
        k = k.reindex(dates)[["시가", "종가"]].astype(float)
        k["시가"] = k["시가"].where(k["시가"] > 0, k["종가"].shift(1))  # 시가가 빈 날은 전일 종가
        return k
    except Exception as e:
        print(f"  [경고] 코스피 지수 조회 실패(다음 실행 때 다시 채웁니다): {e}")
        return None


MKT_INDEX = {"KOSPI": "1001", "KOSDAQ": "2001"}


def etf_board(day):
    """전 ETF의 오늘 시가·고가·저가·종가·거래대금과 전 영업일 대비 등락률. 요청은 오늘 1번(+전 영업일은 하루 한 번)."""
    def ohlcv(d):
        x = stock.get_etf_ohlcv_by_ticker(d)
        pause()
        return x[x["종가"].astype(float) > 0] if x is not None and len(x) else None
    cur = ohlcv(day)
    if cur is None:
        return None
    d0, prev = dt.datetime.strptime(day, "%Y%m%d").date(), None
    for k in range(1, 8):  # 전 영업일 종가(캐시)
        d = ymd(d0 - dt.timedelta(days=k))
        f = CACHE / f"etf_{d}.pkl"
        if f.exists():
            prev = pd.read_pickle(f)
        else:
            x = ohlcv(d)
            if x is not None:
                prev = x[["종가"]]
                prev.to_pickle(f)
        if prev is not None and len(prev):
            break
        prev = None
    names = {}
    for t in cur.index:
        try:
            names[t] = stock.get_etf_ticker_name(t)
        except Exception:
            names[t] = t
    pc = prev["종가"].astype(float).reindex(cur.index) if prev is not None else pd.Series(np.nan, index=cur.index)
    c = cur["종가"].astype(float)
    r1 = lambda v: None if pd.isna(v) else round(float(v), 2)
    return {"codes": [str(t) for t in cur.index], "n": [str(names[t]) for t in cur.index],
            "c": [r1(v) for v in c], "o": [r1(v) for v in cur["시가"].astype(float)], "h": [r1(v) for v in cur["고가"].astype(float)],
            "l": [r1(v) for v in cur["저가"].astype(float)], "r": [r1(v) for v in (c / pc - 1) * 100],
            "a": [r1(v) for v in cur["거래대금"].astype(float) / EOK] if "거래대금" in cur else None}


def market_panel(day, df, newlow):
    """'시장' 탭: 코스피·코스닥 지수 일봉, 시장 전체 투자자별 순매수, 업종 지수 등락률, 오늘의 시장 체력."""
    import re
    out = {"idx": {}, "inv": {}, "sec": {}, "brt": {"d": day}}
    d0 = dt.datetime.strptime(day, "%Y%m%d").date()
    for m, code in MKT_INDEX.items():
        try:  # 1년 차트 + 120일선 계산 여유
            k = stock.get_index_ohlcv_by_date(ymd(d0 - dt.timedelta(days=560)), day, code, name_display=False)
            pause()
            k.index = pd.to_datetime(k.index).strftime("%Y%m%d")
            k = k[k["종가"].astype(float) > 0]
            r = lambda c: [round(float(x), 2) for x in k[c].astype(float)] if c in k else None
            out["idx"][m] = {"d": list(k.index), "o": r("시가"), "h": r("고가"), "l": r("저가"), "c": r("종가"),
                             "a": [round(float(x) / EOK) for x in k["거래대금"].astype(float)] if "거래대금" in k else None}
        except Exception as e:
            print(f"  [참고] {m} 지수 일봉을 받지 못했습니다: {e}")
        try:
            x = stock.get_market_trading_value_by_date(ymd(d0 - dt.timedelta(days=400)), day, m)
            pause()
            x.index = pd.to_datetime(x.index).strftime("%Y%m%d")
            col = lambda *names: next((x[n] for n in names if n in x), None)
            fo, ins, ind = col("외국인합계", "외국인"), col("기관합계", "기관"), col("개인")
            if fo is not None and ins is not None:
                out["inv"][m] = {"d": list(x.index), "fo": [round(float(v) / EOK, 1) for v in fo],
                                 "ins": [round(float(v) / EOK, 1) for v in ins],
                                 "ind": [round(float(v) / EOK, 1) for v in ind] if ind is not None else None}
        except Exception as e:
            print(f"  [참고] {m} 투자자별 순매수를 받지 못했습니다: {e}")
        # 오늘의 시장 체력(우선주·스팩 제외)
        try:
            g = df[(df["시장"] == m) & (df["우선주"] == 0) & (df["스팩"] == 0)]
            e20 = g["이격도20"].dropna()
            out["brt"][m] = {"up": int((g["등락률"] > 0).sum()), "dn": int((g["등락률"] < 0).sum()),
                             "nh": int((g["52주신고가"] == 1).sum()), "nl": int(sum(bool(newlow.get(c)) for c in g["종목코드"])),
                             "a20": round(float((e20 > 100).mean() * 100), 1) if len(e20) else None}
        except Exception as e:
            print(f"  [참고] {m} 시장 체력 계산 실패: {e}")
    # ETF 시세(관심종목 탭용): 오늘 + 전 영업일(등락률 계산, 하루 캐시)
    try:
        out["etf"] = etf_board(day)
    except Exception as e:
        print(f"  [참고] ETF 시세를 받지 못했습니다: {e}")
    # 업종 지수 등락률(1주·1개월·3개월): 한 시간에 한 번만 새로 받는다
    f = CACHE / "sector.json"
    try:
        c = json.loads(f.read_text(encoding="utf-8"))
        if c.get("day") == day and time.time() - c.get("at", 0) < 3600:
            out["sec"] = c["sec"]
            return out
    except Exception:
        pass
    skip = re.compile(r"코스피|코스닥|KRX|KOSPI|KOSDAQ|대형|중형|소형|우량|벤처|프리미어|글로벌|중견|기술성장|\d")
    for m in MKT_INDEX:
        try:
            per = {}
            for key, days in (("w1", 7), ("m1", 30), ("m3", 91)):
                x = stock.get_index_price_change(ymd(d0 - dt.timedelta(days=days)), day, m)
                pause()
                col = next((c for c in x.columns if "등락률" in str(c)), None)
                if col is not None:
                    per[key] = x[col].astype(float)
            if per:
                t = pd.DataFrame(per)
                keep = [n for n in t.index if not skip.search(str(n))]
                t = t.loc[keep] if len(keep) >= 5 else t
                out["sec"][m] = [[str(n)] + [None if pd.isna(v) else round(float(v), 2) for v in t.loc[n, ["w1", "m1", "m3"]]]
                                 for n in t.index if set(["w1", "m1", "m3"]) <= set(t.columns)]
        except Exception as e:
            print(f"  [참고] {m} 업종 지수 등락률을 받지 못했습니다: {e}")
    try:
        f.write_text(json.dumps({"day": day, "at": time.time(), "sec": out["sec"]}, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass
    return out


def breadth_history(P, C, infos, months, span):
    """일별 시장 체력(상승·하락 종목 수, 52주 신고가·신저가 종목 수, 20일선 위 비율), 코스피·코스닥 따로. 우선주·스팩 제외."""
    mk, nm = {}, {}
    for mth in months:
        mk.update(infos[mth]["시장"].to_dict())
        nm.update(infos[mth]["종목명"].astype(str).to_dict())
    n = C.notna().cumsum()
    L = P["_L"]
    nl = (L <= L.rolling(250, min_periods=1).min() * 1.001) & (n >= 120)
    a20 = C > C.rolling(20).mean()
    has20 = C.rolling(20).mean().notna()
    out = {"d": list(span)}
    for m in MKT_INDEX:
        cols = [c for c in C.columns if mk.get(c) == m and c[-1] == "0" and "스팩" not in nm.get(c, "")]
        if not cols:
            continue
        ch = P["등락률"].reindex(index=span, columns=cols).where(C.reindex(index=span, columns=cols).notna())
        h20 = has20.reindex(index=span, columns=cols)
        out[m] = {"up": [int(x) for x in (ch > 0).sum(axis=1)], "dn": [int(x) for x in (ch < 0).sum(axis=1)],
                  "nh": [int(x) for x in (P["52주신고가"].reindex(index=span, columns=cols) == 1).sum(axis=1)],
                  "nl": [int(x) for x in nl.reindex(index=span, columns=cols).sum(axis=1)],
                  "a20": [round(float(a) / float(b) * 100, 1) if b else None
                          for a, b in zip((a20.reindex(index=span, columns=cols) & h20).sum(axis=1), h20.sum(axis=1))]}
    return out


def kospi_quote(day, now, status):
    """헤더에 보여 줄 코스피 지수와 전일 대비 등락률. 실패하면 None."""
    try:
        start = ymd(dt.datetime.strptime(day, "%Y%m%d").date() - dt.timedelta(days=14))
        k = stock.get_index_ohlcv_by_date(start, day, "1001", name_display=False)
        pause()
        c = k["종가"].astype(float)
        c = c[c > 0]
        if len(c) < 2:
            return None
        when = f"{now:%m.%d %H:%M}" if status == "장중" else f"{day[4:6]}.{day[6:]} 종가"
        return {"v": round(float(c.iloc[-1]), 2), "c": round(float(c.iloc[-1] / c.iloc[-2] * 100 - 100), 2), "when": when}
    except Exception as e:
        print(f"  [참고] 코스피 지수를 받지 못했습니다: {e}")
        return None


NIGHT_CACHE = CACHE / "night_last.json"


def night_futures(now, tdays=()):
    """하루 한 번(아침 6시 이후 처음)만 KRX에 묻고, 그날 나머지 수집은 저장해 둔 값을 쓴다."""
    try:
        c = json.loads(NIGHT_CACHE.read_text(encoding="utf-8"))
        got = dt.datetime.strptime(c["at"], "%Y%m%d%H%M")
        prev = now.date() - dt.timedelta(days=1)
        while prev.weekday() >= 5:
            prev -= dt.timedelta(days=1)
        latest = c.get("res") and c["res"].get("night") == f"{prev:%m.%d}" and now.hour >= 6
        recent = (now - got).total_seconds() < 3600
        if c.get("res") and (latest or recent):  # 지난밤 값을 이미 받았거나, 1시간 안에 물어봤으면 KRX에 다시 묻지 않는다
            res = dict(c["res"])
            res["when"] = res["when"].split(" · ")[0] + f" · {got:%m.%d %H:%M} 수집"
            return res
    except Exception:
        pass
    res = _night_futures(now, tdays)
    if res:
        try:
            CACHE.mkdir(exist_ok=True)
            NIGHT_CACHE.write_text(json.dumps({"at": f"{now:%Y%m%d%H%M}", "res": res}, ensure_ascii=False), encoding="utf-8")
        except OSError:
            pass
    return res


def _night_futures(now, tdays=()):
    """코스피200 선물 야간 시세(가장 거래가 많은 월물).
    KRX 정보데이터시스템 [15001] 파생상품 전종목 시세 화면의 '집계기준: 야간'(aggBasTpCd=2)을 읽는다.
    상품코드는 이 화면 기준 'KR___FUK2I'(pykrx의 'KRDRVFUK2I'로는 야간이 나오지 않는다).
    야간 행의 날짜는 '다음 거래일'이다. 예: 금요일 18:00~토요일 06:00 거래는 월요일 날짜로 나오고,
    등락은 금요일 주간 종가 대비다. 그래서 내일 날짜부터 거꾸로 찾는다.
    pykrx가 공식으로 지원하는 기능이 아니라서 실패하면 None을 돌려준다(화면에는 KRX 링크가 대신 나온다)."""
    try:
        from pykrx.website.krx.future.core import 전종목시세
    except Exception as e:
        print(f"  [참고] 야간선물 기능을 불러오지 못했습니다: {e}")
        return None

    def num(x):
        try:
            return float(str(x).replace(",", ""))
        except ValueError:
            return None

    tried = []
    for off in (1, 0, -1, -2, -3, -4, -5):
        d = now.date() + dt.timedelta(days=off)  # 금요일 밤 거래는 토요일 날짜일 수 있어 주말도 찾는다
        try:
            out = 전종목시세().read(trdDd=ymd(d), trdDdBox1=ymd(d), prodId="KR___FUK2I", rghtTpCd="T",
                                 isuOpt="ALL", aggBasTpCd="2").get("output", [])
            pause()
        except Exception as e:
            tried.append(f"{ymd(d)} 오류 {e}")
            continue
        rows = [r for r in out if " F " in f" {r.get('ISU_NM', '')} " and "SP" not in str(r.get("ISU_NM", ""))
                and (num(r.get("ACC_TRDVOL")) or 0) > 0 and num(r.get("TDD_CLSPRC"))]
        tried.append(f"{ymd(d)} {len(out)}행/{len(rows)}거래")
        if not rows:
            continue
        r = max(rows, key=lambda r: num(r.get("ACC_TRDVOL")) or 0)
        v, diff = num(r["TDD_CLSPRC"]), num(r.get("CMPPREVDD_PRC")) or 0.0
        if str(r.get("FLUC_TP_CD")) == "2" and diff > 0:
            diff = -diff  # 하락인데 부호 없이 오는 경우
        base = v - diff
        # 이 야간장이 시작된 날 = 행 날짜 이전의 마지막 거래일
        known = set(tdays) | ({ymd(now.date())} if now.weekday() < 5 else set())  # 오늘 시세는 캐시에 없으므로 더한다
        before = sorted(x for x in known if x < ymd(d))
        start = before[-1] if before else ymd(d - dt.timedelta(days=3 if d.weekday() == 0 else 1))
        live = (start == ymd(now.date()) and now.hour >= 18) or (now.hour < 6 and ymd(d) >= ymd(now.date()))
        return {"v": round(v, 2), "c": round(diff / base * 100, 2) if base else None,
                "nm": str(r.get("ISU_NM", "")).strip(), "night": f"{start[4:6]}.{start[6:]}",
                "when": f"{start[4:6]}.{start[6:]} 18:00~ 야간장" + (" 거래 중 값" if live else " 마감 값")
                        + f" · {now:%m.%d %H:%M} 수집"}
    print("  [참고] 야간선물 시세를 찾지 못했습니다: " + "; ".join(tried))
    return None

def fill_returns(rec, close_df, open_df, kospi, now_dates=()):
    """rec의 빈 수익률·코스피 칸을 채운다. close_df/open_df: 날짜×종목 보정 주가.
    kospi: close_df와 같은 날짜의 코스피 시가·종가(없으면 None).
    now_dates: '최근 추천 현재' 수익률을 계산할 기록일들."""
    dates = list(close_df.index)
    pos = {d: i for i, d in enumerate(dates)}
    last_i = len(dates) - 1
    kv = kospi.to_numpy() if kospi is not None else None

    def market(i_entry, i_exit):
        if kv is None:
            return np.nan
        o, c = kv[i_entry, 0], kv[i_exit, 1]
        return float((c / o - 1) * 100) if o > 0 and c == c else np.nan

    cvals, ovals = close_df.to_numpy(), open_df.to_numpy()
    col = {t: j for j, t in enumerate(close_df.columns)}

    def ret(code, i_entry, i_exit):
        j = col.get(code)
        if j is None:
            return np.nan
        o, c = ovals[i_entry, j], cvals[i_exit, j]
        return float((c / o - 1) * 100) if o > 0 and c == c else np.nan

    now_set = set(now_dates)
    rec["_now"], rec["_now_m"] = np.nan, np.nan
    need = rec[[f"{k}{h}일" for h in HORIZONS for k in ("수익률", "코스피")]].isna().any(axis=1) | rec["기준일"].isin(now_set)
    for idx in rec.index[need]:
        i = pos.get(rec.at[idx, "기준일"])
        if i is None or i + 1 > last_i:
            continue
        code = rec.at[idx, "종목코드"]
        for h in HORIZONS:
            if i + h > last_i:
                continue
            if pd.isna(rec.at[idx, f"수익률{h}일"]):
                v = ret(code, i + 1, i + h)
                rec.at[idx, f"수익률{h}일"] = round(v, 2) if v == v else np.nan
            if pd.isna(rec.at[idx, f"코스피{h}일"]):
                m = market(i + 1, i + h)
                rec.at[idx, f"코스피{h}일"] = round(m, 2) if m == m else np.nan
        if rec.at[idx, "기준일"] in now_set:
            rec.at[idx, "_now"], rec.at[idx, "_now_m"] = ret(code, i + 1, last_i), market(i + 1, last_i)
    return rec


def picks_for(df, day, presets, how):
    rows = []
    for p in presets:
        for rank, (_, r) in enumerate(pick(df, p).iterrows(), 1):
            rows.append({"기준일": day, "방식": how, "전략ID": p["id"], "전략": p["n"], "순위": rank,
                         "종목코드": r["종목코드"], "종목명": r["종목명"], "점수": r["점수"]})
    return rows


def load_records():
    if not REC_FILE.exists():
        return pd.DataFrame()
    rec = pd.read_csv(REC_FILE, dtype={"기준일": str, "종목코드": str}, encoding="utf-8-sig")
    if "방식" not in rec:
        rec["방식"] = "실제 기록"
    # 예전 버전의 '시장(전종목 평균)' 비교값은 버리고 코스피 기준으로 다시 계산한다
    return rec.drop(columns=[c for c in rec.columns if c.startswith("시장")])


def save_records(rec):
    out_cols = ["기준일", "방식", "전략ID", "전략", "순위", "종목코드", "종목명", "점수"] + \
               [c for h in HORIZONS for c in (f"수익률{h}일", f"코스피{h}일")]
    rec.sort_values(["기준일", "전략ID", "순위"])[out_cols].to_csv(REC_FILE, index=False, encoding="utf-8-sig")


def ensure_return_cols(rec):
    for h in HORIZONS:
        for c in (f"수익률{h}일", f"코스피{h}일"):
            if c not in rec:
                rec[c] = np.nan
    return rec


def update_performance(df, close_df, open_df, day):
    """오늘 전략별 추천을 기록하고, 지난 추천의 수익률을 채운 뒤 화면용 요약을 돌려준다.
    수익률 = (기록일 다음 영업일 시가에 사서) N영업일째 종가에 판 것으로 계산.
    비교 = 같은 기간(다음 영업일 시가 → N영업일째 종가) 코스피 지수 상승률."""
    presets = load_presets()
    new = pd.DataFrame(picks_for(df, day, presets, "실제 기록"))
    rec = load_records()
    if len(rec):
        rec = rec[rec["기준일"] != day]  # 같은 날 다시 실행하면 마지막 실행으로 바꾼다(장중 → 저녁)
        rec = pd.concat([rec, new], ignore_index=True)
    else:
        rec = new
    if not len(rec):  # 처음 설치했는데 오늘 어느 전략도 통과한 종목이 없음(다음 수집 때 다시)
        print("  전략 성과 기록: 오늘 조건을 통과한 종목이 없어 이번에는 건너뜁니다.")
        return None
    rec = ensure_return_cols(rec.reset_index(drop=True))
    rec_dates = sorted(rec["기준일"].unique())
    kospi = load_kospi(list(close_df.index))
    rec = fill_returns(rec, close_df, open_df, kospi, now_dates=rec_dates[-NOW_WINDOW:])
    save_records(rec)

    def num(x):
        return None if x is None or pd.isna(x) else round(float(x), 2)

    summary = []
    for p in presets:
        g = rec[rec["전략ID"] == p["id"]]
        item = {"id": p["id"], "n": p["n"], "days": int(g["기준일"].nunique()), "picks": int(len(g))}
        recent = g.dropna(subset=["_now"])
        item["now"], item["now_x"], item["now_n"] = num(recent["_now"].mean()), num((recent["_now"] - recent["_now_m"]).mean()), int(len(recent))
        for h in HORIZONS:
            v = g.dropna(subset=[f"수익률{h}일"])
            item[f"r{h}"] = num(v[f"수익률{h}일"].mean())
            item[f"x{h}"] = num((v[f"수익률{h}일"] - v[f"코스피{h}일"]).mean())
            item[f"w{h}"] = num((v[f"수익률{h}일"] > 0).mean() * 100) if len(v) else None
            item[f"n{h}"] = int(len(v))
        summary.append(item)
    bf = rec[rec["방식"] == "과거 재계산"]["기준일"]
    print(f"  전략 성과 기록: {REC_FILE.name} (기록일 {rec['기준일'].nunique()}일)")
    return {"asof": day, "since": str(rec["기준일"].min()), "rows": summary,
            "backfill_until": str(bf.max()) if len(bf) else None}



# ---------------------------------------------------------------- 신뢰 가드레일 실제 기록 ----
# 화면의 '퀀트 검증실 > 신뢰 가드레일'과 같은 규칙으로 매일 전략별 신뢰 계수를 남기고,
# 20영업일이 지나면 실제 결과(전략 추천 종목 평균, 대형주 동일 비중)를 채워 가드레일이 실제로 도움이 됐는지 본다.
TRUST_FILE = HERE / "신뢰계수_기록.csv"
TRUST_EW = HERE / "krx_cache" / "trust_ew.json"   # 기록일별 대형주(시총 5조 이상) 종목 — 그날 기준으로 고정
GR_WARM, GR_WIN, GR_EPS, GR_COST, EW_CAP = 52, 26, 0.10, 0.3, 50000


def _opt_top(F, base, conds, w, n, k=20):
    """과거 표본 n번째 날짜에서 전략 상위 k종목(행 번호). 화면 perfFor·수집기 pick과 같은 규칙(k 기본 20 = OPT_TOP)."""
    m = base[:, n].copy()
    for c in conds:
        v = F[c[0]][:, n]
        if len(c) == 2:
            m &= v == c[1]
        else:
            m &= np.isfinite(v)
            if c[1] is not None:
                m &= v >= c[1]
            if c[2] is not None:
                m &= v <= c[2]
    idx = np.where(m)[0]
    if not len(idx):
        return idx
    tw = sum(w.get(g, 0) for g in OPT_GROUPS) or 1
    sc = np.zeros(len(idx))
    for g, items in OPT_GROUPS.items():
        if w.get(g, 0):
            sc += w[g] * sum(_opt_rank(F[kk][idx, n], asc) for kk, asc in items) / len(items)
    return idx[np.argsort(-sc / tw, kind="stable")[:k]]


def _strat_ser(F, base, conds, w):
    """과거 표본 날짜별 전략 상위 20종목의 20일 평균 수익(화면 과거 성과와 같은 규칙, 비용 0.3% 차감)."""
    N = base.shape[1]
    out = np.full(N, np.nan)
    for n in range(N):
        top = _opt_top(F, base, conds, w, n)
        if not len(top):
            continue
        r = F["_r20"][top, n]
        r = r[np.isfinite(r)]
        if len(r):
            out[n] = r.mean() - GR_COST
    return out


def _ew_ser(F, base):
    N = base.shape[1]
    out = np.full(N, np.nan)
    for n in range(N):
        m = base[:, n] & (F["시가총액(억)"][:, n] >= EW_CAP) & np.isfinite(F["_r20"][:, n])
        if m.sum() >= 5:
            out[n] = F["_r20"][m, n].mean() - GR_COST
    return out


def _trust_now(ex):
    """끝난 최근 26개 시점에서 손실 예산(앞 52개 시점 초과 수익 하위 10%)을 넘긴 비율로 신뢰 계수(0~1)."""
    N = len(ex)
    idx = [n for n in range(N) if np.isfinite(ex[n])]
    if len(idx) < GR_WARM + 20:
        return None
    warm = sorted(ex[n] for n in idx[:GR_WARM])
    c = warm[int(len(warm) * GR_EPS)]
    n = N + 1
    done = [ex[k] for k in idx if n - 2 - GR_WIN * 1.2 <= k <= n - 2][-GR_WIN:]
    if len(done) < 10:
        return 1.0, c, 0.0
    b = sum(v < c for v in done) / len(done)
    lam = 1.0 if b <= GR_EPS else max(0.0, 1 - (b - GR_EPS) / 0.2)
    return lam, c, b


def update_trust(hist, df, close_df, open_df, day):
    """오늘 전략별 신뢰 계수를 기록하고, 지난 기록의 20일 실제 결과를 채운 뒤 화면용 요약을 돌려준다."""
    if not hist:
        return None
    F, base, _ = _opt_decode(hist)
    ew = _ew_ser(F, base)
    rows = []
    for p in load_presets():
        st = _strat_ser(F, base, [tuple(c) for c in p["c"]], p["w"])
        t = _trust_now(st - ew)
        if t:
            rows.append({"기준일": day, "전략ID": p["id"], "전략": p["n"], "신뢰계수": round(t[0], 3),
                         "손실예산": round(float(t[1]), 3), "최근위반비율": round(float(t[2]), 3)})
    if not rows and not TRUST_FILE.exists():
        return None  # 과거 자료가 아직 짧아 신뢰 계수를 낼 전략이 없음
    log = pd.read_csv(TRUST_FILE, dtype={"기준일": str}, encoding="utf-8-sig") if TRUST_FILE.exists() else pd.DataFrame()
    if len(log):
        log = log[log["기준일"] != day]
    log = pd.concat([log, pd.DataFrame(rows)], ignore_index=True)
    for c in ("전략20일", "대형주20일"):
        if c not in log:
            log[c] = np.nan
    # 오늘의 대형주 목록은 오늘 기준으로 고정해 둔다(나중에 시총이 바뀌어도 그날 기준으로 계산)
    try:
        ewm = json.loads(TRUST_EW.read_text(encoding="utf-8")) if TRUST_EW.exists() else {}
    except Exception:
        ewm = {}
    ewm[day] = df.loc[(df["시가총액(억)"] >= EW_CAP) & (df["우선주"] != 1) & (df["스팩"] != 1), "종목코드"].astype(str).tolist()
    ewm = {k: v for k, v in ewm.items() if k in set(log["기준일"])}
    TRUST_EW.write_text(json.dumps(ewm), encoding="utf-8")
    # 20일이 지난 기록의 실제 결과 채우기
    rec = load_records()
    need = log[log["전략20일"].isna() | log["대형주20일"].isna()]["기준일"].unique()
    dates = list(close_df.index)
    pos = {d: i for i, d in enumerate(dates)}
    for d in need:
        i = pos.get(d)
        if i is None or i + 20 > len(dates) - 1:
            continue
        o, c = open_df.iloc[i + 1], close_df.iloc[i + 20]
        r = lambda codes: [(c[k] / o[k] - 1) * 100 for k in codes if k in o.index and k in c.index and o[k] > 0 and c[k] == c[k]]
        e = r(ewm.get(d, []))
        if len(e) >= 5:
            log.loc[log["기준일"] == d, "대형주20일"] = round(float(np.mean(e)), 3)
        if len(rec):
            g = rec[(rec["기준일"] == d) & (rec["방식"] == "실제 기록")]
            for sid, gg in g.groupby("전략ID"):
                v = r(gg["종목코드"].astype(str).tolist())
                if v:
                    log.loc[(log["기준일"] == d) & (log["전략ID"] == sid), "전략20일"] = round(float(np.mean(v)), 3)
    log.sort_values(["기준일", "전략ID"]).to_csv(TRUST_FILE, index=False, encoding="utf-8-sig")
    # 요약: 결과가 나온 기록만으로 '그대로' vs '가드레일' 비교
    out = []
    for sid, g in log.groupby("전략ID", sort=False):
        g = g.sort_values("기준일")
        now = g.iloc[-1]
        done = g.dropna(subset=["전략20일", "대형주20일"])
        item = {"id": sid, "n": str(now["전략"]), "lam": float(now["신뢰계수"]), "since": str(g["기준일"].min()), "closed": int(len(done))}
        if len(done):
            ex = (done["전략20일"] - done["대형주20일"]).to_numpy()
            lam = done["신뢰계수"].to_numpy()
            dl = np.abs(np.diff(np.r_[lam[:1], lam]))
            gd = lam * ex - dl * GR_COST
            c = done["손실예산"].to_numpy()
            item.update({"raw": round(float(ex.mean()), 2), "grd": round(float(gd.mean()), 2),
                         "br": round(float((ex < c).mean() * 100), 1), "bg": round(float((gd < c).mean() * 100), 1),
                         "worst": round(float(ex.min()), 2), "gworst": round(float(gd.min()), 2),
                         "months": round(len(done["기준일"].unique()) / 20, 1)})
        out.append(item)
    print(f"  신뢰 계수 기록: {TRUST_FILE.name} (기록일 {log['기준일'].nunique()}일, 결과 나온 날 {log.dropna(subset=['전략20일'])['기준일'].nunique()}일)")
    return {"since": str(log["기준일"].min()), "rows": out}


# ---------------------------------------------------------------- 월간 추천 실제 기록 ----
# 가치 계열 세 전략(가치+모멘텀·저평가 우량주·고배당)이 함께 고른 순서로 상위 종목을 같은 금액씩 담고 한 달에 한 번 바꾸는 규칙.
# 매달 첫 '확정' 수집(보통 그달 첫 거래일 장 마감 자료) 때 목록을 고정해 남기고(그 뒤로 바꾸지 않음), 다음 거래일 시가에 산 것으로
# 다음 교체의 다음 거래일 시가까지(진행 중이면 최근 종가까지) 결과를 채운다. 비교: 그날 시총 5조 이상 보통주를 같은 금액씩.
ONE_FILE = HERE / "한장_기록.json"
ONE_IDS = ("qvm", "value", "div")
ONE_KEEP = 40           # 순위를 40개까지 남겨 화면에서 10·20·30개(금융주 상한 적용 뒤)를 고를 수 있게
ONE_NS = (10, 20, 30)
ONE_RULE = 2            # 규칙 번호(2: 금융주 상한). 아직 사지 않은 이번 달 목록은 규칙이 바뀌면 새 규칙으로 다시 고른다
ONE_FINCAP = {10: 3, 20: 5, 30: 8}   # 목록 크기별 금융주(은행·증권·보험 등) 최대 종목 수: 가치 전략은 금융주에 몰리기 쉬워 분산을 위해 둔다
ONE_FIN_KW = ("금융", "증권", "보험", "화재", "생명", "은행", "뱅크", "카드", "캐피탈", "손해", "해상", "저축", "신탁", "인베스트", "투자")
ONE_FIN_NAMES = {"신한지주", "코리안리", "카카오페이"}   # 이름만으로는 알 수 없는 금융주


def one_is_fin(name):
    """금융주인지(화면 isFin과 같은 규칙: 이름 기준이라 드물게 틀릴 수 있다)."""
    n = str(name)
    return n in ONE_FIN_NAMES or ("생명과학" not in n and any(k in n for k in ONE_FIN_KW))


def one_select(top, n):
    """함께 고른 순 목록(top: [코드, 이름, 고른 전략 수])에서 금융주 상한을 적용해 n개를 고른다(화면 oneSelect와 같은 규칙)."""
    cap, out, nf = ONE_FINCAP.get(n, max(1, n // 4)), [], 0
    for t in top:
        if one_is_fin(t[1]):
            if nf >= cap:
                continue
            nf += 1
        out.append(t)
        if len(out) >= n:
            break
    return out


def one_rank(df, presets):
    """세 전략 상위 20종목을 모아 여러 전략이 함께 고른 순(같으면 평균 순위가 앞선 순). 화면·백테스트와 같은 규칙."""
    cnt, rk, nm = {}, {}, {}
    for pid in ONE_IDS:
        p = next((x for x in presets if x["id"] == pid), None)
        if not p:
            continue
        for i, (_, r) in enumerate(pick(df, p).iterrows(), 1):
            c = str(r["종목코드"])
            cnt[c] = cnt.get(c, 0) + 1
            rk[c] = rk.get(c, 0) + i
            nm[c] = str(r["종목명"])
    order = sorted(cnt, key=lambda c: (-cnt[c], rk[c] / cnt[c]))
    return [[c, nm[c], cnt[c]] for c in order[:ONE_KEEP]]


def _raw_day(d, memo={}):
    """날짜별 시세 캐시(수정주가 아님)를 읽기만 한다(받지 않음). 상장 폐지돼 오늘 목록에 없는 종목의 값을 찾을 때 쓴다."""
    if d not in memo:
        f = CACHE / f"ohlcv_{d}.pkl"
        try:
            x = pd.read_pickle(f) if f.exists() else None
            memo[d] = None if x is None or len(x) == 0 else x
        except Exception:
            memo[d] = None
    return memo[d]


def update_one(df, close_df, open_df, day, confirmed):
    """월간 추천: 이번 달 목록이 아직 없으면 오늘 자료(확정)로 고정해 남기고, 교체별 실제 결과를 채운다. 돌려주는 값: 화면용 요약."""
    try:
        st = json.loads(ONE_FILE.read_text(encoding="utf-8")) if ONE_FILE.exists() else {}
    except Exception:
        st = {}
    snaps = st.get("snaps") or []
    if confirmed and (not snaps or snaps[-1]["d"][:6] < day[:6]):
        top = one_rank(df, load_presets())
        if top:
            ew = df.loc[(df["시가총액(억)"] >= EW_CAP) & (df["우선주"] != 1) & (df["스팩"] != 1), "종목코드"].astype(str).tolist()
            prev_top = snaps[-1]["top"] if snaps else None
            snaps.append({"d": day, "v": ONE_RULE, "top": top, "ew": ew, **({} if snaps else {"start": 1})})
            print(f"  [월간 추천] {day[:4]}.{day[4:6]} 목록을 {day[4:6]}.{day[6:]} 장 마감 자료로 고정했습니다.")
            try:
                notify_one(day, top, prev_top)
            except Exception:
                pass
    elif confirmed and snaps and snaps[-1].get("v", 1) != ONE_RULE and "e" not in snaps[-1] and snaps[-1]["d"] <= day:
        top = one_rank(df, load_presets())  # 규칙이 바뀌었고 아직 산 날이 오지 않은 목록: 같은 달 자료로 새 규칙에 맞게 다시 고른다
        if top:
            snaps[-1].update({"d": day, "v": ONE_RULE, "top": top})
            print(f"  [월간 추천] 규칙이 바뀌어 이번 달 목록을 {day[4:6]}.{day[6:]} 자료로 다시 골랐습니다(아직 사기 전).")
            try:
                notify_one(day, top, snaps[-2]["top"] if len(snaps) > 1 else None)
            except Exception:
                pass
    dates = list(close_df.index)
    pos = {d: i for i, d in enumerate(dates)}
    last = len(dates) - 1
    col = {str(c): j for j, c in enumerate(close_df.columns)}
    Ov = open_df.reindex(columns=close_df.columns).to_numpy(dtype=float)
    Cv = close_df.ffill().to_numpy(dtype=float)

    def ret(code, ie, ix):
        """ie: 산 날(시가) 위치, ix: 판 날(시가) 위치 또는 None(진행 중: 최근 종가). 산 날 시가가 없으면(거래 정지) 사지 못한 것으로 뺀다."""
        j = col.get(code)
        if j is not None:
            o = Ov[ie, j]
            if not o > 0:
                return np.nan
            c = Cv[last, j] if ix is None else (Ov[ix, j] if Ov[ix, j] > 0 else Cv[ix, j])
            return (c / o - 1) * 100 if c > 0 else np.nan
        # 오늘 목록에 없는 종목(상장 폐지 등): 날짜별 캐시에서 산 날 시가와 그 뒤 마지막 가격을 찾는다
        x = _raw_day(dates[ie])
        if x is None or code not in x.index or not x.at[code, "시가"] > 0:
            return np.nan
        o, c = float(x.at[code, "시가"]), np.nan
        end = last if ix is None else ix
        if ix is not None:
            y = _raw_day(dates[ix])
            if y is not None and code in y.index and y.at[code, "시가"] > 0:
                c = float(y.at[code, "시가"])
        k = end
        while not c > 0 and k >= ie:
            y = _raw_day(dates[k])
            if y is not None and code in y.index and y.at[code, "종가"] > 0:
                c = float(y.at[code, "종가"])
            k -= 1
        return (c / o - 1) * 100 if c > 0 else np.nan

    kp = None
    if any(not s.get("done") for s in snaps):
        try:
            kp = load_kospi(dates)
        except Exception:
            kp = None

    def kret(ie, ix):
        if kp is None:
            return None
        o = kp["시가"].iloc[ie]
        c = kp["종가"].iloc[last] if ix is None else kp["시가"].iloc[ix]
        return round(float((c / o - 1) * 100), 3) if o > 0 and c > 0 else None

    rets_now = {}
    for k, s in enumerate(snaps):
        if s.get("done"):
            continue
        i0 = pos.get(s["d"])
        if i0 is None or i0 + 1 > last:
            continue  # 아직 산 날(다음 거래일)이 오지 않았거나, 너무 오래돼 가격이 없음
        ie, ix = i0 + 1, None
        nxt = snaps[k + 1] if k + 1 < len(snaps) else None
        if nxt and pos.get(nxt["d"]) is not None and pos[nxt["d"]] + 1 <= last:
            ix = pos[nxt["d"]] + 1
        prev = snaps[k - 1] if k else None
        codes = {t[0] for t in s["top"]} | set(s.get("ew", []))
        R = {c: ret(c, ie, ix) for c in codes}
        res = {}
        for n in ONE_NS:
            ok = [t[0] for t in one_select(s["top"], n) if np.isfinite(R.get(t[0], np.nan))]
            if not ok:
                continue
            pv = {t[0] for t in one_select(prev["top"], n)} if prev else None
            turn = 1.0 if pv is None else sum(c not in pv for c in ok) / len(ok)
            res[str(n)] = round(float(np.mean([R[c] for c in ok])) - GR_COST * turn, 3)
        ev = [R[c] for c in s.get("ew", []) if np.isfinite(R.get(c, np.nan))]
        s["e"], s["r"] = dates[ie], res
        s["er"] = round(float(np.mean(ev)) - GR_COST * (0.05 if prev else 1.0), 3) if len(ev) >= 5 else None
        kr = kret(ie, ix)
        if kr is not None:
            s["kr"] = kr
        if ix is not None:
            s["x"], s["done"] = dates[ix], 1
        elif k == len(snaps) - 1:  # 지금 들고 있는 목록: 종목별 산 뒤 수익(비용 전)
            rets_now = {t[0]: round(float(R[t[0]]), 2) for t in s["top"] if np.isfinite(R.get(t[0], np.nan))}
    st = {"v": 1, "snaps": snaps}
    tmp = ONE_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(st, ensure_ascii=False), encoding="utf-8")
    tmp.replace(ONE_FILE)
    if not snaps:
        return None
    cur = snaps[-1]
    r20 = (cur.get("r") or {}).get("20")
    print(f"  월간 추천 기록: {ONE_FILE.name} (교체 {len(snaps)}번, 이번 목록 {cur['d']}"
          + (f", 지금까지 20개 평균 {r20:+.2f}% · 대형주 {cur['er']:+.2f}%)" if r20 is not None and cur.get("er") is not None else ")"))
    keep = ("d", "e", "x", "r", "top", "start", "done", "kr", "v")
    return {"snaps": [{**{k: s[k] for k in keep if k in s}, "ew": s.get("er")} for s in snaps[-24:]], "rets": rets_now}



def one_backtest(hist):
    """월간 추천 규칙의 5년 기록(화면에 바로 보여 주려고 수집기가 미리 계산). 과거 표본(10영업일 간격) 2칸=20영업일마다 교체.
    수익: 교체 다음 날 시가 → 다음 교체 다음 날 시가(_q20, 밤사이 등락 포함; 없으면 _r20). 비교: 코스피(같은 방식 kq), 대형주 동일 비중.
    시작일 두 가지(짝·홀 칸)로 계산해 평균(낙폭·이긴 반기·뒤처짐은 더 나쁜 쪽). 그래프·연도별 표는 첫 시작일 기준."""
    if not hist:
        return None
    F, base, _ = _opt_decode(hist)
    N, dates, names = base.shape[1], hist["dates"], hist["names"]
    gap = "_q20" in F
    ret = F["_q20"] if gap else F["_r20"]
    kq = (hist.get("kq") or {}).get("20") if gap else hist["kospi"].get("20")
    if not kq:
        return None
    kq = np.array([np.nan if x is None else x for x in kq], dtype=float)
    cap, dy = F["시가총액(억)"], F["배당수익률"]
    ewm = base & (cap >= EW_CAP)
    fin = np.array([one_is_fin(n) for n in names])
    step = int(hist.get("step") or 10)
    jump = max(1, round(20 / step))
    presets = {p["id"]: p for p in load_presets()}
    picks = {}
    for pid in ONE_IDS:
        p = presets.get(pid)
        if not p:
            return None
        conds = [tuple(x) for x in p["c"]]
        picks[pid] = [_opt_top(F, base, conds, p["w"], n) for n in range(N)]

    def order(n):
        cnt, rk = {}, {}
        for pid in ONE_IDS:
            for i, m in enumerate(picks[pid][n]):
                m = int(m)
                cnt[m] = cnt.get(m, 0) + 1
                rk[m] = rk.get(m, 0) + i + 1
        return sorted(cnt, key=lambda m: (-cnt[m], rk[m] / cnt[m]))

    def run(K, s):
        capK, rows, prev = ONE_FINCAP.get(K, max(1, K // 4)), [], None
        for n in range(s, N, jump):
            em = ewm[:, n] & np.isfinite(ret[:, n])
            if em.sum() < 5 or not np.isfinite(kq[n]):
                break
            e = float(ret[em, n].mean())
            sel, nf = [], 0
            for m in order(n):
                if not np.isfinite(ret[m, n]):
                    continue
                if fin[m]:
                    if nf >= capK:
                        continue
                    nf += 1
                sel.append(m)
                if len(sel) >= K:
                    break
            r = float(ret[sel, n].mean()) if sel else e
            turn = 1.0 if prev is None else sum(m not in prev for m in sel) / max(1, len(sel))
            dyS = float(np.nanmean(dy[sel, n])) if sel else np.nan
            mk = base[:, n] & np.isfinite(dy[:, n]) & np.isfinite(cap[:, n])
            dyK = float(np.sum(dy[mk, n] * cap[mk, n]) / np.sum(cap[mk, n])) if mk.any() else np.nan
            rows.append({"n": n, "r": r - GR_COST * turn, "e": e - GR_COST * (0.05 if rows else 1.0), "k": float(kq[n]),
                         "turn": turn, "dy": dyS, "dyK": dyK})
            prev = set(sel)
        return rows

    def half(d):
        return d[:4] + ("상" if d[4:6] <= "06" else "하")

    def stats(rows):
        k = len(rows)
        if k < 12:
            return None
        yrs = k * 20 / 250
        a = np.array([x["r"] for x in rows]) / 100
        kk = np.array([x["k"] for x in rows]) / 100
        e = np.array([x["e"] for x in rows]) / 100
        ca, ck, ce = np.cumprod(1 + a), np.cumprod(1 + kk), np.cumprod(1 + e)
        ann = lambda cum: (cum[-1] ** (1 / yrs) - 1) * 100
        mdd = lambda cum: float((cum / np.maximum.accumulate(cum) - 1).min() * 100)
        rel = ca / ck
        rdd = rel / np.maximum.accumulate(rel) - 1
        i = int(np.argmin(rdd))
        j = int(np.argmax(rel[:i + 1]))
        longest = cur = 0
        for v in rdd:
            cur = cur + 1 if v < -1e-9 else 0
            longest = max(longest, cur)
        hy = {}
        for x, ra, rk_, re_ in zip(rows, a, kk, e):
            h = hy.setdefault(half(dates[x["n"]]), [1.0, 1.0, 1.0])
            h[0] *= 1 + ra
            h[1] *= 1 + rk_
            h[2] *= 1 + re_

        def tstat(x, y):
            d = x - y
            sd = d.std(ddof=1)
            return float(d.mean() / (sd / np.sqrt(k))) if sd > 0 else None
        return {"k": k, "ann": ann(ca), "annK": ann(ck), "annE": ann(ce),
                "exK": ((ca[-1] / ck[-1]) ** (1 / yrs) - 1) * 100, "exE": ((ca[-1] / ce[-1]) ** (1 / yrs) - 1) * 100,
                "tK": tstat(a, kk), "tE": tstat(a, e), "mdd": mdd(ca), "mddK": mdd(ck), "mddE": mdd(ce),
                "winK": sum(h[0] > h[1] for h in hy.values()), "winE": sum(h[0] > h[2] for h in hy.values()), "halves": len(hy),
                "turn": float(np.mean([x["turn"] for x in rows[1:]])) if k > 1 else 1.0,
                "dy": float(np.nanmean([x["dy"] for x in rows])), "dyK": float(np.nanmean([x["dyK"] for x in rows])),
                "lag": float(rdd[i] * 100), "lagFrom": dates[rows[j]["n"]], "lagTo": dates[rows[i]["n"]], "lagLen": int(longest)}

    def chart(rows):
        a = k_ = e = 1.0
        A, Kc, E, dts = [1.0], [1.0], [1.0], [dates[rows[0]["n"]]]
        for x in rows:
            a *= 1 + x["r"] / 100
            k_ *= 1 + x["k"] / 100
            e *= 1 + x["e"] / 100
            A.append(round(a, 4))
            Kc.append(round(k_, 4))
            E.append(round(e, 4))
            nx = x["n"] + jump
            dts.append(dates[nx] if nx < N else "")
        return {"d": dts, "a": A, "k": Kc, "e": E}

    def years(rows):
        Y = {}
        for x in rows:
            y = dates[x["n"]][:4]
            v = Y.setdefault(y, [1.0, 1.0, 1.0, 0])
            v[0] *= 1 + x["r"] / 100
            v[1] *= 1 + x["k"] / 100
            v[2] *= 1 + x["e"] / 100
            v[3] += 1
        return [[y, round((v[0] - 1) * 100, 2), round((v[1] - 1) * 100, 2), round((v[2] - 1) * 100, 2), v[3]] for y, v in sorted(Y.items())]

    f2 = lambda v: None if v is None or not np.isfinite(v) else round(float(v), 3)
    by = {}
    for K in ONE_NS:
        runs = [run(K, s) for s in range(jump)]
        ss = [stats(r) for r in runs]
        if not all(ss):
            continue
        avg = lambda key: f2(np.mean([s[key] for s in ss if s[key] is not None])) if any(s[key] is not None for s in ss) else None
        worst = lambda key, fn: f2(fn(s[key] for s in ss))
        imin = int(np.argmin([s["lag"] for s in ss]))
        by[str(K)] = {"k": ss[0]["k"], "halves": ss[0]["halves"],
                      "ann": avg("ann"), "annK": avg("annK"), "annE": avg("annE"), "exK": avg("exK"), "exE": avg("exE"),
                      "tK": avg("tK"), "tE": avg("tE"), "turn": avg("turn"), "dy": avg("dy"), "dyK": avg("dyK"),
                      "mdd": worst("mdd", min), "mddK": worst("mddK", min), "mddE": worst("mddE", min),
                      "winK": worst("winK", min), "winE": worst("winE", min),
                      "lag": f2(ss[imin]["lag"]), "lagFrom": ss[imin]["lagFrom"], "lagTo": ss[imin]["lagTo"], "lagLen": max(s["lagLen"] for s in ss),
                      "chart": chart(runs[0]), "years": years(runs[0])}
    if not by:
        return None
    return {"v": ONE_RULE, "gap": gap, "jump": jump, "from": dates[0], "to": dates[-1], "by": by}

# ---------------------------------------------------------------- 과거 재계산(백필) ----
HIST_DAYS = 1240           # 과거 성과를 계산할 기간(영업일, 약 5년: 2022년 하락장 포함)
RECENT_DAYS = 10           # 신규 편입·이탈·연속 일수 계산용 최근 영업일 수


def load_day_flows(day):
    """하루치 외국인·기관 순매수(억원), 종목코드 인덱스. 캐시 사용."""
    f = CACHE / f"flow_{day}.pkl"
    today = ymd(dt.date.today())
    if f.exists() and day != today:
        return pd.read_pickle(f)
    cols, failed = {}, False
    for inv, name in (("외국인", "외국인"), ("기관합계", "기관")):
        parts = []
        for mkt in ("KOSPI", "KOSDAQ"):
            try:
                x = stock.get_market_net_purchases_of_equities(day, day, mkt, inv)
                pause()
                if x is not None and len(x):
                    parts.append(x["순매수거래대금"])
            except Exception as e:
                failed = True
                print(f"  [경고] {day} {mkt} {inv} 순매수 조회 실패: {e}")
        s = pd.concat(parts) if parts else pd.Series(dtype=float)
        s.index = s.index.astype(str)
        cols[name] = (s / EOK).groupby(level=0).sum()
    out = pd.DataFrame(cols)
    if day != today and not failed:  # 실패한 날은 저장하지 않고 다음에 다시 받는다
        out.to_pickle(f)
    return out


def load_month_info(day):
    """월초 하루의 종목 목록·이름·시장, EPS·BPS·DPS, 상장주식수. 캐시 사용."""
    f = CACHE / f"month_{day}.pkl"
    if f.exists():
        return pd.read_pickle(f)
    names = ticker_names(day).set_index("종목코드")
    fund = stock.get_market_fundamental(day, market="ALL"); pause()
    fund.index = fund.index.astype(str)
    cap = stock.get_market_cap(day, market="ALL"); pause()
    cap.index = cap.index.astype(str)
    info = names.copy()
    for c in ("EPS", "BPS", "DPS"):
        info[c] = fund[c].reindex(info.index).astype(float) if c in fund else np.nan
    info["주식수"] = cap["상장주식수"].reindex(info.index).astype(float)
    info.to_pickle(f)
    return info


def build_panels(hist, flows, month_of, infos):
    """날짜×종목 행렬로 검색기의 모든 지표를 한 번에 계산한다."""
    adj = {t: adjust_prices(g).set_index("날짜") for t, g in hist.groupby("종목코드")}
    C = pd.DataFrame({t: g["종가"] for t, g in adj.items()}).sort_index()
    O = pd.DataFrame({t: g["시가"] for t, g in adj.items()}).reindex(C.index)
    H = pd.DataFrame({t: g["고가"] for t, g in adj.items()}).reindex(C.index)
    Lw = pd.DataFrame({t: g["저가"] for t, g in adj.items()}).reindex(C.index)
    V = pd.DataFrame({t: g["거래량"] for t, g in adj.items()}).reindex(C.index)
    raw = hist.pivot(index="날짜", columns="종목코드", values="종가").reindex(index=C.index, columns=C.columns).astype(float)
    amt = hist.pivot(index="날짜", columns="종목코드", values="거래대금").reindex(index=C.index, columns=C.columns).astype(float)
    chg = hist.pivot(index="날짜", columns="종목코드", values="등락률").reindex(index=C.index, columns=C.columns).astype(float)
    n = C.notna().cumsum()  # 상장 이후 영업일 수
    ma = {w: C.rolling(w).mean() for w in (5, 20, 60, 120)}
    P = {}
    P["종가"], P["등락률"], P["거래량"] = raw, chg, V
    P["_O"], P["_H"], P["_L"] = O, H, Lw  # 종목 분석 캔들용(수정주가)
    P["거래대금20일(억)"] = amt.rolling(20, min_periods=1).mean() / EOK
    P["정배열"] = ((ma[5] > ma[20]) & (ma[20] > ma[60]) & (ma[60] > ma[120])).astype(float)
    above = ma[5] > ma[20]
    P["골든크로스5일"] = (above & ((~above).astype(float).shift(1).rolling(5).max() > 0) & (n >= 26)).astype(float)
    for w in (20, 60, 120):
        cross = (C > ma[w]) & (C.shift(1) <= ma[w].shift(1))
        P[f"{w}일선돌파"] = ((C > ma[w]) & (cross | cross.shift(1, fill_value=False) | cross.shift(2, fill_value=False)) & (n >= w + 4)).astype(float)
        P[f"이격도{w}"] = C / ma[w] * 100
    diff = C.diff()
    up = diff.clip(lower=0).ewm(alpha=1 / 14, adjust=False).mean()
    dn = (-diff.clip(upper=0)).ewm(alpha=1 / 14, adjust=False).mean()
    rsi = 100 - 100 / (1 + up / dn.where(dn > 0))
    P["RSI14"] = rsi.where(dn > 0, 100.0).where(n >= 15)
    P["거래량배율"] = V / V.shift(1).rolling(20).mean().where(lambda x: x > 0)
    hi52 = H.rolling(250, min_periods=1).max()
    P["52주고가대비"] = C / hi52 * 100
    P["52주신고가"] = ((H >= hi52 * 0.999) & (n >= 120)).astype(float)
    for k, d in (("1M", 20), ("3M", 60), ("6M", 120), ("12M", 245)):
        P[f"수익률{k}"] = (C / C.shift(d) - 1) * 100
    P["변동성60일"] = (C.pct_change().rolling(60).std() * np.sqrt(252) * 100).where(n >= 61)
    # 재무: 월초 스냅샷을 그 달 전체에 적용(그 시점에 공개된 값만 쓰므로 미래 정보 없음)
    def monthly(col):
        rows = {d: infos[month_of[d]][col] for d in C.index if month_of.get(d) in infos}
        return pd.DataFrame(rows).T.reindex(index=C.index, columns=C.columns).astype(float)
    eps, bps, dps, shares = monthly("EPS"), monthly("BPS"), monthly("DPS"), monthly("주식수")
    # 이익 성장률(KRX): 지금 EPS ÷ 1년 전 같은 달 EPS. 1년 전이 적자(0 이하)면 흑자전환 여부만
    firsts = sorted({month_of[d] for d in C.index if d in month_of})
    by_ym = {m[:6]: m for m in firsts}
    prev_of = {}
    for m in firsts:
        y, mm = int(m[:4]), m[4:6]
        pm = by_ym.get(f"{y - 1}{mm}")
        if pm and pm not in infos:
            try:
                infos[pm] = load_month_info(pm)
            except Exception:
                pm = None
        prev_of[m] = pm
    rows = {d: infos[prev_of[month_of[d]]]["EPS"] for d in C.index if prev_of.get(month_of.get(d)) in infos}
    eps_p = pd.DataFrame(rows).T.reindex(index=C.index, columns=C.columns).astype(float)
    P["이익성장률"] = ((eps / eps_p - 1) * 100).where((eps_p > 0) & eps.notna())
    P["흑자전환"] = ((eps_p <= 0) & (eps > 0)).astype(float)
    # 달 중간에 액면분할·병합·무상증자·인적분할이 있으면 월초 EPS·주식수와 그 뒤 가격의 기준이 달라진다
    # (5:1 분할이면 PER·시가총액이 1/5로 계산됨). 월초 이후 생긴 배율만큼 가격을 월초 기준으로 되돌린다.
    K = pd.DataFrame({t: g["_k"] for t, g in adj.items()}).reindex(index=C.index, columns=C.columns).fillna(1.0)
    mkey = pd.Series([month_of.get(d, d[:6]) for d in C.index], index=C.index)
    K.loc[mkey.values == np.array(C.index)] = 1.0  # 월초 당일 변경은 그날 스냅샷에 이미 반영돼 있다
    px = raw / K.groupby(mkey.values).cumprod()
    P["PER"] = (px / eps).where(eps > 0)
    P["PBR"] = (px / bps).where(bps > 0)
    P["ROE"] = (eps / bps * 100).where(bps > 0)
    P["배당수익률"] = (dps / px * 100).where(px > 0).fillna(0)
    P["시가총액(억)"] = px * shares / EOK
    fo = flows["외국인"].reindex(index=C.index, columns=C.columns).fillna(0)
    ins = flows["기관"].reindex(index=C.index, columns=C.columns).fillna(0)
    P["외국인순매수5일(억)"], P["외국인순매수20일(억)"] = fo.rolling(5, min_periods=1).sum(), fo.rolling(20, min_periods=1).sum()
    P["기관순매수5일(억)"], P["기관순매수20일(억)"] = ins.rolling(5, min_periods=1).sum(), ins.rolling(20, min_periods=1).sum()
    P["수급강도20일"] = (P["외국인순매수20일(억)"] + P["기관순매수20일(억)"]) / P["시가총액(억)"] * 100
    return P, C, O


HIST_FIELDS = [  # (지표, 인코딩, 배율) — 검색기 화면에서 과거 성과를 직접 계산하는 데 쓰는 값
    ("시가총액(억)", "log", 0), ("거래대금20일(억)", "log", 0), ("PER", "lin", 100), ("PBR", "lin", 100),
    ("ROE", "lin", 100), ("배당수익률", "lin", 100), ("이격도20", "lin", 100), ("이격도60", "lin", 100),
    ("이격도120", "lin", 100), ("RSI14", "lin", 100), ("거래량배율", "lin", 100), ("52주고가대비", "lin", 100),
    ("변동성60일", "lin", 100), ("등락률", "lin", 100), ("수익률1M", "lin", 10), ("수익률3M", "lin", 10),
    ("수익률6M", "lin", 10), ("수익률12M", "lin", 10), ("외국인순매수5일(억)", "slog", 0),
    ("외국인순매수20일(억)", "slog", 0), ("기관순매수5일(억)", "slog", 0), ("기관순매수20일(억)", "slog", 0),
    ("수급강도20일", "lin", 100), ("이익성장률", "lin", 10), ("_r5", "lin", 10), ("_r20", "lin", 10), ("_r60", "lin", 10), ("_r120", "lin", 10),
    ("_q20", "lin", 10),  # 한 달마다 바꾸는 백테스트용: 다음 날 시가 → 21일째 시가(밤사이 등락 포함)
]
HIST_BITS = ["정배열", "골든크로스5일", "20일선돌파", "60일선돌파", "120일선돌파", "52주신고가", "흑자전환"]
SAMPLE_EVERY = 10  # 2주마다 하루(10영업일마다). 5년을 매주로 담으면 화면 데이터가 2.5배로 커진다
DAILY_DAYS = 300   # 종목 분석 화면의 일별 주가·거래량 일수
CANDLE_DAYS = 250  # 그중 캔들(시가·고가·저가)을 담는 최근 일수(약 1년)
FLOW_DAYS = 250    # 종목 분석 화면의 일별 수급 일수



# ---------------------------------------------------------------- 공매도 ----
SHORT_START = "20250331"  # 2023-11 ~ 2025-03 전면 금지가 끝나고 공매도가 다시 열린 날
SHORT_COLS = ["공매도비중(%)", "공매도비중20일(%)", "공매도잔고비율(%)", "공매도잔고(억)", "잔고변화20일(%)"]
SHORT_MISS = CACHE / "short_miss.json"


def _code6(ix):
    t = str(ix).strip()
    return t[3:9] if len(t) == 12 and t.startswith("KR") else t.zfill(6)


def _short_missed(key):
    try:
        m = json.loads(SHORT_MISS.read_text(encoding="utf-8"))
    except Exception:
        m = {}
    return m, m.get(key, 0) > time.time() - 3 * 3600  # 3시간 안에 이미 비어 있었으면 다시 묻지 않는다


def load_short_day(day, kind):
    """kind 't': 그날 종목별 공매도 거래대금·전체 거래대금, 'b': 공매도 순보유잔고(보고 의무분, 이틀쯤 늦게 공개).
    받은 날은 캐시에 남긴다. 아직 집계 전이면 None."""
    f = CACHE / f"short{kind}_{day}.pkl"
    if f.exists():
        return pd.read_pickle(f)
    if day < SHORT_START or _krx is None:
        return None
    now = dt.datetime.now()
    if kind == "t" and day == ymd(now.date()) and now.hour < 18:
        return None  # 당일 공매도 거래는 장 마감 뒤에 나온다
    miss, recent = _short_missed(kind + day)
    if recent:
        return None
    parts = []
    for mkt in ("KOSPI", "KOSDAQ"):
        if kind == "t":
            x = _krx.get_shorting_trading_value_and_volume_by_ticker(day, mkt, ["주식"])
            pause()
            if x is None or not len(x):
                continue
            y = pd.DataFrame({"공매도대금": pd.to_numeric(x[("거래대금", "공매도")], errors="coerce"),
                              "거래대금": pd.to_numeric(x[("거래대금", "매수")], errors="coerce")})
        else:
            x = _krx.get_shorting_balance_by_ticker(day, mkt)
            pause()
            if x is None or not len(x):
                continue
            y = pd.DataFrame({"잔고수량": pd.to_numeric(x["공매도잔고"], errors="coerce"),
                              "잔고금액": pd.to_numeric(x["공매도금액"], errors="coerce"),
                              "잔고비율": pd.to_numeric(x["비중"], errors="coerce").astype(float)})
        y.index = [_code6(i) for i in y.index]
        parts.append(y)
    out = pd.concat(parts) if parts else None
    if out is not None:
        out = out[~out.index.duplicated()]
        if out.iloc[:, 0].fillna(0).sum() <= 0:
            out = None  # 0으로만 채워진 결과 = 아직 집계 전
    if out is None:
        miss[kind + day] = time.time()
        try:
            SHORT_MISS.write_text(json.dumps({k: v for k, v in miss.items() if v > time.time() - 86400}), encoding="utf-8")
        except OSError:
            pass
        return None
    out.to_pickle(f)
    return out


def load_shorts(days, need_days=250):
    """최근 영업일들의 종목별 공매도 거래·잔고 패널. 받지 못하면 None(화면에서 공매도 항목을 숨긴다)."""
    days = [d for d in sorted(days)[-need_days:] if d >= SHORT_START]
    if not days or _krx is None or not hasattr(_krx, "get_shorting_balance_by_ticker") \
            or not hasattr(_krx, "get_shorting_trading_value_and_volume_by_ticker"):
        return None
    new = sum(1 for d in days for k in "tb" if not (CACHE / f"short{k}_{d}.pkl").exists())
    loud = new > 40
    if loud:
        mins = max(3, round(new * 2 * 0.8 / 60))
        print(f"  공매도 {len(days)}일치 받는 중(처음 한 번, 약 {mins}~{mins * 2}분)…")
    T, B, fails = {}, {}, 0
    for k, d in enumerate(reversed(days), 1):  # 최근 날부터
        for kind, store in (("t", T), ("b", B)):
            try:
                x = load_short_day(d, kind)
                if x is not None:
                    store[d] = x
            except Exception as e:
                fails += 1
                if fails <= 2:
                    print(f"  [경고] {d} 공매도 {'거래' if kind == 't' else '잔고'} 조회 실패: {type(e).__name__}: {str(e)[:150]}")
        if fails >= 6 and not T and not B:
            print("  [경고] 공매도 자료를 받지 못해 이번에는 공매도 항목을 뺍니다(다음 수집 때 다시 시도).")
            return None
        if loud and k % 25 == 0:
            print(f"  공매도 {k}/{len(days)}일 ({d})")
    if not T and not B:
        return None
    pan = lambda store, col: pd.DataFrame({d: store[d][col] for d in sorted(store)}).T if store else pd.DataFrame()
    return {"sv": pan(T, "공매도대금"), "tv": pan(T, "거래대금"), "bq": pan(B, "잔고수량"), "ba": pan(B, "잔고금액"), "br": pan(B, "잔고비율")}


def short_stats(sh):
    """종목별 최신 공매도 지표(검색 조건·표에 쓰는 값)."""
    cols = {}
    sv, tv = sh["sv"], sh["tv"]
    if len(sv):
        with np.errstate(invalid="ignore", divide="ignore"):
            cols["공매도비중(%)"] = (sv.iloc[-1] / tv.iloc[-1].where(tv.iloc[-1] > 0)) * 100
            k = min(20, len(sv))
            cols["공매도비중20일(%)"] = sv.iloc[-k:].sum() / tv.iloc[-k:].sum().where(lambda x: x > 0) * 100
    bq, ba, br = sh["bq"], sh["ba"], sh["br"]
    if len(bq):
        cols["공매도잔고비율(%)"] = br.iloc[-1]
        cols["공매도잔고(억)"] = ba.iloc[-1] / EOK
        if len(bq) >= 21:
            old = bq.iloc[-21]
            cols["잔고변화20일(%)"] = (bq.iloc[-1] / old.where(old > 0) - 1) * 100
    out = pd.DataFrame(cols)
    return out.reindex(columns=SHORT_COLS)


def short_daily(sh, daily):
    """종목 분석·수급 탭용: 일별 공매도 비중(%)과 잔고 비율(%)을 수급과 같은 날짜·종목 순서로 압축."""
    import base64
    import gzip
    fspan = daily["dates"][-daily["fdays"]:]
    codes = daily["codes"]
    with np.errstate(invalid="ignore", divide="ignore"):
        r = (sh["sv"] / sh["tv"].where(sh["tv"] > 0) * 100) if len(sh["sv"]) else pd.DataFrame()
    R = r.reindex(index=fspan, columns=codes) if len(r) else pd.DataFrame(np.nan, index=fspan, columns=codes)
    BR = sh["br"].reindex(index=fspan, columns=codes) if len(sh["br"]) else pd.DataFrame(np.nan, index=fspan, columns=codes)
    parts = [encode16(R.to_numpy().T.reshape(-1), "lin", 100), encode16(BR.to_numpy().T.reshape(-1), "lin", 100)]
    blob = base64.b64encode(gzip.compress(b"".join(x.tobytes() for x in parts), 9)).decode()
    last_t = sh["sv"].index[-1] if len(sh["sv"]) else None
    last_b = sh["br"].index[-1] if len(sh["br"]) else None
    print(f"  공매도 일별 데이터: {len(codes)}종목 × {len(fspan)}일 ({len(blob) // 1024:,}KB, 거래 {last_t} · 잔고 {last_b}까지)")
    return {"days": len(fspan), "blob": blob, "lt": last_t, "lb": last_b}


def build_daily(P, C, flows, kospi, codes):
    """전종목 일별 주가·거래량·외국인·기관 순매수(종목 분석 화면용). 어떤 종목이든 화면에서 바로 분석할 수 있게 한다."""
    import base64
    import gzip
    span = list(C.index[-DAILY_DAYS:])
    fspan = span[-FLOW_DAYS:]
    codes = [c for c in codes if c in C.columns]
    parts = [
        encode16(C.reindex(index=span, columns=codes).to_numpy().T.reshape(-1), "logs", 5000),
        encode16(P["거래량"].reindex(index=span, columns=codes).to_numpy().T.reshape(-1), "log1p", 3000),
        encode16(flows["외국인"].reindex(index=fspan, columns=codes).to_numpy().T.reshape(-1), "slog", 0),
        encode16(flows["기관"].reindex(index=fspan, columns=codes).to_numpy().T.reshape(-1), "slog", 0),
    ]
    cspan = span[-CANDLE_DAYS:]
    cc_ = C.reindex(index=cspan, columns=codes)
    for k in ("_O", "_H", "_L"):  # 종가 대비 비율(만분율)로 담아 작게: 시가·고가·저가
        x = P[k].reindex(index=cspan, columns=codes) / cc_ - 1
        parts.append(encode16(x.to_numpy().T.reshape(-1), "lin", 10000))
    blob = base64.b64encode(gzip.compress(b"".join(x.tobytes() for x in parts), 9)).decode()
    kc = kospi["종가"].reindex(span) if kospi is not None else pd.Series(np.nan, index=span)
    print(f"  종목 분석용 일별 데이터: {len(codes)}종목 × {len(span)}일 ({len(blob) // 1024:,}KB)")
    return {"dates": span, "fdays": len(fspan), "cdays": len(cspan), "codes": codes,
            "kospi": [None if pd.isna(x) else round(float(x), 2) for x in kc], "blob": blob}


def encode16(a, enc, s):
    a = np.asarray(a, dtype=float)
    with np.errstate(invalid="ignore", divide="ignore"):
        if enc == "lin":
            q = a * s
        elif enc == "log":
            q = np.where(a > 0, np.log10(np.where(a > 0, a, 1.0)) * 1000, np.nan)
        elif enc == "logs":  # 로그 × 배율(주가)
            q = np.where(a > 0, np.log10(np.where(a > 0, a, 1.0)) * s, np.nan)
        elif enc == "log1p":  # log10(1+x) × 배율(거래량)
            q = np.log10(1 + np.where(a >= 0, a, np.nan)) * s
        else:  # 부호 있는 로그(순매수처럼 음수·큰 수가 섞인 값)
            q = np.sign(a) * np.log10(1 + np.abs(a)) * 1000
        q = np.clip(np.round(q), -32767, 32767)
    return np.where(np.isnan(q), -32768, q).astype("<i2")


def build_history(base_day):
    """최근 HIST_DAYS 영업일 중 SAMPLE_EVERY 영업일마다 하루씩, 그날 알 수 있던 데이터로 계산한 전종목 지표와
    이후 5·20·60영업일 수익률(다음 영업일 시가 → N영업일째 종가), 같은 기간 코스피 상승률을 만든다.
    검색기 화면이 이 데이터로 '현재 조건'의 과거 성과를 바로 계산한다.
    처음 한 번은 KRX 요청이 1,000여 번이라 10~30분 걸리고, 받은 데이터는 캐시에 남는다."""
    first = not any(CACHE.glob("flow_*.pkl"))
    have = len(list(CACHE.glob("ohlcv_*.pkl"))) if CACHE.exists() else 0
    missing = max(0, HIST_DAYS + 270 - have)
    note = ""
    if missing > 60:  # 기간을 늘린 뒤 처음 실행하거나 새로 설치한 경우: 하루당 KRX 요청 약 5번
        mins = max(10, round(missing * 5 * 0.8 / 60 / 10) * 10)
        note = f" (처음 한 번 약 {missing:,}영업일치를 더 받아 {mins}~{mins * 2}분 걸립니다. 창을 닫지 마세요. 중간에 끊겨도 받은 만큼은 남습니다)"
    print(f"[과거 성과용 데이터] 최근 {HIST_DAYS}영업일, {SAMPLE_EVERY}영업일마다" + note)
    hist = collect_history(base_day, HIST_DAYS + 270)
    dates = sorted(hist["날짜"].unique())
    if len(dates) < 30:
        return None, None, None
    samples = dates[-HIST_DAYS:][::SAMPLE_EVERY]
    month_first = {}
    for d in dates:
        month_first.setdefault(d[:6], d)
    month_of = {d: month_first[d[:6]] for d in dates}
    need_months = sorted({month_of[d] for d in samples})
    # 최근 편입·이탈(recent)에 쓰는 마지막 영업일들이 아직 표본이 없는 새 달이면, 그 달 재무값도 지표를 계산하기 전에 받아 둔다.
    # (빠지면 그 며칠의 PER·PBR·ROE·시가총액이 비어, 달이 바뀐 뒤 열흘쯤 가치 전략 통과 종목이 모두 '신규'로 보였다)
    rec_months = sorted({month_of[d] for d in dates[-RECENT_DAYS:]} - set(need_months))
    new_m = [m for m in need_months + rec_months if not (CACHE / f"month_{m}.pkl").exists()]
    if len(new_m) > 2:
        print(f"  월별 재무값 {len(new_m)}개월치 받는 중…")
    infos = {m: load_month_info(m) for m in need_months + rec_months}
    i0 = max(0, dates.index(samples[0]) - 20)
    fo, ins = {}, {}
    flow_days = dates[i0:]
    new_f = sum(1 for d in flow_days if not (CACHE / f"flow_{d}.pkl").exists())
    loud = first or new_f > 40  # 새로 받을 날이 많으면 진행 상황을 보여 준다(멈춘 것처럼 보이지 않게)
    if loud:
        print(f"  외국인·기관 순매수 {new_f:,}일치 받는 중(하루 4번 요청)…")
    for k, d in enumerate(flow_days, 1):
        x = load_day_flows(d)
        fo[d], ins[d] = x.get("외국인", pd.Series(dtype=float)), x.get("기관", pd.Series(dtype=float))
        if loud and k % 20 == 0:
            print(f"  수급 {k}/{len(flow_days)}일 ({d})")
    flows = {"외국인": pd.DataFrame(fo).T, "기관": pd.DataFrame(ins).T}
    P, C, O = build_panels(hist, flows, month_of, infos)
    if DART_DAT.exists():  # 시총 4.5조 이상이었던 종목은 KRX 연간 실적 대신 DART 최근 4개 분기 실적으로
        try:
            capm = P["시가총액(억)"].reindex(dates[-HIST_DAYS:])
            uni = [c for c in capm.columns[(capm >= DART_MIN_CAP).any()] if c[-1] == "0"]
            dart_universe(uni)
            cc = dart_sync(uni)
            print(f"  [DART] 과거 성과에 분기 실적 반영: {dart_apply_panel(P, cc)}종목")
        except Exception as e:
            print(f"  [경고] DART 분기 실적을 반영하지 못해 KRX 값을 씁니다: {e}")
    # 중간에 상장폐지·거래정지된 종목은 마지막 거래 가격으로 판 것으로 본다(빼 버리면 성과가 부풀려진다)
    Cx = C.ffill()
    for h in HORIZONS:
        P[f"_r{h}"] = (Cx.shift(-h) / O.shift(-1) - 1) * 100
    # 이어 붙이는 백테스트(월간 추천: 20영업일마다 교체)용. '다음 날 시가 → N일째 종가'를 이어 붙이면 교체일 밤사이 등락이
    # 빠져 수익이 낮게 나온다. 그래서 '다음 날 시가 → N+1일째 시가'로 잰다. 그날 시가가 없으면(거래 정지·상장 폐지) 마지막 종가로 판 것으로 본다.
    for h in (20,):
        ex = O.shift(-(h + 1))
        ex = ex.where(ex > 0, Cx.shift(-h))
        ex.iloc[max(0, len(ex) - (h + 1)):] = np.nan  # 자료 끝: 아직 N+1일째 시가가 없다
        P[f"_q{h}"] = (ex / O.shift(-1) - 1) * 100
    kospi = load_kospi(list(C.index))
    hist_data = pack_panel(P, C, samples, month_of, infos, need_months, HIST_FIELDS)
    hist_data["kospi"] = {}
    for h in HORIZONS:
        if kospi is None:
            hist_data["kospi"][str(h)] = [None] * len(samples)
        else:
            r = (kospi["종가"].shift(-h) / kospi["시가"].shift(-1) - 1) * 100
            hist_data["kospi"][str(h)] = [None if pd.isna(x) else round(float(x), 3) for x in r.reindex(samples)]
    hist_data["kq"] = {}  # 코스피 '다음 날 시가 → 21일째 시가'(_q20과 같은 방식)
    if kospi is not None:
        r = (kospi["시가"].shift(-21) / kospi["시가"].shift(-1) - 1) * 100
        hist_data["kq"]["20"] = [None if pd.isna(x) else round(float(x), 3) for x in r.reindex(samples)]
    hist_data["regime"] = regime_of(kospi, samples)
    hist_data["step"] = SAMPLE_EVERY
    print(f"  과거 성과용 데이터: {len(samples)}개 시점 × {len(hist_data['codes'])}종목 ({len(hist_data['blob']) // 1024:,}KB)")
    recent = None
    try:
        rdays = list(C.index[-RECENT_DAYS:])
        for d in rdays:
            if d not in month_of:
                month_of[d] = month_first[d[:6]]
        for m in {month_of[d] for d in rdays} - set(infos):
            infos[m] = load_month_info(m)
        recent = pack_panel(P, C, rdays, month_of, infos, sorted({month_of[d] for d in rdays}),
                            [x for x in HIST_FIELDS if not x[0].startswith("_")])
        print(f"  최근 {len(rdays)}영업일 편입·이탈 데이터 ({len(recent['blob']) // 1024:,}KB)")
    except Exception as e:
        print(f"  [경고] 최근 편입·이탈 데이터를 만들지 못했습니다: {e}")
    # 종목 분석용 목록: 월초 종목 목록에 더해 마지막 날 기준 코스피·코스닥 목록도 넣는다(그달 새로 상장한 공모주도 바로 분석되게).
    # 시세(ALL)에는 코넥스도 섞여 있어 목록에 있는 종목만 남긴다.
    keep = set(infos[need_months[-1]].index)
    for mth in infos:
        if mth >= need_months[-1]:
            keep |= set(infos[mth].index)
    try:
        keep |= listed_codes(C.index[-1])
    except Exception as e:
        print(f"  [참고] 마지막 날 종목 목록을 받지 못해 월초 목록만 씁니다: {e}")
    today_codes = [c for c in C.columns if c in keep and pd.notna(C[c].iloc[-1])]
    try:
        daily = build_daily(P, C, flows, kospi, today_codes)
        try:
            daily["br"] = breadth_history(P, C, infos, need_months, daily["dates"])
        except Exception as e:
            print(f"  [참고] 시장 체력 이력 계산 실패: {e}")
    except Exception as e:
        print(f"  [경고] 종목 분석 데이터를 만들지 못했습니다: {e}")
        daily = None
    return hist_data, daily, recent


def cached_history(conf_day):
    """과거 성과·종목 분석·편입 비교 데이터는 '확정된 날'까지로만 만들고 하루에 한 번만 계산해 저장해 둔다.
    장중에 여러 번 수집해도 이 큰 데이터는 그대로라, 계산 시간과 휴대폰이 받는 양이 크게 준다."""
    f = CACHE / f"build_{conf_day}_v{VERSION}_d{dart_rev()}.pkl"
    if f.exists():
        try:
            out = pd.read_pickle(f)
            print(f"[과거 성과용 데이터] {conf_day}까지 (저장해 둔 것 사용)")
            return out
        except Exception:
            pass
    out = build_history(conf_day)
    if out[0] is not None:
        for old in CACHE.glob("build_*.pkl"):
            try:
                old.unlink()
            except OSError:
                pass
        pd.to_pickle(out, CACHE / f"build_{conf_day}_v{VERSION}_d{dart_rev()}.pkl")  # 만드는 중 DART가 늘었으면 새 번호로
    return out


def regime_of(kospi, dates):
    """그날 코스피 종가가 60일 이동평균 위면 1(상승 국면), 아래면 -1(하락 국면), 모르면 0."""
    if kospi is None:
        return [0] * len(dates)
    c = kospi["종가"]
    m60 = c.rolling(60, min_periods=60).mean()
    out = []
    for d in dates:
        a, b = c.get(d), m60.get(d)
        out.append(0 if a is None or b is None or pd.isna(a) or pd.isna(b) else (1 if a > b else -1))
    return out


def pack_panel(P, C, days, month_of, infos, months, fields):
    """정해진 날짜들의 전종목 지표를 화면에서 풀 수 있게 16비트로 압축한다. 그날 상장돼 있던 종목만 담는다."""
    import base64
    import gzip
    member = pd.DataFrame({d: C.loc[d].notna() & C.columns.isin(infos[month_of[d]].index) for d in days}).T
    codes = sorted(member.columns[member.any(axis=0)])
    member = member[codes]
    names, mkts = [], []
    for c in codes:
        nm, mk = "", ""
        for m in reversed(months):
            if c in infos[m].index:
                nm, mk = str(infos[m].at[c, "종목명"]), str(infos[m].at[c, "시장"])
                break
        names.append(nm)
        mkts.append(mk)
    buf = bytearray()
    for k, enc, sc in fields:
        arr = P[k].reindex(index=days, columns=codes).where(member)
        buf += encode16(arr.to_numpy().T.reshape(-1), enc, sc).tobytes()  # [종목][날짜]
    bits = np.zeros((len(codes), len(days)), np.uint8)
    for b, k in enumerate(HIST_BITS):
        v = P[k].reindex(index=days, columns=codes).where(member).fillna(0).to_numpy().T
        bits |= ((v > 0).astype(np.uint8) << b)
    buf += bits.tobytes()
    blob = base64.b64encode(gzip.compress(bytes(buf), 9)).decode()
    return {"dates": list(days), "codes": codes, "names": names, "mkts": mkts,
            "fields": [list(x) for x in fields], "bits": HIST_BITS, "blob": blob}


# ---------------------------------------------------------------- 매달 추천값 점검 ----
OPT_FILE = HERE / "추천값.json"
OPT_LOG = HERE / "추천값_기록.csv"
OPT_H, OPT_TOP, OPT_MAX_PASS, OPT_MIN_PICKS, OPT_MIN_PASS = 20, 20, 80, 150, 3.0
OPT_GROUPS = {"value": [("PER", 1), ("PBR", 1), ("배당수익률", 0)], "quality": [("ROE", 0)],
              "mom": [("수익률6M", 0), ("수익률3M", 0), ("52주고가대비", 0)], "flow": [("수급강도20일", 0)],
              "growth": [("이익성장률", 0)]}


def _opt_decode(hist):
    import base64
    import gzip
    N, M = len(hist["dates"]), len(hist["codes"])
    L = N * M
    raw = gzip.decompress(base64.b64decode(hist["blob"]))
    off, F = 0, {}
    for k, enc, sc in hist["fields"]:
        q = np.frombuffer(raw, "<i2", L, off).astype(np.float64)
        off += 2 * L
        nan = q == -32768
        v = q / sc if enc == "lin" else (10 ** (q / 1000) if enc == "log" else np.sign(q) * (10 ** (np.abs(q) / 1000) - 1))
        v = v.astype(np.float32).astype(np.float64)
        v[nan] = np.nan
        F[k] = v.reshape(M, N)
    bits = np.frombuffer(raw, np.uint8, L, off).reshape(M, N)
    for b, k in enumerate(hist["bits"]):
        F[k] = ((bits >> b) & 1).astype(np.float64)
    pref = np.array([c[-1] != "0" for c in hist["codes"]])
    spac = np.array(["스팩" in n for n in hist["names"]])
    base = ~np.isnan(F["등락률"]) & ~pref[:, None] & ~spac[:, None]
    kospi = np.array([np.nan if x is None else x for x in hist["kospi"][str(OPT_H)]])
    return F, base, kospi


def _opt_rank(v, asc):
    out = np.zeros(len(v))
    ok = np.where(np.isfinite(v))[0]
    n = len(ok)
    if n:
        order = ok[np.argsort(v[ok] if asc else -v[ok], kind="stable")]
        out[order] = 1 - np.arange(n) / (n - 1) if n > 1 else 1.0
    return out


def _opt_eval(F, base, kospi, conds, w, dates):
    """검색기 화면과 같은 규칙(조건 → 백분위 점수 → 상위 20)으로 20일 성과를 계산."""
    npk, ex, ks, passes, per = 0, [], [], [], []
    tw = sum(w.get(g, 0) for g in OPT_GROUPS) or 1
    for n in dates:
        m = base[:, n].copy()
        for c in conds:
            v = F[c[0]][:, n]
            if len(c) == 2:
                m &= v == c[1]
            else:
                m &= np.isfinite(v)
                if c[1] is not None:
                    m &= v >= c[1]
                if c[2] is not None:
                    m &= v <= c[2]
        idx = np.where(m)[0]
        passes.append(len(idx))
        if not len(idx):
            continue
        sc = np.zeros(len(idx))
        for g, items in OPT_GROUPS.items():
            if w.get(g, 0):
                sc += w[g] * sum(_opt_rank(F[k][idx, n], asc) for k, asc in items) / len(items)
        top = idx[np.argsort(-sc / tw, kind="stable")[:OPT_TOP]]
        r = F[f"_r{OPT_H}"][top, n]
        r = r[np.isfinite(r)]
        npk += len(r)
        if not len(r):
            continue
        per.append(r.mean())  # 포트폴리오 방식: 시점마다 상위 종목을 같은 금액씩 산 바구니 하나 = 표본 하나(화면과 같게)
        if np.isfinite(kospi[n]):
            ex.append(r.mean() - kospi[n])
            ks.append(kospi[n])
    pa, exa = np.array(per), np.array(ex)
    f = lambda x: None if x is None or not np.isfinite(x) else round(float(x), 2)
    return {"n": int(npk), "r": f(pa.mean() if len(pa) else np.nan), "k": f(np.mean(ks) if ks else np.nan),
            "win": f((pa > 0).mean() * 100 if len(pa) else np.nan),
            "beat": f((exa > 0).mean() * 100 if len(exa) else np.nan),
            "ex": f(exa.mean() if len(exa) else np.nan), "pass": round(float(np.mean(passes)) if passes else 0.0, 1),
            "worst": f(min(per) if per else np.nan),
            "cover": round(float(np.mean([x >= 5 for x in passes])) * 100 if passes else 0.0, 1)}


def _opt_candidates(c):
    """전략의 성격을 정하는 조건은 빼지 않고, 값만 0.5~1.5배로 움직인다."""
    if len(c) == 2:
        return [c]
    k, lo, hi = c
    around = lambda x: [None] if x is None else ([0] if x == 0 else [round(x * f, 2) for f in (0.5, 0.75, 1.0, 1.25, 1.5)])
    return [(k, a, b) for a in around(lo) for b in around(hi) if a is None or b is None or a < b]


def _opt_ok(r):
    return r["n"] >= OPT_MIN_PICKS * 0.6 and OPT_MIN_PASS <= r["pass"] <= OPT_MAX_PASS


def _opt_search(F, base, kospi, preset, train):
    conds = [tuple(c) for c in preset["c"]]
    w = preset["w"]

    def score(cs):
        r = _opt_eval(F, base, kospi, cs, w, train)
        return (r["beat"], r["ex"]) if _opt_ok(r) and r["beat"] is not None else (-1, -1e9)

    best, best_s = list(conds), score(conds)
    for _ in range(2):
        improved = False
        for i, c in enumerate(conds):
            for cand in _opt_candidates(c):
                trial = best[:i] + [cand] + best[i + 1:]
                sc = score(trial)
                if sc > best_s:
                    best, best_s, improved = trial, sc, True
        if not improved:
            break
    return best


OPT_TRAIN, OPT_GAP, OPT_TEST = 52, 2, 13  # 찾는 기간 약 2년(2주 간격 52개 시점), 겹침 방지 2개, 확인 기간 약 6개월
OPT_MIN_WIN = 2 / 3  # 확인 기간 가운데 이 비율 이상에서 나아져야 추천


def _opt_folds(usable):
    """워크포워드: 앞 2년에서 찾고 → 20일 겹침을 건너뛰고 → 다음 6개월에서 확인, 6개월씩 밀며 반복."""
    out, s = [], 0
    while s + OPT_TRAIN + OPT_GAP + 7 <= len(usable):
        tr = usable[s:s + OPT_TRAIN]
        te = usable[s + OPT_TRAIN + OPT_GAP:s + OPT_TRAIN + OPT_GAP + OPT_TEST]
        out.append((tr, te))
        s += OPT_TEST
    return out


def monthly_suggestions(hist):
    """한 달에 한 번 전략별 조건값을 다시 찾아, 여러 기간에 걸쳐 꾸준히 나아진 값만 추천한다.
    1) 워크포워드 검증: 지난 기간을 '2년에서 찾기 → 다음 6개월에서 확인'으로 6개월씩 밀며 여러 번 시험해,
       같은 찾기 방법이 확인 기간 3분의 2 이상에서 기존 값보다 코스피 대비 성과가 나았고 전체 합산으로도 나았을 때만 믿는다.
    2) 추천값(최근 2년에서 찾은 값)도 전체 기간을 6개월씩 나눈 구간 3분의 2 이상에서 기존 값보다 나아야 하고,
       가장 나빴던 시점의 20일 수익률이 기존보다 1%p 넘게 나빠지면 추천하지 않는다.
    3) 고른 종목 수가 기존의 절반 아래로 줄거나, 5종목 이상 골라지는 시점이 80% 미만이면 추천하지 않는다."""
    ym = dt.date.today().strftime("%Y%m")
    prev = None
    if OPT_FILE.exists():
        try:
            prev = json.loads(OPT_FILE.read_text(encoding="utf-8"))
        except Exception:
            prev = None
    import hashlib
    ph = hashlib.sha1((json.dumps(load_presets(), ensure_ascii=False, sort_keys=True) + "wf2").encode()).hexdigest()[:10]
    if prev and prev.get("month") == ym and prev.get("ph") == ph:
        return prev
    if not hist:
        return prev
    F, base, kospi = _opt_decode(hist)
    usable = [n for n in range(len(hist["dates"])) if np.isfinite(kospi[n])]
    folds = _opt_folds(usable)
    if len(folds) < 3:
        return prev
    recent = usable[-OPT_TRAIN:]
    blocks = [usable[i:i + OPT_TEST] for i in range(len(usable) % OPT_TEST, len(usable), OPT_TEST)]
    blocks = [b for b in blocks if len(b) >= 7]
    ev = lambda cs, w, ds: _opt_eval(F, base, kospi, cs, w, ds)
    gt = lambda a, b: a is not None and b is not None and a > b
    items, t0 = [], time.time()
    for p in load_presets():
        old = [tuple(c) for c in p["c"]]
        w = p["w"]
        o_rec = ev(old, w, recent)
        if not _opt_ok(o_rec):
            continue  # 통과 종목이 너무 적거나 많아 비교 자체가 불안정
        new = _opt_search(F, base, kospi, p, recent)
        if new == old:
            continue
        # 1) 찾기 방법의 워크포워드 검증
        wins, used, oos_new, oos_old = 0, 0, [], []
        for tr, te in folds:
            cand = _opt_search(F, base, kospi, p, tr)
            o, c = ev(old, w, te), ev(cand, w, te)
            if o["ex"] is None or c["ex"] is None:
                continue
            used += 1
            wins += c["ex"] > o["ex"]
            oos_new.append((c["ex"], c["beat"], c["r"], c["k"], c["n"]))
            oos_old.append((o["ex"], o["beat"], o["r"], o["k"], o["n"]))
        if used < 3 or wins < used * OPT_MIN_WIN:
            continue
        pool = lambda rows: {"ex": round(sum(r[0] * r[4] for r in rows) / max(1, sum(r[4] for r in rows)), 2),
                             "beat": round(sum((r[1] or 0) * r[4] for r in rows) / max(1, sum(r[4] for r in rows)), 1),
                             "r": round(sum((r[2] or 0) * r[4] for r in rows) / max(1, sum(r[4] for r in rows)), 2),
                             "k": round(sum((r[3] or 0) * r[4] for r in rows) / max(1, sum(r[4] for r in rows)), 2),
                             "n": int(sum(r[4] for r in rows))}
        po, pn = pool(oos_old), pool(oos_new)
        if not (gt(pn["ex"], po["ex"]) and gt(pn["beat"], po["beat"])) or pn["n"] < po["n"] * 0.5:
            continue  # 합산 성과가 나아지지 않았거나, 고른 종목 수가 절반 아래로 줄어 운에 좌우되기 쉬움
        # 2) 추천값 자체의 꾸준함과 최악 시점
        bw = sum(gt(ev(new, w, b)["ex"], ev(old, w, b)["ex"]) for b in blocks)
        if bw < len(blocks) * OPT_MIN_WIN:
            continue
        o_all, n_all = ev(old, w, usable), ev(new, w, usable)
        if not (OPT_MIN_PASS <= n_all["pass"] <= OPT_MAX_PASS) or n_all["n"] < OPT_MIN_PICKS:
            continue
        if n_all["cover"] < max(80.0, o_all["cover"] - 10):
            continue  # 5종목 이상 골라지는 시점이 80% 미만이면 신호가 너무 드묾
        if o_all["worst"] is not None and (n_all["worst"] is None or n_all["worst"] < o_all["worst"] - 1.0):
            continue
        items.append({"id": p["id"], "n": p["n"], "old": [list(c) for c in old], "new": [list(c) for c in new],
                      "old_train": o_rec, "new_train": ev(new, w, recent), "old_test": po, "new_test": pn,
                      "folds": used, "wins": int(wins), "blocks": len(blocks), "bwins": int(bw),
                      "old_all": o_all, "new_all": n_all})
    d = hist["dates"]
    out = {"month": ym, "ph": ph, "made": ymd(dt.date.today()), "train": [d[recent[0]], d[recent[-1]]],
           "test": [d[folds[0][1][0]], d[folds[-1][1][-1]]], "folds": len(folds), "items": items}
    OPT_FILE.write_text(json.dumps(out, ensure_ascii=False), encoding="utf-8")
    log = pd.DataFrame([{"점검월": ym, "전략": it["n"], "기존": json.dumps(it["old"], ensure_ascii=False),
                         "추천": json.dumps(it["new"], ensure_ascii=False),
                         "확인기간_나아진횟수": f"{it['wins']}/{it['folds']}", "6개월구간_나아진횟수": f"{it['bwins']}/{it['blocks']}",
                         "검증_코스피이긴비율_기존": it["old_test"]["beat"], "검증_코스피이긴비율_추천": it["new_test"]["beat"],
                         "검증_코스피대비_기존": it["old_test"]["ex"], "검증_코스피대비_추천": it["new_test"]["ex"]} for it in items]
                       or [{"점검월": ym, "전략": "(추천 없음)"}])
    log.to_csv(OPT_LOG, mode="a", header=not OPT_LOG.exists(), index=False, encoding="utf-8-sig")
    print(f"  이번 달 추천값 점검({time.time() - t0:.0f}초): {len(items)}개 전략에 추천" + (f" ({', '.join(i['n'] for i in items)})" if items else ""))
    return out


# ---------------------------------------------------------------- 메인 ------
def main():
    ap = argparse.ArgumentParser(description="국내주식 조건 검색기 데이터 수집")
    ap.add_argument("--date", help="기준일 YYYYMMDD (기본: 가장 최근 영업일)")
    ap.add_argument("--days", type=int, default=260, help="가격 이력 영업일 수 (기본 260)")
    ap.add_argument("--out", help="CSV 저장 경로")
    ap.add_argument("--no-open", action="store_true", help="끝난 뒤 브라우저를 열지 않음")
    ap.add_argument("--auto", action="store_true", help="자동 수집용: 질문·브라우저 없이 실행")
    ap.add_argument("--night", action="store_true", help="야간선물 값만 받아 검색기 상단을 고침")
    a = ap.parse_args()
    if a.night:
        print(f"[야간선물] {dt.datetime.now():%m.%d %H:%M}")
        night_only()
        return

    print(f"국내주식 조건 검색기 v{VERSION}")
    base = a.date or ymd(dt.date.today())
    print(f"[1/5] 가격 이력 수집 (최대 {a.days}영업일)")
    try:
        hist = collect_history(base, a.days)
    except (Exception, SystemExit) as e:
        mark_failure(str(e))
        if not a.auto:
            forget_login()  # 틀린 로그인 정보로 계속 실패하지 않도록 지워서 다음 실행 때 다시 묻는다
        raise SystemExit("\n데이터를 받지 못했습니다. KRX 아이디·비밀번호가 틀렸거나 KRX 사이트에 문제가 있을 수 있습니다.\n"
                         "다시 실행하면 아이디와 비밀번호를 새로 묻습니다.\n(자세한 내용: " + str(e)[:200] + ")")
    day = hist["날짜"].max()  # 실제 기준일(마지막 영업일)
    print(f"      기준일 {day}, {hist['날짜'].nunique()}영업일")

    print("[2/5] 종목명·시장 구분")
    names = ticker_names(day)
    hist = hist[hist["종목코드"].isin(names["종목코드"])]

    print("[3/5] 가치 지표(PER·PBR·배당)와 시가총액")
    fund = stock.get_market_fundamental(day, market="ALL"); pause()
    fund.index = fund.index.astype(str)
    cap = stock.get_market_cap(day, market="ALL"); pause()
    cap.index = cap.index.astype(str)

    print("[4/5] 외국인·기관 순매수 (5일, 20일)")
    days = sorted(hist["날짜"].unique())
    d5, d20 = days[-5], days[-20] if len(days) >= 20 else days[0]
    flows = {
        "외국인순매수5일(억)": net_buy(d5, day, "외국인"),
        "외국인순매수20일(억)": net_buy(d20, day, "외국인"),
        "기관순매수5일(억)": net_buy(d5, day, "기관합계"),
        "기관순매수20일(억)": net_buy(d20, day, "기관합계"),
    }

    print("[5/5] 기술 지표 계산")
    tech, closes, opens = {}, {}, {}
    newlow = {}
    for t, g in hist.groupby("종목코드"):
        g = adjust_prices(g)
        tech[t] = tech_row(g)
        lo = g["저가"].astype(float)
        newlow[t] = len(lo) >= 120 and lo.iloc[-1] <= lo.iloc[-251:-1].min() * 1.001
        closes[t] = g.set_index("날짜")["종가"]
        opens[t] = g.set_index("날짜")["시가"]
    close_df, open_df = pd.DataFrame(closes).sort_index(), pd.DataFrame(opens).sort_index()
    df = pd.DataFrame.from_dict(tech, orient="index")
    df.index.name = "종목코드"
    df = df.reset_index().merge(names, on="종목코드", how="left")

    last = hist[hist["날짜"] == day].set_index("종목코드")
    df["등락률"] = df["종목코드"].map(last["등락률"]).astype(float)
    for col in ("시가", "고가", "저가"):  # 오늘의 봉(캔들) 표시용, 수정주가 아닌 그날 실제 가격
        df[col] = df["종목코드"].map(last[col]).astype(float) if col in last else np.nan
    df["시가총액(억)"] = df["종목코드"].map(cap["시가총액"]) / EOK
    for col in ("PER", "PBR", "EPS", "BPS", "DIV"):
        df[col] = df["종목코드"].map(fund[col]).astype(float) if col in fund else np.nan
    df = df.rename(columns={"DIV": "배당수익률"})
    df["ROE"] = np.where((df["BPS"] > 0), df["EPS"] / df["BPS"] * 100, np.nan)
    # KRX는 적자 기업 PER을 0으로 준다 → 빈칸 처리
    df.loc[(df["PER"] <= 0) | (df["EPS"] <= 0), "PER"] = np.nan
    df.loc[df["PBR"] <= 0, "PBR"] = np.nan
    for k, s in flows.items():
        df[k] = df["종목코드"].map(s).fillna(0.0)
    df["수급강도20일"] = (df["외국인순매수20일(억)"] + df["기관순매수20일(억)"]) / df["시가총액(억)"] * 100
    df["우선주"] = (df["종목코드"].str[-1] != "0").astype(int)
    df["스팩"] = df["종목명"].fillna("").str.contains("스팩").astype(int)
    df.insert(0, "기준일", day)
    df["재무기준"] = "KRX"
    df["이익성장률"], df["흑자전환"] = np.nan, 0.0
    try:  # 이익 성장률(KRX 연간 EPS, 1년 전 같은 달 스냅샷과 비교)
        d0 = dt.datetime.strptime(day, "%Y%m%d").date()
        ym = f"{d0.year - 1}{d0.month:02d}"
        old = sorted(CACHE.glob(f"month_{ym}*.pkl"))
        if old:
            ep = pd.read_pickle(old[0])["EPS"].astype(float)
            e0, e1 = df["종목코드"].map(ep), df["EPS"]
            df["이익성장률"] = ((e1 / e0 - 1) * 100).where((e0 > 0) & e1.notna())
            df["흑자전환"] = ((e0 <= 0) & (e1 > 0)).astype(float)
    except Exception as e:
        print(f"  [참고] 이익 성장률(KRX) 계산 실패: {e}")
    if DART_DAT.exists():
        try:
            uni = dart_universe([c for c in df.loc[df["시가총액(억)"] >= DART_MIN_CAP, "종목코드"] if c[-1] == "0"])
            cc = dart_sync(sorted(uni))
            n = dart_apply_today(df, cc, day)
            print(f"  [DART] 오늘 화면에 분기 실적 반영: {n}종목")
        except Exception as e:
            print(f"  [경고] DART 분기 실적을 반영하지 못해 KRX 값을 씁니다: {e}")

    cols = ["기준일", "종목코드", "종목명", "시장", "시가", "고가", "저가", "종가", "등락률", "시가총액(억)", "거래대금(억)", "거래대금20일(억)",
            "PER", "PBR", "ROE", "배당수익률", "이익성장률", "흑자전환", "EPS", "BPS",
            "MA5", "MA20", "MA60", "MA120", "정배열", "골든크로스5일", "20일선돌파", "60일선돌파", "120일선돌파",
            "이격도20", "이격도60", "이격도120", "RSI14",
            "거래량배율", "52주고가대비", "52주신고가",
            "수익률1M", "수익률3M", "수익률6M", "수익률12M", "변동성60일",
            "외국인순매수5일(억)", "외국인순매수20일(억)", "기관순매수5일(억)", "기관순매수20일(억)",
            "수급강도20일", *SHORT_COLS, "우선주", "스팩", "상장일수", "재무기준", "최근종가"]
    shorts = None
    try:
        shorts = load_shorts(days)
        if shorts:
            st = short_stats(shorts)
            for k in SHORT_COLS:
                df[k] = df["종목코드"].map(st[k])
    except Exception as e:
        print(f"  [경고] 공매도 자료를 만들지 못했습니다: {type(e).__name__}: {e}")
    for k in SHORT_COLS:
        if k not in df.columns:
            df[k] = np.nan
    df = df[cols].sort_values("시가총액(억)", ascending=False)
    whole = ["시가", "고가", "저가", "종가", "MA5", "MA20", "MA60", "MA120", "EPS", "BPS", "시가총액(억)"]
    num = [c for c in cols if c not in whole and df[c].dtype.kind == "f"]
    df[whole] = df[whole].round(0)
    df[num] = df[num].round(2)
    out = Path(a.out) if a.out else HERE / f"screener_{day}.csv"
    csv_text = df.to_csv(index=False)
    out.write_text(csv_text, encoding="utf-8-sig")
    tidy_files()
    perf = hist_data = daily = recent = None
    now0 = dt.datetime.now()
    days_all = sorted(hist["날짜"].unique())
    provisional = day == ymd(now0.date()) and now0.hour * 100 + now0.minute < 2000
    conf_day = days_all[-2] if provisional and len(days_all) > 1 else day  # 오늘 값이 아직 확정 전이면 어제까지로
    try:
        hist_data, daily, recent = cached_history(conf_day)
    except Exception as e:  # 실패해도 받은 데이터는 캐시에 남으니 다음 실행 때 이어서 한다
        print(f"  [경고] 과거 성과용 데이터를 만들지 못했습니다. 다음 실행 때 이어서 합니다: {e}")
    if daily and shorts:
        try:
            daily = dict(daily)
            daily["sh"] = short_daily(shorts, daily)
        except Exception as e:
            print(f"  [경고] 공매도 일별 데이터를 만들지 못했습니다: {e}")
    try:
        perf = update_performance(df, close_df, open_df, day)  # 실제 추천 기록(추천기록.csv)
    except Exception as e:
        print(f"  [경고] 추천 기록 실패: {e}")
    try:  # 월간 추천: 이번 달 목록 고정·교체별 실제 결과(한장_기록.json)·규칙의 5년 기록(미리 계산)
        one = update_one(df, close_df, open_df, day, confirmed=not provisional)
        if one:
            try:
                one["bt"] = one_backtest(hist_data) if hist_data else None
            except Exception as e:
                print(f"  [경고] 월간 추천 5년 기록 계산 실패: {type(e).__name__}: {e}")
            perf = perf if perf is not None else {}
            perf["one"] = one
    except Exception as e:
        print(f"  [경고] 월간 추천 기록 실패: {type(e).__name__}: {e}")
    if perf is not None and hist_data:
        try:
            perf["trust"] = update_trust(hist_data, df, close_df, open_df, day)  # 신뢰 가드레일 실제 기록
        except Exception as e:
            print(f"  [경고] 신뢰 계수 기록 실패: {type(e).__name__}: {e}")
    now = dt.datetime.now()
    if day == ymd(now.date()):
        hm = now.hour * 100 + now.minute
        status = "장중" if hm < 1530 else ("마감후" if hm < 2000 else "확정")
    else:
        status = "확정"
    asof = {"t": f"{now:%m.%d %H:%M}", "d": f"{day[4:6]}.{day[6:]}", "s": status}
    if ACT:
        asof["by"] = "gh"  # GitHub 자동 실행: 화면이 '수집 빠짐'을 GitHub 예약 시각·지연 기준으로 센다
    asof["mkt"] = {"kospi": kospi_quote(day, now, status), "night": night_futures(now, sorted(hist["날짜"].unique()))}
    sugg = None
    try:
        sugg = monthly_suggestions(hist_data)
    except Exception as e:
        print(f"  [경고] 추천값 점검 실패: {e}")
    mkt = None
    try:
        mkt = market_panel(day, df, newlow)
    except Exception as e:
        print(f"  [경고] 시장 탭 데이터를 만들지 못했습니다: {e}")
    page = write_page(csv_text, out.name, perf, hist_data, daily, asof, sugg, recent, mkt)
    maybe_publish(page)
    print(f"\n완료: {len(df)}종목")
    print(f"  검색기: {page}")
    print(f"  CSV   : {out}")
    if a.auto:
        return
    if sys.platform == "win32":
        first_run_setup(page)
    if not a.no_open and (sys.platform == "win32" or os.environ.get("DISPLAY")):  # 화면 없는 서버에서는 열지 않는다
        webbrowser.open(page.as_uri())


FAIL_RE = r"const FAIL=/\*F\*/.*?/\*F\*/;"


def mark_failure(msg):
    """수집이 실패하면 기존 검색기.html에 실패 표시를 남겨, 화면 위쪽에 경고가 뜨게 한다."""
    import re
    page = HERE / "검색기.html"
    try:
        html = page.read_text(encoding="utf-8")
        info = {"t": f"{dt.datetime.now():%m.%d %H:%M}", "m": str(msg).strip().splitlines()[-1][:160] if str(msg).strip() else "알 수 없는 오류"}
        js = json.dumps(info, ensure_ascii=False).replace("</", "<\\/")
        new = re.sub(FAIL_RE, lambda _: f"const FAIL=/*F*/{js}/*F*/;", html, count=1, flags=re.S)
        if new != html:
            page.write_text(new, encoding="utf-8")
    except Exception:
        pass


ASOF_RE = r"ASOF=/\*AS\*/(.*?)/\*AS\*/"


def night_only():
    """야간에 20분마다: 야간선물 값만 받아 검색기 상단을 고치고, 휴대폰용 페이지도 다시 올린다(1분 안팎)."""
    import re
    page = HERE / "검색기.html"
    if not page.exists():
        return
    now = dt.datetime.now()
    tdays = sorted({p.stem.split("_")[1] for p in CACHE.glob("ohlcv_*.pkl")}) if CACHE.exists() else []
    night = night_futures(now, tdays)
    if not night:
        print("  야간선물 새 값 없음")
        return
    html = page.read_text(encoding="utf-8")
    m = re.search(ASOF_RE, html, flags=re.S)
    if not m:
        return
    try:
        asof = json.loads(m.group(1))
    except ValueError:
        return
    if not isinstance(asof, dict):
        return
    asof.setdefault("mkt", {})["night"] = night
    js = json.dumps(asof, ensure_ascii=False).replace("</", "<\\/")
    page.write_text(html[:m.start(1)] + js + html[m.end(1):], encoding="utf-8")
    print(f"  야간선물 {night['v']} ({night['when']})")
    maybe_publish(page)


CSV_KEEP = 30        # 날짜별 CSV는 최근 30개만 남긴다
CACHE_KEEP_DAYS = 2400  # 시세·수급 캐시는 약 6년 반(과거 성과 5년 + 지표 계산 여유 1년)보다 오래된 것만 지운다


def tidy_files():
    """PC 용량이 계속 늘지 않도록 오래된 파일을 정리한다."""
    try:
        csvs = sorted(HERE.glob("screener_*.csv"))
        for f in csvs[:-CSV_KEEP]:
            f.unlink()
        cutoff = ymd(dt.date.today() - dt.timedelta(days=CACHE_KEEP_DAYS))
        for f in list(CACHE.glob("ohlcv_*.pkl")) + list(CACHE.glob("flow_*.pkl")):
            d = f.stem.split("_")[-1]
            if d.isdigit() and d < cutoff:
                f.unlink()
    except OSError:
        pass


def write_page(csv_text, name, perf=None, hist_data=None, daily=None, asof="", sugg=None, recent=None, mkt=None):
    """검색기 화면에 오늘 데이터와 전략 성과를 넣어 검색기.html로 저장한다."""
    js = lambda v: json.dumps(v, ensure_ascii=False).replace("</", "<\\/")
    notice = None
    try:  # 서버로 옮겼다는 안내(옮기기가 서버에 같이 올려 둠, 사흘 동안)
        n = json.loads((HERE / "notice.json").read_text(encoding="utf-8"))
        if str(n.get("until", "")) >= dt.date.today().isoformat():
            notice = {"id": n.get("id", ""), "m": n.get("m", "")}
    except Exception:
        pass
    try:  # '오라클 서버 자동 시도'가 서버를 잡았는데 아직 옮기지 않았으면 휴대폰 화면 위에 알린다(IP는 싣지 않음)
        if notice is None and (HERE / "oracle_server.json").exists() and not SERVER_CFG.exists():
            o = json.loads((HERE / "oracle_server.json").read_text(encoding="utf-8"))
            notice = {"id": "oracle-" + str(o.get("at", "")),
                      "m": f"오라클 무료 서버를 확보했습니다({o.get('at', '')}). PC에서 시작 메뉴 > 주식검색기 > '클라우드 서버 설정'을 실행하면, 그다음부터는 PC를 꺼도 갱신됩니다."}
    except Exception:
        notice = None
    try:  # GitHub 자동 실행: 휴대폰 보기 토큰 만료가 3주 안이면 휴대폰 화면 위에 알린다(만료되면 갱신이 멈춘다)
        exp = os.environ.get("SCREENER_TOKEN_EXP", "")[:10]
        if exp:
            left = (dt.date.fromisoformat(exp) - dt.date.today()).days
            if left <= 21 and (notice is None or left <= 7):  # 다른 안내가 있어도 만료 1주 안이면 이 안내가 먼저
                notice = {"id": "tokexp-" + exp, "m": f"GitHub 토큰이 {exp[5:7]}월 {exp[8:10]}일에 만료됩니다({max(left, 0)}일 남음). 만료되면 자동 갱신이 멈춥니다. "
                                                       "PC에서 새 토큰을 만들어 '휴대폰 보기 설정'으로 넣어 주세요(사용법 문서 참고)."}
    except Exception:
        pass
    html = (TEMPLATE.replace('/*__EMBED__*/""', js(csv_text), 1)
            .replace("/*NT*/null/*NT*/", js(notice), 1)
            .replace('/*__NAME__*/""', js(name), 1)
            .replace("/*__PERF__*/null", js(perf), 1)
            .replace('/*__VERSION__*/""', js(VERSION), 1)
            .replace('/*__ASOF__*/""', js(asof), 1)
            .replace("/*__SUGGEST__*/null", js(sugg), 1)
            .replace("/*__HIST__*/null", json.dumps(hist_data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/"), 1)
            .replace("/*__RECENT__*/null", json.dumps(recent, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/"), 1)
            .replace("/*__DAILY__*/null", json.dumps(daily, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/"), 1)
            .replace("/*__MKT__*/null", json.dumps(mkt, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/"), 1))
    page = HERE / "검색기.html"
    page.write_text(html, encoding="utf-8")
    return page


# ---------------------------------------------------------------- 검색기 화면 ----
# 아래는 검색기.html의 원본입니다. 고치지 않아도 됩니다.
TEMPLATE = r'''<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>국내주식 조건 검색기</title>
<link rel="icon" type="image/png" href="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAIAAAD8GO2jAAAC+klEQVR42u2WSWhUQRCGq7rfm7y8OEtmHDCJmUyCophxjdvBmwuKiN48CIKgB08Kgh68uOCuICKoVxVFgugtCC4XQVwQRCI6QjJJNJjNZMaZN3mvl/KQqFmMMRkjHqzTfyjqq66urmoMRcphKo3BFNt/wF8CMMYQcaoAiOhks1JKxtifBxCR67qJ5UsDpaG844xmFATgjHn97snjR55euXS//mZlvMp13RG1mjyAIUohfJHwts2bcO+BuU7/us2bcpkM58NiGpOsOwAApIkOlUbC75vg7LE2LR813LP9fqX0MM9JjAqGqIkyUpyel9hXm2hobjphme1NzR9b2uwSW2td0AkYoiJylLw8f9GuOXNuJN/tfP3Kyzm2ZY2OPj6AIyqigSZXRBzR01oRXVtct3XW7KstH/akPlhmkR00NdHo6ADALds/VqaImBbCQMxK6ShVxLmrtYns1rLlW6rj598lT+VoZnSmdHNONo2M/zzFnwIMxLxSWSV3VFZdr1u2NhoVRK15p4jzuytWri4rO/jyxeHmVCxaDgjZzGc3nx0LYIxuD4bY7Xk1tn2udv6W6uqO3t41kekbq+JdfX15pWLB4KHWT2faO8IGJ8Bx78wYEV0QOVLsqIxdWLBwWnHx+cbGo8m30wxzw4wZ2ysqagOB/W2dt12MlUb7+roIxicYQ6NLopBh1NctXV8VT3Z17X7y+GF3T8Bn8miswee/k0wZmW47nghbdqdWE5+miJIoZPqWhEovvmlc9ezZc4nlwTBDtC27rCQQtEq+SFGCqCfS1sbQsWUxlso7cx8+yHj98epETaQsne7JpV5r0kIrTdpA1AB80vuAAExEDeA3TQPAkwKARjgUunAIgAFoIgIYa4cUutHoW8UQkb7ZgAYiAAL4rgc9fzUWxxh2xLmPmz4lhRSuYRZxw5TCVVKYPotxLjyXtDJ9xYgovH4iPVEADOaI+CP3Qa2BABkCfNfsdx/aiE0LyAYKNlwzQByiC/pV0G/o/x+vfx7wFXSwZFgS+pDVAAAAAElFTkSuQmCC">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+KR:wght@400;500;600&family=Noto+Serif+KR:wght@700;900&display=swap">
<style>
/* VOICE work: a newspaper stock-market page, dense and exact
   IDEA the 증권면 시세표 — ruled rows of figures, red for up, blue for down
   PICTURE a sieve: every condition drawn as a bar that shrinks the market down to the picks
   COLOUR white paper, ink #10131a, carmine #c1121f up, prussian #0b4f8a down and for marks
   TYPE Noto Serif KR 900 headline + IBM Plex Sans KR text and figures
   LAYOUT laptop: conditions column left, sieve + ranked table right; phone: title, presets, sieve, conditions, results */
:root{color-scheme:light dark;--bg:light-dark(#ffffff,#0f1217);--ink:light-dark(#10131a,#e8eaee);--mute:light-dark(#5b6170,#9aa1ae);--rule:light-dark(#d9dce2,#2a2f38);--soft:light-dark(#f3f4f6,#171b22);--up:light-dark(#c1121f,#ff5a63);--dn:light-dark(#0b4f8a,#5aa7ef);--mark:light-dark(#0b4f8a,#5aa7ef)}
:root[data-theme=light]{color-scheme:light}:root[data-theme=dark]{color-scheme:dark}
*{box-sizing:border-box;min-width:0}
html,body{margin:0}
body{background:var(--bg);color:var(--ink);font:16px/1.55 "IBM Plex Sans KR",system-ui,sans-serif;overflow-x:clip}
.band{padding:clamp(20px,3vw,40px) max(4vw,16px)}
.lock{position:fixed;inset:0;z-index:50;background:var(--bg);display:flex;align-items:flex-start;justify-content:center;padding:14vh 16px}
.lockbox{max-width:360px;width:100%}.lockbox h2{margin:0 0 8px}.lockbox p{font-size:14px;color:var(--mute);line-height:1.5}.lockbox input{width:100%;font-size:17px;padding:10px;margin:8px 0;box-sizing:border-box}.lockbox button{font-size:15px;padding:9px 18px}.lockbox .err{color:var(--dn)}
.notice{display:flex;gap:12px;align-items:center;justify-content:space-between;padding:6px max(4vw,16px);background:var(--soft);border-bottom:1px solid var(--rule);font-size:15px;max-height:none!important;overflow:visible!important}
.notice button{font:inherit;font-size:22px;line-height:1;border:0;background:none;color:var(--ink);min-width:44px;min-height:44px;cursor:pointer}
.wrap{max-width:1240px;margin:0 auto}
header.head{padding-bottom:4px}
.stick{position:sticky;top:0;z-index:20;background:var(--bg);border-bottom:3px double var(--ink);padding:8px max(4vw,16px) 2px}
html{scroll-padding-top:150px}
.top{display:flex;flex-wrap:wrap;gap:8px 24px;align-items:center;justify-content:space-between}
h1{font:900 clamp(30px,4.4vw,46px)/1.05 "Noto Serif KR",serif;letter-spacing:-.02em;margin:0}
#finding{font-size:17px;margin:0;text-wrap:balance}
#finding b{font-weight:600}
.src{font-size:14px;color:var(--mute);display:flex;flex-wrap:wrap;gap:8px 12px;align-items:center}
.btn{font:inherit;font-size:15px;min-height:44px;padding:0 16px;border:1px solid var(--ink);background:var(--bg);color:var(--ink);border-radius:6px;cursor:pointer}
.btn:hover{background:var(--soft)}
.btn.dark{background:var(--ink);color:var(--bg)}
button:focus-visible,input:focus-visible,select:focus-visible,summary:focus-visible,a:focus-visible{outline:2px solid var(--mark);outline-offset:2px}
.subbar{padding:4px max(4vw,16px) 0}.subbar .btn{min-height:36px;font-size:14px}
.chips{display:flex;gap:8px;overflow-x:auto;padding:8px 0 6px;scrollbar-width:thin}
.chip{flex:none;font:inherit;font-size:15px;min-height:44px;padding:0 14px;border-radius:22px;border:1px solid var(--rule);background:var(--bg);color:var(--ink);cursor:pointer}
.chip[aria-pressed=true]{background:var(--ink);color:var(--bg);border-color:var(--ink)}
.more{flex:none;font:inherit;font-size:15px;min-height:44px;height:44px;padding:0 12px;border-radius:22px;border:1px solid var(--rule);background:var(--bg);color:var(--ink);cursor:pointer}
.more.on{background:var(--ink);color:var(--bg);border-color:var(--ink)}
.chips .note2{flex:none;align-self:center;font-size:14px;color:var(--mute);padding:0 6px}
main.band{padding-top:20px}
.grid{display:grid;grid-template-columns:minmax(0,360px) minmax(0,1fr);gap:28px;align-items:start}
@media(max-width:900px){.grid{display:flex;flex-direction:column;gap:20px;align-items:stretch}.grid>section,.grid>aside{display:contents}.grid>section>:not(.sieve-box){order:-2}.condtg{order:-1}.sieve-box{order:0}.grid>aside>:not(.condtg){order:1}.rhead{margin:6px 0 0}#status:empty{display:none}}
@media(max-width:600px){.sv{grid-template-columns:minmax(0,9.5em) minmax(0,1fr) 3.4em}}
.panel{border:1px solid var(--rule);border-radius:8px;padding:16px;background:var(--bg)}
.panel+.panel{margin-top:14px}
h2{font:700 19px/1.3 "Noto Serif KR",serif;margin:0 0 10px}
.hint{font-size:14px;color:var(--mute);margin:0 0 10px}
.cond{display:grid;grid-template-columns:minmax(0,1fr) 44px;gap:2px 8px;align-items:center;padding:8px 0;border-top:1px solid var(--rule)}
.cond .rng,.cond select{grid-column:1;grid-row:2}.cond .x{grid-column:2;grid-row:1/3}
.cond:first-of-type{border-top:0}
.cond .nm{font-weight:500;font-size:15px}
.cond .nm small{font-weight:400;color:var(--mute);font-size:13px;margin-left:8px}
.cond.miss .nm small{color:var(--up);display:block;margin:0}
.cond select{justify-self:start;min-width:7em}
.rng{display:flex;align-items:center;gap:4px;font-size:14px;color:var(--mute)}
input[type=number],select{font:inherit;font-size:16px;height:44px;border:1px solid var(--rule);border-radius:6px;background:var(--bg);color:var(--ink);padding:0 8px}
input[type=number]{width:6.5em;text-align:right;font-variant-numeric:tabular-nums}
.x{width:44px;height:44px;border:0;background:none;color:var(--mute);font-size:22px;cursor:pointer;border-radius:6px}
.x:hover{background:var(--soft);color:var(--ink)}
.add{display:flex;gap:8px;margin-top:10px}.add select{flex:1}
.checks{display:grid;gap:2px}
.checks label{display:flex;align-items:center;gap:10px;min-height:40px;font-size:15px}
.checks input{width:20px;height:20px;accent-color:var(--ink)}
.w{display:grid;grid-template-columns:5.5em minmax(0,1fr) 1.5em;gap:10px;align-items:center;min-height:40px;font-size:15px}
.w output{text-align:right;font-variant-numeric:tabular-nums}
input[type=range]{width:100%;accent-color:var(--mark);height:28px}
.sieve-box{border-top:2px solid var(--ink);padding-top:14px}
.sv{display:grid;grid-template-columns:minmax(0,15em) minmax(0,1fr) 4.2em;gap:10px;align-items:center;min-height:34px;font-size:14px}
.sv .bar{height:18px;background:var(--soft);border-radius:2px;overflow:hidden}
.sv .bar i{display:block;height:100%;background:var(--mark);transition:width .35s ease}
.sv.last .bar i{background:var(--ink)}
.sv .n{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap;font-weight:500}
.sv .l{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
@media(prefers-reduced-motion:reduce){.sv .bar i{transition:none}}
.rhead{display:flex;flex-wrap:wrap;gap:10px;align-items:center;justify-content:space-between;margin:26px 0 8px;border-bottom:2px solid var(--ink);padding-bottom:10px}
.rhead h2{margin:0}
.ctl{display:flex;flex-wrap:wrap;gap:8px;align-items:center}
.row{display:grid;grid-template-columns:2.2em minmax(0,1.4fr) 92px minmax(0,1fr) minmax(0,1.6fr) 5.5em;gap:12px;align-items:center;padding:10px 4px;border-bottom:1px solid var(--rule);cursor:pointer}
.row:hover{background:var(--soft)}
.rk{font-variant-numeric:tabular-nums;color:var(--mute);text-align:right}
.ptbl tr.bm td{background:var(--soft)}
.nm2 b{font-weight:600;display:block;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.nm2 span{font-size:13px;color:var(--mute)}
.nm2{display:flex;align-items:center;gap:8px;min-width:0}.nm2>.cdl{margin:0}.nm2>.nmx{display:block;min-width:0;font-size:inherit;color:inherit}.nm2>.nmx>span{display:block}
.spark{width:92px;height:30px;display:block}
.px{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
.px small{display:block;font-size:13px}
.up{color:var(--up)}.dn{color:var(--dn)}
.kv{display:flex;flex-wrap:wrap;gap:2px 12px;font-size:13px;color:var(--mute)}
.kv span b{color:var(--ink);font-weight:500;font-variant-numeric:tabular-nums}
.sc{display:grid;gap:3px;font-size:13px;text-align:right;font-variant-numeric:tabular-nums}
.sc i{display:block;height:6px;background:var(--soft);border-radius:3px;overflow:hidden}
.sc i em{display:block;height:100%;background:var(--mark)}
.det{grid-column:1/-1;display:none;padding:6px 0 4px;cursor:auto}
.row.open .det{display:block}
.dg{display:grid;grid-template-columns:repeat(auto-fill,minmax(13em,1fr));gap:4px 16px;font-size:14px}
.dg div{display:flex;justify-content:space-between;gap:8px;border-bottom:1px dotted var(--rule);padding:3px 0}
.dg b{font-weight:500;font-variant-numeric:tabular-nums;white-space:nowrap}
.det a{color:var(--mark);display:inline-block;margin-top:8px;min-height:32px}
.empty{padding:28px 4px;color:var(--mute)}
@media(max-width:700px){.row{grid-template-columns:1.6em minmax(0,1fr) auto;gap:6px 10px}.row .spark{display:none}.row .kv{grid-column:2/-1}.row .sc{grid-column:2/-1;grid-template-columns:auto minmax(0,1fr);align-items:center;text-align:left;gap:8px}}
#bar{position:sticky;bottom:0;display:none;background:var(--ink);color:var(--bg);padding:10px 16px;font-size:15px;justify-content:space-between;align-items:center;gap:12px}
#bar button{font:inherit;min-height:40px;background:none;border:1px solid currentColor;color:inherit;border-radius:6px;padding:0 12px}
@media(max-width:900px){#bar{display:flex}}
@media(max-width:600px){.stick .src span:not(.warn){display:none}.stick .src span.warn{font-size:12.5px}body.pub .stick .src span{display:inline-flex!important;font-size:12.5px;white-space:nowrap}#finding{font-size:14px;flex:1}.top{flex-wrap:nowrap;gap:10px}.stick .btn,.subbar .btn{min-height:36px;height:36px;padding:0 10px;font-size:13px;white-space:nowrap}}
details.help{margin-top:14px}
details.help summary{cursor:pointer;font-weight:500;min-height:44px;display:flex;align-items:center}
details.help ol{padding-left:1.3em;margin:6px 0;font-size:15px}
code{background:var(--soft);padding:1px 5px;border-radius:4px;font-size:14px;overflow-wrap:anywhere}
.perf{border-top:3px double var(--ink)}
.scroll{overflow-x:auto}
.perf h2{font-size:24px;margin-bottom:6px}
.ptbl{width:100%;border-collapse:collapse;font-size:15px;font-variant-numeric:tabular-nums}
.ptbl th{font-weight:500;font-size:13px;color:var(--mute);text-align:right;padding:8px 10px;border-bottom:2px solid var(--ink);white-space:nowrap}
.ptbl th:first-child,.ptbl td:first-child{text-align:left}
.ptbl td{text-align:right;padding:10px;border-bottom:1px solid var(--rule);white-space:nowrap}
.ptbl td small{color:var(--mute);font-size:12px;margin-left:4px}
.ptbl tr.best td:first-child{font-weight:600}
.pempty{color:var(--mute)}
.ptbl tr.cur td{background:color-mix(in srgb,var(--mark) 9%,transparent)}
.ptbl tr.pr{cursor:pointer}
.ptbl tr.pr:hover td{background:var(--soft)}
.ptbl tr.on td:first-child b{text-decoration:underline}
.ptbl td.nm{white-space:normal;min-width:15em;max-width:24em}
.ptbl td.nm b{display:block;font-weight:600}
.ptbl td.nm small{display:block;margin:2px 0 0;font-size:12.5px;line-height:1.4}
.note{font-size:13px;color:var(--mute);margin-top:30px;border-top:1px solid var(--rule);padding-top:12px}
.perfnote p{margin:0}.perfnote b{color:var(--ink);font-weight:500}.perfdet{margin-top:8px}.perfdet summary{cursor:pointer;min-height:40px;display:flex;align-items:center;color:var(--mark)}.perfdet p{margin:4px 0 0}
#status{min-height:1.4em;font-size:14px;color:var(--mark)}
.drop{outline:3px dashed var(--mark);outline-offset:-8px}

:root{--m20:light-dark(#d97706,#f59e0b);--m60:light-dark(#0f766e,#2dd4bf);--m120:light-dark(#7c3aed,#a78bfa);--fo:light-dark(#d97706,#f59e0b);--in:light-dark(#0f766e,#2dd4bf)}
.tabs{display:flex;gap:4px;margin:0 0 6px;border-bottom:1px solid var(--rule)}
.tab{font:inherit;font-size:15px;font-weight:600;min-height:40px;padding:0 14px;border:0;background:none;color:var(--mute);border-bottom:3px solid transparent;cursor:pointer;margin-bottom:-1px}
.tab[aria-selected=true]{color:var(--ink);border-bottom-color:var(--ink)}
body[data-view=ana] main.band,body[data-view=ana] #perf,body[data-view=ana] #presets,body[data-view=ana] #finding,body[data-view=ana] #bar{display:none!important}
body:not([data-view=ana]) #ana,body:not([data-view=ana]) #watchChips{display:none}
body[data-view=flow] main.band,body[data-view=flow] #perf,body[data-view=flow] #presets,body[data-view=flow] #finding,body[data-view=flow] #bar,body[data-view=flow] #wlOuter,body[data-view=flow] #sugBox{display:none!important}
body:not([data-view=flow]) #flow{display:none}
body[data-view=mac] main.band,body[data-view=mac] #perf,body[data-view=mac] #presets,body[data-view=mac] #finding,body[data-view=mac] #bar,body[data-view=mac] #wlOuter,body[data-view=mac] #sugBox{display:none!important}
body:not([data-view=mac]) #mac{display:none}
body[data-view=watch] main.band,body[data-view=watch] #perf,body[data-view=watch] #presets,body[data-view=watch] #finding,body[data-view=watch] #bar,body[data-view=watch] #wlOuter,body[data-view=watch] #sugBox{display:none!important}
body:not([data-view=watch]) #watch{display:none}
body[data-view=one] main .grid,body[data-view=one] #perf,body[data-view=one] #presets,body[data-view=one] #finding,body[data-view=one] #bar,body[data-view=one] #wlOuter,body[data-view=one] #sugBox{display:none!important}
body:not([data-view=one]) #todayBox{display:none}
.wtbl{width:100%;border-collapse:collapse;font-variant-numeric:tabular-nums}.wtbl th,.wtbl td{padding:9px 8px;border-bottom:1px solid var(--rule);text-align:right;white-space:nowrap;font-size:15px}
.wtbl th{font-size:13px;color:var(--mute);font-weight:500}.wtbl th:first-child,.wtbl td:first-child{text-align:left}.wtbl tr.wr{cursor:pointer}.wtbl tr.wr:hover td{background:var(--soft)}
.wtbl td.wn>div{display:flex;align-items:center;gap:6px}.wtbl td.wn b{font-weight:600}.wtbl td.wn small{color:var(--mute);font-size:12px}.wtbl tr.gh td{background:var(--soft);font-weight:700;font-size:14px;color:var(--ink);text-align:left;padding:7px 8px}
.wtbl td.wb{text-align:left;white-space:normal;min-width:9em}@media(max-width:600px){.wtbl td.wb{white-space:nowrap}.wtbl th,.wtbl td{padding:8px 6px;font-size:14px}}.wtbl .tg{display:inline-block;font-size:12px;padding:1px 7px;border-radius:10px;margin:1px 4px 1px 0;background:var(--soft);color:var(--mute)}
.wtbl .tg.up{color:var(--up);background:color-mix(in srgb,var(--up) 12%,transparent)}.wtbl .tg.dn{color:var(--dn);background:color-mix(in srgb,var(--dn) 12%,transparent)}
.wtbl td.wx button{border:0;background:none;color:var(--mute);cursor:pointer;font-size:16px;padding:0 4px}.wtbl .etf{font-size:11px;color:var(--mute);border:1px solid var(--rule);border-radius:4px;padding:0 4px}
.mrow{display:flex;flex-wrap:wrap;gap:6px 18px;align-items:center;padding:8px 10px;border-radius:8px;background:var(--soft);margin:0 0 6px;font-size:14px;font-variant-numeric:tabular-nums}.mrow .mchip{font-weight:700;font-size:13px;padding:1px 8px;border-radius:6px;background:var(--bg)}
.wtbl .lnk{border:0;background:none;font:inherit;color:inherit;cursor:pointer;padding:0;text-decoration:underline dotted;text-underline-offset:3px}
.wform{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin:12px 0}.wform input,.wform select{font:inherit;font-size:15px;color:var(--ink);background:var(--bg);border:1px solid var(--rule);border-radius:8px;padding:7px 10px;min-height:40px}
.tsum{font-size:16px;margin:0 0 8px}.tlist{list-style:none;padding:0;margin:0;display:grid;gap:6px}.tlist li{display:grid;grid-template-columns:5.5em 1fr;gap:8px;font-size:15px}.tlist li b{color:var(--mute);font-weight:500;font-size:14px}
.tabs{overflow-x:auto;scrollbar-width:none}.tabs::-webkit-scrollbar{display:none}.tab{flex:none;white-space:nowrap}
/* 탭 줄이 옆으로 넘칠 때 가려진 쪽을 흐리게(옆으로 밀면 더 있다는 표시) */
.tabs.fr{-webkit-mask-image:linear-gradient(90deg,#000 calc(100% - 40px),transparent);mask-image:linear-gradient(90deg,#000 calc(100% - 40px),transparent)}
.tabs.fl{-webkit-mask-image:linear-gradient(270deg,#000 calc(100% - 40px),transparent);mask-image:linear-gradient(270deg,#000 calc(100% - 40px),transparent)}
.tabs.fl.fr{-webkit-mask-image:linear-gradient(90deg,transparent,#000 40px,#000 calc(100% - 40px),transparent);mask-image:linear-gradient(90deg,transparent,#000 40px,#000 calc(100% - 40px),transparent)}
@media(max-width:600px){.tab{padding:0 10px}}
.mhead{display:flex;flex-wrap:wrap;align-items:baseline;gap:4px 14px;margin:0 0 8px}.mhead b{font:700 28px/1.1 "IBM Plex Sans KR",sans-serif;font-variant-numeric:tabular-nums}
.mstat{display:flex;flex-wrap:wrap;gap:6px 18px;font-size:14px;color:var(--mute);margin:0 0 10px}.mstat b{color:var(--ink);font-weight:600;font-variant-numeric:tabular-nums}
.secbar{display:inline-block;height:8px;border-radius:2px;vertical-align:middle}
.thm tr.tr{cursor:pointer}.thm tr.tr:hover td,.thm tr.tm:hover td{background:var(--soft)}.thm tr.tm{cursor:pointer}.thm tr.tm td{font-size:14px;color:var(--mute)}.thm tr.tm td:first-child{color:var(--ink)}
.secd>summary{cursor:pointer;list-style:none;display:flex;flex-wrap:wrap;align-items:baseline;gap:4px 12px}.secd>summary::-webkit-details-marker{display:none}.secd>summary h3{margin:0}.secd>summary h3::before{content:'▸ ';font-size:14px}.secd[open]>summary h3::before{content:'▾ '}
.thed{margin-top:12px}.thed summary{cursor:pointer;font-size:14px;color:var(--mute)}.thed textarea{width:100%;font:14px/1.6 "IBM Plex Sans KR",sans-serif;border:1px solid var(--rule);border-radius:8px;padding:10px;background:var(--bg);color:var(--ink);margin:6px 0}
.mac .lnk{border:0;background:none;font:inherit;color:inherit;cursor:pointer;padding:0;text-decoration:underline dotted;text-underline-offset:3px}
.flow{padding-top:20px}
.fsec{border-top:1px solid var(--ink);padding:14px 0 22px}
.fsec h3{font:700 19px/1.3 "Noto Serif KR",serif;margin:0 0 4px}
.fsec>p{margin:0 0 10px;font-size:14px;color:var(--mute)}
.fctl{display:flex;flex-wrap:wrap;gap:6px 14px;margin:0 0 10px}
.fctl .grp{display:inline-flex;border:1px solid var(--rule);border-radius:8px;overflow:hidden}
.fctl button{border:0;background:none;padding:7px 12px;font:inherit;font-size:14px;color:var(--mute);cursor:pointer;min-height:36px}
.fctl button[aria-pressed=true]{background:var(--ink);color:var(--bg)}
.ftbl{width:100%;border-collapse:collapse;font-size:15px;font-variant-numeric:tabular-nums}
.ftbl th{font-weight:500;font-size:13px;color:var(--mute);text-align:right;padding:6px 8px;border-bottom:2px solid var(--ink);white-space:nowrap}
.ftbl td{text-align:right;padding:8px;border-bottom:1px solid var(--rule);white-space:nowrap}
.ftbl th:nth-child(-n+2),.ftbl td:nth-child(-n+2){text-align:left}
.ftbl td.rk{color:var(--mute);width:2em}
.ftbl tr[data-fc]{cursor:pointer}.ftbl tr[data-fc]:hover td{background:var(--soft)}
.ftbl td.fn{min-width:9em}.ftbl td.fn>div{display:flex;align-items:center;gap:7px}.ftbl td.fn b{font-weight:600}.ftbl td.fn .cdl{margin:0}
.ftbl td small{color:var(--mute);font-size:12.5px;margin-left:3px}
@media(max-width:600px){.ftbl th,.ftbl td{padding-left:6px;padding-right:6px}.ftbl td.fn{min-width:0;max-width:9.5em;white-space:normal}.ftbl td.fn span{display:flex;flex-direction:column;line-height:1.25}.ftbl td.fn b{overflow-wrap:anywhere}.ftbl td.fn small{margin-left:0;font-size:11.5px}}
.ana{padding-top:20px}
.ahead{display:flex;flex-wrap:wrap;gap:8px 24px;align-items:flex-end;justify-content:space-between;border-bottom:2px solid var(--ink);padding-bottom:12px}
.ahead h2{font:900 clamp(26px,3.6vw,38px)/1.1 "Noto Serif KR",serif;margin:0}
.ahead .hint{margin:4px 0 0}
.aprice b{font-size:clamp(24px,3vw,32px);font-variant-numeric:tabular-nums;margin-right:10px}
.aprice span{font-size:17px;font-variant-numeric:tabular-nums}
.alinks{display:flex;gap:8px;flex-wrap:wrap}
.alinks a{display:inline-flex;align-items:center;min-height:40px;padding:0 14px;border:1px solid var(--rule);border-radius:20px;color:var(--ink);text-decoration:none;font-size:14px}
.alinks a:hover{background:var(--soft)}
.mgrid{display:grid;grid-template-columns:repeat(auto-fill,minmax(11em,1fr));gap:1px;background:var(--rule);border:1px solid var(--rule);margin:16px 0}
.mt{background:var(--bg);padding:10px 12px;display:flex;flex-direction:column;gap:2px}
.mt span{font-size:13px;color:var(--mute)}
.mt b{font-size:18px;font-weight:600;font-variant-numeric:tabular-nums}
.tag{font-style:normal;font-size:12.5px;color:var(--mute)}
.tag.rec{display:inline-block;color:var(--bg);background:var(--mark);border-radius:4px;padding:1px 6px;margin-left:6px;font-weight:600;font-size:12px;white-space:nowrap;vertical-align:1px}
.recsum{margin:0 0 8px;font-size:15px}.recw{display:block;font-size:12px;color:var(--mute);font-weight:400;margin-top:2px}.recw .up,.recw .dn{font-size:12px}.recsum .tag.rec{margin-left:0}
.tag.up{color:var(--up)}.tag.dn{color:var(--dn)}
.acard{border-top:1px solid var(--ink);padding:12px 0 18px}
.acard h3{font:700 17px/1.3 "Noto Serif KR",serif;margin:0 0 6px}
.acols{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,420px),1fr));gap:0 32px}
.lg{display:flex;flex-wrap:wrap;gap:4px 14px;font-size:13px;color:var(--mute);margin-bottom:4px}
.lg.sub{margin-top:12px}.lg .mk b{font-weight:400;margin-right:3px}
.lg i{display:inline-block;width:14px;height:3px;background:var(--c);vertical-align:middle;margin-right:-8px;border-radius:2px}
.ch{position:relative;width:100%}
.ch svg{display:block}
.hv{font-size:13px;color:var(--mute);min-height:38px;margin:2px 0 4px;display:flex;flex-wrap:wrap;align-content:flex-start;gap:0 6px;font-variant-numeric:tabular-nums}
.hv b{color:var(--ink);font-weight:600}.hv .sep{opacity:.45}
.cgw .ch{touch-action:pan-y;cursor:crosshair;user-select:none;-webkit-user-select:none}
.ch .xh{position:absolute;top:0;bottom:0;width:0;border-left:1px dashed var(--mute);pointer-events:none;display:none}
.qv{margin-top:14px}.qv h4{margin:18px 0 4px;font-size:16px}.qv h5{margin:14px 0 2px;font-size:15px}.tag.gw{color:var(--mark);font-weight:600}.qt td small,.qt th small{display:block;font-size:12px;color:var(--mute);font-weight:400}
.qt td.qnow,.qt th.qnow{outline:2px solid var(--ink);outline-offset:-2px}.qf td{text-align:right;font-variant-numeric:tabular-nums}.qsum{margin:6px 0;font-size:15px}
.today{border:2px solid var(--ink);padding:14px 16px;margin:4px 0 18px}
.today .lnk{border:0;background:none;font:inherit;color:var(--mark);cursor:pointer;padding:0;text-decoration:underline;text-underline-offset:3px}.today .fctl{align-items:center}.today .fctl .golink{padding:7px 2px;font-size:14.5px;font-weight:600;color:var(--mark);text-decoration:none}.today .fctl .golink:hover{text-decoration:underline}.tdtop{display:flex;flex-wrap:wrap;align-items:baseline;gap:4px 12px}.tdtop h2{margin:0;font-size:22px}
.tdbar{display:flex;height:28px;margin:10px 0 4px;font-size:13px;font-weight:600;color:var(--bg)}.tdbar span{display:flex;align-items:center;padding:0 8px;white-space:nowrap;overflow:hidden;min-width:0}
.tdbar .b1{background:var(--m60)}.tdbar .b2{background:var(--up)}.tdbar .b3{background:var(--mute)}
.tdgrid{display:grid;grid-template-columns:repeat(auto-fit,minmax(300px,1fr));gap:12px 24px;margin-top:8px}
.tdh{display:flex;justify-content:space-between;align-items:baseline;border-bottom:1px solid var(--rule);padding-bottom:4px;font-size:17px}.tdw{font-variant-numeric:tabular-nums;color:var(--mute)}
.tdl{margin:6px 0 0;padding-left:22px}.tdl li{padding:7px 0;border-bottom:1px dashed var(--rule);cursor:pointer}.tdl li:hover b{text-decoration:underline}
.tdn{display:flex;justify-content:space-between;gap:8px;font-size:15.5px}.tdn span{font-variant-numeric:tabular-nums;white-space:nowrap}.tdy{font-size:13px;color:var(--mute);margin-top:2px}.tdc{font-size:13px;color:var(--dn);margin-top:2px}
.today{--c1:light-dark(#00a383,#00a888);--c2:light-dark(#6a4ce2,#9887ef);--c3:light-dark(#c2410c,#e76624)}
.onebar{margin:10px 0 2px;font-size:14.5px}
.onew{font-style:normal;font-size:11.5px;font-weight:600;border:1px solid var(--rule);padding:0 5px;margin-left:4px;color:var(--mute);vertical-align:2px}
.oneh3{font-size:17px;margin:22px 0 6px;border-bottom:1px solid var(--rule);padding-bottom:4px}.oneh3 small{font-weight:400;font-size:12.5px;color:var(--mute);margin-left:6px}
.onest{display:flex;flex-wrap:wrap;gap:4px 16px;margin:4px 0 8px;font-variant-numeric:tabular-nums;font-size:14.5px}
.onechw{position:relative;max-width:640px}
.oneleg{display:flex;flex-wrap:wrap;gap:4px 14px;font-size:13px;align-items:center;margin-bottom:2px}
.oneleg i,.onetip i{display:inline-block;width:14px;height:3px;border-radius:2px;vertical-align:middle;margin-right:5px}
i.s1{background:var(--c1)}i.s2{background:var(--c2)}i.s3{background:repeating-linear-gradient(90deg,var(--c3) 0 4px,transparent 4px 7px)}
.onech{width:100%;height:auto;display:block;touch-action:pan-y;overflow:visible}
.onech .l1,.onech .l2,.onech .l3{fill:none;stroke-width:2;stroke-linejoin:round;stroke-linecap:round}
.onech .l1{stroke:var(--c1)}.onech .l2{stroke:var(--c2)}.onech .l3{stroke:var(--c3);stroke-dasharray:5 4}
.onech .g{stroke:var(--rule);stroke-width:1}.onech .xh{stroke:var(--mute);stroke-width:1;stroke-dasharray:3 3}
.onech text{fill:var(--mute);font-size:12px}.onech .lb{fill:var(--ink);font-size:12.5px;font-weight:600}.onech .lb.m,.onech .lb.m2{font-weight:400}
.onech .hit{fill:transparent;cursor:crosshair}
.onetip{position:absolute;top:30px;min-width:150px;background:var(--bg);border:1px solid var(--rule);padding:6px 8px;font-size:12.5px;line-height:1.5;pointer-events:none;box-shadow:0 2px 8px rgba(0,0,0,.12)}
.onetip span{display:block}
.onet td,.onet th{text-align:right;font-variant-numeric:tabular-nums}.onet td:first-child,.onet th:first-child{text-align:left}.onet tfoot td{font-weight:600}
.onedet{margin:6px 0}.onedet summary{cursor:pointer;font-size:14px}.onedet summary small{color:var(--mute);font-size:12px;margin-left:4px}
.onesum{font-size:13px;width:100%}.onesum td,.onesum th{padding:6px 5px}.onesum td:first-child{white-space:nowrap}.onesum small{display:block;font-size:11px;color:var(--mute);font-weight:400}.onesum th small{display:inline}
.ordc{display:flex;flex-wrap:wrap;gap:8px 18px;margin:8px 0;font-size:14px;align-items:center}.ordc input{width:7em;font-size:15px;padding:4px 6px}.ordc select{font-size:14px;padding:4px}
.ordt td:first-child{white-space:nowrap}
.wdiv{border:1px solid var(--rule);padding:10px 12px;margin:0 0 12px;font-size:14.5px}.wdiv p{margin:4px 0}
.sgr{border-top:1px solid var(--rule);padding:10px 6px}.sgr.hot{background:var(--soft)}
.sgh{display:flex;flex-wrap:wrap;align-items:center;gap:4px 8px}.sgh b span{font-weight:400}.sgh .sga{margin-left:auto;font-size:14px;color:var(--mute)}.sgh .sga b{color:var(--ink)}
.sgc{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:4px 12px;margin-top:6px;font-size:15px;font-variant-numeric:tabular-nums}
.sgc em{display:block;font-style:normal;font-size:12px;color:var(--mute)}.sgc small{display:block;font-size:12px;color:var(--mute);line-height:1.35}
.ax{font-size:11.5px;fill:var(--mute);font-variant-numeric:tabular-nums}
.rt{width:100%;border-collapse:collapse;font-size:14px;margin-top:8px;font-variant-numeric:tabular-nums}
.rt th{font-weight:500;color:var(--mute);font-size:13px;text-align:right;padding:6px 8px;border-bottom:1px solid var(--ink)}
.rt td{text-align:right;padding:6px 8px;border-bottom:1px solid var(--rule)}
.rt th:first-child,.rt td:first-child{text-align:left}
.rb{margin:14px 0 18px}
.rbh{display:flex;justify-content:space-between;gap:8px;flex-wrap:wrap;font-size:15px}
.rbh span{color:var(--mute);font-size:13.5px}
.rbt{position:relative;height:10px;background:var(--soft);border-radius:5px;margin:10px 0 6px}
.rbt .med{position:absolute;top:-3px;width:2px;height:16px;background:var(--mute);transform:translateX(-1px)}
.rbt .cur{position:absolute;top:-4px;width:18px;height:18px;border-radius:50%;background:var(--ink);border:3px solid var(--bg);transform:translateX(-9px)}
.rbl{display:flex;justify-content:space-between;font-size:12.5px;color:var(--mute);font-variant-numeric:tabular-nums}
.st td.ccs{white-space:normal;text-align:left;min-width:22em}
.cc{display:inline-block;font-size:12.5px;padding:2px 8px;border-radius:10px;margin:2px 4px 2px 0;background:var(--soft)}
.cc.ok{color:var(--up)}.cc.no{color:var(--dn)}
.wchip{display:inline-flex;align-items:stretch;flex:none;border:1px solid var(--rule);border-radius:22px;overflow:hidden}
.wchip button{font:inherit;font-size:15px;min-height:42px;padding:0 6px 0 14px;border:0;background:var(--bg);color:var(--ink);cursor:pointer}
.wchip .wx{padding:0 12px 0 6px;color:var(--mute);font-size:18px}
.wchip.on,.wchip.on button{background:var(--ink);color:var(--bg);border-color:var(--ink)}
.wadd{display:flex;gap:6px;flex:none}
.wadd input{font:inherit;font-size:16px;height:44px;width:11em;border:1px solid var(--rule);border-radius:22px;padding:0 14px;background:var(--bg);color:var(--ink)}
.empty2{padding:30px 0 10px}.empty2 h2{font:700 24px/1.3 "Noto Serif KR",serif;margin:0 0 8px}.empty2 p{max-width:60ch;color:var(--mute)}
.det .addw{margin:8px 0 0 12px;min-height:36px;height:36px;font-size:14px}
.ptbl td.few{opacity:.45}
.ptbl td.nm small.lowp{color:var(--up);font-size:12px}
.ptbl td small.kx{display:block;margin:2px 0 0;font-size:12px}
.ptbl td small.wst{margin-left:2px;font-size:13px;color:var(--mute)}
.pn{display:flex;align-items:center;gap:10px;flex-wrap:wrap}
.mini{font:inherit;font-size:13px;min-height:32px;padding:0 10px;border:1px solid var(--rule);border-radius:16px;background:var(--bg);color:var(--ink);cursor:pointer;white-space:nowrap}
.mini:hover{background:var(--soft)}
.ptbl tr.on td{background:var(--soft)}
.modt{font-style:normal;font-size:12px;font-weight:500;color:var(--up);margin-left:4px}
.pctl{align-items:center;margin:2px 0 12px}.pctl .lab{font-size:13px;color:var(--mute)}
.pbsum{font-size:15.5px;margin:4px 0 12px;line-height:1.6}.pbsum small{color:var(--mute);font-size:13px}
.pboard{font-variant-numeric:tabular-nums}
.pbh,.pbr>summary{display:grid;grid-template-columns:minmax(11em,17em) minmax(140px,1fr) 7.6em 8.8em;align-items:center;gap:4px 16px}
.pbh{font-size:12.5px;color:var(--mute);padding:0 10px 6px;border-bottom:2px solid var(--ink)}.pbh .hv,.pbh .hj{text-align:right}
.pbax{position:relative;height:1.35em;display:block}.pbax em{position:absolute;top:0;font-style:normal;white-space:nowrap}
.pbax em:nth-child(1){left:0}.pbax em:nth-child(2){left:50%;transform:translateX(-50%)}.pbax em:nth-child(3){right:0}
.pbr{border-bottom:1px solid var(--rule)}.pbr.cur{border-bottom:2px solid var(--rule)}
.pbr>summary{list-style:none;cursor:pointer;padding:11px 10px}.pbr>summary::-webkit-details-marker{display:none}
.pbr>summary:hover{background:var(--soft)}.pbr>summary:focus-visible{outline:2px solid var(--mark);outline-offset:-2px}
.pbr.cur>summary{background:color-mix(in srgb,var(--mark) 9%,transparent)}
.pbt{display:flex;flex-wrap:wrap;align-items:center;gap:3px 6px}.pbt b{font-weight:600;font-size:15.5px}
.pbt b::after{content:'';display:inline-block;width:6px;height:6px;border-right:1.5px solid var(--mute);border-bottom:1.5px solid var(--mute);transform:rotate(-45deg);margin:0 2px 2px 8px;transition:transform .15s}
.pbr[open]>summary .pbt b::after{transform:rotate(45deg);margin-bottom:4px}
.pbt .tag.rec{margin-left:0}.tag.pon{font-style:normal;font-size:12px;border:1px solid var(--ink);color:var(--ink);border-radius:4px;padding:0 5px;white-space:nowrap}.pbt .modt{margin-left:0}
.pbn small{display:block;color:var(--mute);font-size:12.5px;margin-top:3px;line-height:1.4}
.pbb{position:relative;height:18px;display:block}
.pbb .z{position:absolute;left:50%;top:-6px;bottom:-6px;border-left:1.5px solid var(--ink);opacity:.45}
.pbb .bar{position:absolute;top:3px;height:12px}
.pbb .bar.up{background:var(--up);border-radius:0 4px 4px 0}.pbb .bar.dn{background:var(--dn);border-radius:4px 0 0 4px}
.pbb .bar.ref{background:transparent;border:1.5px dashed var(--mute);box-sizing:border-box;border-radius:3px}
.pbb .bar.ov.up{border-radius:0;clip-path:polygon(0 0,calc(100% - 7px) 0,100% 50%,calc(100% - 7px) 100%,0 100%)}
.pbb .bar.ov.dn{border-radius:0;clip-path:polygon(7px 0,100% 0,100% 100%,7px 100%,0 50%)}
.pbv{text-align:right;line-height:1.3}.pbv b{font-weight:700;font-size:16px;white-space:nowrap}.pbv small{display:block;font-size:12px;color:var(--mute)}
.pbj{justify-self:end;font-size:13px;padding:3px 10px;border-radius:13px;border:1px solid var(--rule);white-space:nowrap;color:var(--mute)}
.pbj.up1,.pbj.up2{color:var(--up);border-color:color-mix(in srgb,var(--up) 50%,transparent)}.pbj.up2{background:color-mix(in srgb,var(--up) 12%,transparent);font-weight:600}
.pbj.dn1,.pbj.dn2{color:var(--dn);border-color:color-mix(in srgb,var(--dn) 50%,transparent)}.pbj.dn2{background:color-mix(in srgb,var(--dn) 12%,transparent);font-weight:600}
.pbr.few .pbb,.pbr.few .pbv{opacity:.45}.pbr.ref .pbt b{font-weight:500;color:var(--mute)}
.pbd{padding:4px 12px 12px;font-size:14px;line-height:1.6;background:var(--soft);border-top:1px dashed var(--rule)}.pbd p{margin:6px 0}.pbd small{color:var(--mute)}
.pbfoot{margin-top:10px}
@media(max-width:640px){
 .pbh,.pbr>summary{grid-template-columns:1fr 6.9em;grid-template-areas:"n j" "b v";gap:7px 12px}
 .pbn{grid-area:n}.pbb{grid-area:b}.pbv{grid-area:v}.pbj{grid-area:j;align-self:start}
 .pbh{grid-template-areas:"b v"}.pbh .hn,.pbh .hj{display:none}.pbh .pbax{grid-area:b}.pbh .hv{grid-area:v}
 .pbax em:nth-child(2){font-size:11.5px}.pbr>summary{padding:11px 6px}
}

.sbar{display:flex;flex-wrap:wrap;gap:8px;align-items:center;background:var(--soft);border-radius:8px;padding:10px;margin:0 0 10px;font-size:14px}
.sbar span{flex:1 1 100%}
.sbar .btn{min-height:38px;font-size:14px}
.panel.flash{outline:3px solid var(--mark);outline-offset:2px;transition:outline-color .3s}
[hidden]{display:none!important}
.stat{display:inline-flex;align-items:center;gap:8px;font-size:14px;color:var(--ink);cursor:default}
.stat[data-s]:not([data-s=""])::before{content:"";width:9px;height:9px;border-radius:50%;background:var(--mark)}
.stat[data-s="장중"]::before,.stat[data-s="마감후"]::before{background:var(--m20)}
.flink{color:var(--mark);cursor:pointer;text-decoration:underline}
#waitBar{margin:6px 0;padding:10px 12px;border-radius:8px;background:var(--soft);font-size:14px}
.sug{border:1px solid var(--ink);border-radius:10px;padding:14px 16px;margin:0 0 20px}
.sugh b{font-size:17px;display:block}.sugh span{display:block;font-size:13.5px;color:var(--mute);margin-top:2px}
.sugi{border-top:1px solid var(--rule);margin-top:12px;padding-top:12px;display:grid;grid-template-columns:minmax(0,1fr) auto;gap:4px 16px;align-items:center}
.sugt b{font-size:16px;margin-right:10px}.sugt span{font-size:14px;color:var(--mute)}.sugt span b{color:var(--ink);font-size:14px;margin:0}
.sugi ul{margin:4px 0 0;padding-left:1.2em;font-size:14px;grid-column:1}
.sugb{grid-column:2;grid-row:1/3;display:flex;gap:8px}
@media(max-width:600px){.sugi{grid-template-columns:minmax(0,1fr)}.sugb{grid-column:1;grid-row:auto}}
.hrow{display:flex;flex-wrap:wrap;align-items:flex-end;justify-content:space-between;gap:10px 24px}
.mkt{display:flex;flex-wrap:wrap;gap:6px 22px;font-size:14px;color:var(--mute)}
.mkt>span{display:inline-flex;align-items:baseline;gap:6px;white-space:nowrap;cursor:default}
.mkt b{font-size:17px;color:var(--ink);font-variant-numeric:tabular-nums}
.mkt i{font-style:normal;font-variant-numeric:tabular-nums}
.mkt a{color:var(--mark)}
.ntag{display:inline-block;font-size:11.5px;font-weight:600;line-height:1;padding:3px 6px;border-radius:4px;margin-left:6px;vertical-align:2px;background:var(--soft);color:var(--mute)}
.ntag.new{background:var(--up);color:#fff}
#chg{font-size:14px;color:var(--mute);margin:0 0 10px}#chg b{color:var(--ink)}
#chg details{display:inline}#chg summary{display:inline;cursor:pointer;color:var(--mark)}
.wlx{border:1px solid var(--rule);border-radius:10px;padding:12px 16px;margin:0 0 16px;font-size:14px}
.wlx b.t{display:block;font-size:16px;margin-bottom:6px}.wlx ul{margin:0;padding-left:1.2em}.wlx li{margin:2px 0}
.stat.warn{color:var(--up);font-weight:600}.stat.warn::before{background:var(--up)!important}
.mkt .reg{font-size:13px}
.regbar{display:flex;flex-wrap:wrap;align-items:center;gap:8px;margin:0 0 10px;font-size:14px}
.regbar .chip{min-height:34px;padding:0 12px;font-size:13.5px}
.regbar span{color:var(--mute)}
.cdl{display:inline-block;vertical-align:-8px;margin-right:7px;flex:none}
/* 휴대폰: 제목을 작게, 코스피·야간선물을 한 줄로(내용이 화면 위쪽 4분의 1을 쓰던 것을 줄임) */
@media(max-width:600px){header.head{padding-top:12px;padding-bottom:0}header.head h1{font-size:21px}.hrow{gap:3px 12px;align-items:baseline}.mkt{gap:2px 14px;font-size:13px}.mkt b{font-size:15px}.mkt .reg,.mkt .lbl-k{display:none}}
/* 교체 안내 띠: 새 목록이 정해졌고 아직 사기 전(또는 그날 밤 정해질 때) 모든 탭 위에 */
#oneBan{padding:8px max(4vw,16px) 0}
.oneban{display:flex;align-items:center;justify-content:space-between;gap:8px 14px;flex-wrap:wrap;background:color-mix(in srgb,var(--up) 8%,var(--bg));border:1px solid color-mix(in srgb,var(--up) 35%,transparent);border-radius:10px;padding:10px 14px;font-size:14.5px;line-height:1.5}
.oneban .btn{min-height:40px}
/* 휴대폰 조건 검색: 결과를 먼저, 조건·대상·가중치·설정은 '조건 고치기' 아래로 */
.condtg{display:none}
@media(max-width:900px){.condtg{display:flex;align-items:center;justify-content:space-between;gap:10px;width:100%;min-height:50px;padding:10px 14px;border:1px solid var(--rule);border-radius:10px;background:var(--soft);color:var(--ink);font:inherit;font-size:15.5px;font-weight:600;cursor:pointer;text-align:left}
 .condtg small{font-weight:400;color:var(--mute);font-size:13px;text-align:right}
 body:not(.condOpen) .grid>aside>:not(.condtg),body:not(.condOpen) .grid .sieve-box{display:none}}
/* 분석 화면: 관심종목 별표, 최근 본 종목 */
.alinks .star{display:inline-flex;align-items:center;min-height:40px;padding:0 14px;border:1px solid var(--rule);border-radius:20px;background:none;color:var(--ink);font:inherit;font-size:14px;cursor:pointer}
.alinks .star[aria-pressed=true]{color:var(--up);border-color:color-mix(in srgb,var(--up) 45%,transparent)}
.wchip.rv{border-style:dashed}.wchip.rv button{padding-right:14px;color:var(--mute)}.wchip.rv.on button{color:var(--bg)}
.rvlab{align-self:center;font-size:12.5px;color:var(--mute);flex:none;margin-left:4px}
.onedet.rule>summary{font-size:14px}

/* 1.28.0 다듬기 ───────────────────────────── */
/* 종목 분석 지표 칸: 빈 자리가 회색 덩어리로 보이지 않게 선을 칸마다 긋는다 */
.mgrid{gap:0;background:none;border:0;border-top:1px solid var(--rule);border-left:1px solid var(--rule)}
.mgrid>.mt{border-right:1px solid var(--rule);border-bottom:1px solid var(--rule)}
@media(max-width:600px){.mgrid{grid-template-columns:repeat(3,minmax(0,1fr));margin:12px 0}.mgrid>.mt{padding:8px 8px 9px}.mt span{font-size:12px}.mt b{font-size:16px}.mt .tag,.mt small{font-size:11.5px}}
/* 오늘 봉: 이름과 띄우고, 글줄 가운데에 */
.cdl{flex:none;vertical-align:middle}.ahead h2 .cdl{margin-right:10px;vertical-align:-1px}
/* 종목 분석 바로 가기 */
.anav{display:flex;flex-wrap:wrap;gap:6px;margin:4px 0 18px}
.anav button{font:inherit;font-size:13.5px;min-height:34px;padding:0 12px;border:1px solid var(--rule);border-radius:17px;background:var(--bg);color:var(--ink);cursor:pointer}
.anav button:hover{border-color:var(--ink)}
@media(max-width:600px){.anav{flex-wrap:nowrap;overflow-x:auto;scrollbar-width:none;margin:2px -16px 14px;padding:0 16px}.anav::-webkit-scrollbar{display:none}.anav button{flex:none}}
/* 월간 추천: 결과는 숫자 셋을 나란히, 목록은 넓은 화면에서 두 단, '교체 후'는 오른쪽 */
.onestat{display:flex;flex-wrap:wrap;align-items:flex-end;gap:6px 28px;margin:12px 0 10px}
.onestat>span{display:flex;flex-direction:column;gap:0}
.onestat>span small{font-size:12.5px;color:var(--mute)}
.onestat>span>span{font-size:23px;font-weight:700;font-variant-numeric:tabular-nums;line-height:1.2}
.onestat .onesn{font-size:12.5px;color:var(--mute);padding-bottom:4px}
.tdy{display:flex;justify-content:space-between;align-items:baseline;gap:2px 14px}
.tdy>span:first-child{min-width:0}.tdy .tdr{flex:none;white-space:nowrap;font-variant-numeric:tabular-nums}
@media(min-width:1100px){.tdl{columns:2;column-gap:48px}.tdl li{break-inside:avoid}}
@media(max-width:600px){.today{border:0;border-top:2px solid var(--ink);padding:12px 0 0;margin:2px 0 14px}.onestat{gap:4px 20px}.onestat>span>span{font-size:20px}}
/* 관심종목: 시장 줄 글자 높이 맞추기, 빈 목록 안내 */
.mrow .hint{margin:0}
.wempty{display:flex;flex-direction:column;gap:2px;margin:14px 0 4px;padding:14px 16px;border:1px dashed var(--rule);border-radius:8px}
.wempty span{font-size:14px;color:var(--mute)}
/* 조건 검색 결과 머리: 휴대폰에서 정렬·개수·복사를 한 줄로 */
@media(max-width:600px){.rhead .ctl{width:100%;flex-wrap:nowrap}.rhead .ctl #sort{flex:1 1 auto;width:auto;min-width:0}.rhead .ctl #topN{flex:none;width:auto}.rhead .ctl #copy{flex:none;white-space:nowrap}}
.onlymob{display:none}@media(max-width:600px){.onlymob{display:inline}}
/* 차트 단추 줄: 휴대폰에서 줄바꿈 대신 옆으로 밀기(오른쪽 끝을 흐리게 해 더 있음을 알림) */
@media(max-width:600px){.fctl.cfc{flex-wrap:nowrap;overflow-x:auto;scrollbar-width:none;gap:6px 8px;padding-right:18px;-webkit-mask-image:linear-gradient(90deg,#000 calc(100% - 22px),transparent);mask-image:linear-gradient(90deg,#000 calc(100% - 22px),transparent)}.fctl.cfc::-webkit-scrollbar{display:none}.fctl.cfc .grp{flex:none}.fctl.cfc button{padding:7px 10px}
 .alinks{gap:6px}.alinks a,.alinks .star{min-height:36px;padding:0 11px;font-size:13.5px}.nomob{display:none}}
</style>
</head>
<body data-view="one">
<header class="band head"><div class="wrap hrow"><h1>국내주식 조건 검색기</h1><div id="mkt" class="mkt" hidden></div></div></header>
<div id="oneBan" hidden></div>
<div class="stick"><div class="wrap">
  <div class="tabs" role="tablist"><button class="tab" id="tabOne" role="tab" type="button" aria-selected="true">월간 추천</button><button class="tab" id="tabScr" role="tab" type="button" aria-selected="false">조건 검색</button><button class="tab" id="tabAna" role="tab" type="button" aria-selected="false">종목 분석</button><button class="tab" id="tabFlow" role="tab" type="button" aria-selected="false">수급</button><button class="tab" id="tabMkt" role="tab" type="button" aria-selected="false">시장</button><button class="tab" id="tabWatch" role="tab" type="button" aria-selected="false">관심종목</button></div>
  <div class="top">
    <p id="finding">조건을 계산하고 있습니다.</p>
    <div class="src">
      <span id="srcLine" class="stat">샘플 데이터</span>
      <button class="btn dark" id="refreshBtn" type="button" hidden>새로 받기</button>
      <label class="btn dark" id="csvBtn" for="file" style="display:inline-flex;align-items:center">CSV 불러오기</label>
      <input id="file" type="file" accept=".csv,text/csv" hidden>
    </div>
  </div>
  <div id="waitBar" hidden></div>
</div></div>
<div class="subbar"><div class="wrap">
  <div class="chips" id="presets" role="group" aria-label="추천 전략"></div>
  <div class="chips" id="watchChips" role="group" aria-label="관심종목"></div>
</div></div>

<div class="band" id="wlOuter" hidden style="padding-bottom:0"><div class="wrap" id="wlBox"></div></div>
<main class="band"><div class="wrap" id="todayBox"></div><div class="wrap" id="sugBox"></div><div class="wrap grid">
  <aside>
    <button type="button" class="condtg" id="condTg" aria-expanded="false" aria-controls="conds">조건 고치기</button>
    <section class="panel">
      <h2>조건</h2>
      <div id="saveBar"></div>
      <p class="hint">모든 조건을 동시에 만족하는 종목만 남깁니다. 칸을 비우면 그 방향은 제한하지 않습니다.</p>
      <div id="conds"></div>
      <div class="add">
        <select id="addSel" aria-label="추가할 지표"></select>
        <button class="btn" id="addBtn" type="button">추가</button>
      </div>
    </section>
    <section class="panel">
      <h2>대상</h2>
      <div class="checks">
        <label><select id="mkt" aria-label="시장"><option value="">KOSPI + KOSDAQ</option><option>KOSPI</option><option>KOSDAQ</option></select></label>
        <label><input type="checkbox" id="exPref" checked> 우선주 제외</label>
        <label><input type="checkbox" id="exSpac" checked> 스팩 제외</label>
        <label><input type="checkbox" id="exLoss"> 적자 기업 제외 (PER 없음)</label>
        <label id="autoRlRow" hidden><input type="checkbox" id="autoRl" checked> 새 데이터가 오면 자동 새로고침</label>
      </div>
    </section>
    <section class="panel">
      <h2>점수 가중치</h2>
      <p class="hint">통과한 종목끼리 순위를 백분위로 매겨 0~100점으로 합칩니다.</p>
      <div id="weights"></div>
    </section>
    <details class="help panel" id="xfer">
      <summary>설정 옮기기 (PC ↔ 휴대폰)</summary>
      <p class="hint">관심종목, 고친 전략, 수급 탭 선택 등은 기기마다 따로 저장됩니다. 한쪽에서 [설정 코드 만들기]를 눌러 나온 코드를 카카오톡 '나와의 채팅' 등으로 보내고, 다른 기기에서 붙여 넣은 뒤 [가져오기]를 누르면 같은 설정이 됩니다.</p>
      <textarea id="xferBox" rows="3" style="width:100%;font:12px/1.4 ui-monospace,monospace" placeholder="여기에 설정 코드가 나옵니다(또는 붙여 넣으세요)"></textarea>
      <div style="display:flex;gap:8px;flex-wrap:wrap;margin-top:6px"><button class="btn" type="button" id="xferOut">설정 코드 만들기</button><button class="btn" type="button" id="xferIn">가져오기</button><span id="xferMsg" class="hint" style="align-self:center"></span></div>
    </details>
    <details class="help panel">
      <summary>내 데이터로 쓰는 법</summary>
      <ol>
        <li>KRX 정보데이터시스템(data.krx.co.kr)에 무료 회원가입합니다.</li>
        <li><code>주식검색기_설치.bat</code>을 더블클릭하고 KRX 아이디·비밀번호를 입력합니다. 파이썬은 설치하지 않아도 됩니다.</li>
        <li>바탕화면에 생긴 '오늘의 추천 종목'을 열면 평일 저녁마다 자동으로 받아 둔 데이터로 검색기가 열립니다.</li>
      </ol>
    </details>
  </aside>

  <section>
    <div class="sieve-box">
      <h2>조건별로 남는 종목 수</h2>
      <div id="sieve"></div>
    </div>
    <div class="rhead" id="results">
      <h2 id="rTitle">추천 종목</h2>
      <div class="ctl">
        <select id="sort" aria-label="정렬 기준"></select>
        <select id="topN" aria-label="표시 개수"><option>20</option><option selected>50</option><option>100</option><option value="0">전체</option></select>
        <button class="btn" id="copy" type="button">결과 복사</button>
      </div>
    </div>
    <div id="status" aria-live="polite"></div>
    <p id="chg" hidden></p>
    <div id="list"></div>
    <p class="note">이 도구는 정해진 조건에 맞는 종목을 걸러 보여 줄 뿐이며 매수·매도 권유가 아닙니다. 지표는 KRX 공시 값과 가격 이력으로 계산하며, PER·PBR·ROE는 OpenDART 키를 설정하면 시가총액 4.5조 이상 종목에 한해 최근 4개 분기 실적(금융감독원 OpenDART), 그 외는 직전 사업연도 실적(KRX) 기준이므로 실제와 차이가 있을 수 있습니다. 투자 판단과 그 결과에 대한 책임은 투자자 본인에게 있습니다. <span id="verNote"></span> <span id="pubNote"></span> <label for="file" class="flink" id="csvLink" hidden>다른 CSV 파일 불러오기</label></p>
  </section>
</div></main>
<section class="band perf" id="perf"><div class="wrap">
  <h2>과거 성과 (조건을 바꾸면 바로 다시 계산)</h2>
  <p class="hint" id="perfNote"></p>
  <div class="regbar" id="regBar" hidden></div>
  <div class="fctl pctl" id="perfCtl" hidden></div>
  <div class="pboard" id="perfBoard"></div>
  <div class="scroll" id="perfTblWrap" hidden><table class="ptbl" id="perfTbl"></table></div>
  <details class="thed qv" id="qvBox"><summary>퀀트 검증실 — 과적합 점검 · 신뢰 가드레일 · 실질 분산 · 국면별 팩터</summary><div id="qvBody"><p class="hint">여는 중…</p></div></details>
  <div class="note perfnote"><p><b>읽는 법</b> · 그림은 상위 20종목으로 주기마다 갈아탔을 때 코스피보다 <b>1년에 얼마나 더(덜) 벌었는지</b>, 표는 그날 사서 <b>20·60·120영업일 뒤 판 평균 수익률</b>입니다. 거래 비용 0.3%는 이미 뺐습니다. 전략이 잘 골랐는지는 코스피보다 <b>수익률 아래 작은 글씨의 '대형주 동일 비중'</b>과 비교하는 게 공정합니다. 과거 성과가 앞으로의 수익을 보장하지 않습니다.</p><details class="perfdet"><summary>계산 방법 자세히</summary><p>그림은 정한 주기마다 상위 20종목으로 바꿔 가며 이어서 투자했을 때(복리, 바뀐 종목만큼 거래 비용, 통과 종목이 없을 때는 코스피를 든 것으로 봄) 코스피와의 연 차이입니다. 시작일을 주기 안에서 여러 가지로 바꿔 평균했습니다. 한 달마다는 다음 영업일 시가에 사서 다음 교체 다음 날 시가에 판 것(밤사이 등락 포함)으로 계산합니다. 표(숫자 전부)는 시점마다 따로 샀을 때의 평균입니다. 계산 방법: 최근 약 5년 동안 2주(10영업일)마다 하루씩, 그날 알 수 있던 데이터로 조건을 적용해 종합 점수 상위 20종목을 골랐다고 보고, 다음 영업일 시가에 사서 20·60·120영업일째 종가에 판 수익률을 평균했습니다. 120일 후는 최근 약 6개월 시점은 아직 결과가 없어 그 이전 시점만으로 계산합니다. 매매마다 수수료·세금·체결 차이로 왕복 0.3%를 뺐습니다. '같은 기간 코스피'는 그 종목들을 들고 있던 것과 같은 기간(다음 영업일 시가 → N영업일째 종가) 코스피 지수의 평균 등락률입니다. 괄호 안 '최악'은 고른 20종목의 평균 수익률이 가장 나빴던 시점의 값입니다. 수익률 아래 작은 글씨는 같은 기간 코스피 등락률과 '대형주 동일 비중'(시가총액 5조 원 이상 보통주 전체를 같은 금액씩 산 바구니, 같은 왕복 0.3% 차감) 수익률이라 바로 비교하면 됩니다. 코스피는 삼성전자·SK하이닉스 같은 초대형주 비중이 커서, 종목을 고르는 전략이 정말 잘 고른 것인지는 대형주 동일 비중과 비교하는 편이 더 공정합니다. 표 위쪽 두 회색 줄은 같은 기간 전체 시점의 두 비교 기준 평균입니다. 수익률에 마우스를 올리면 표본 건수와 20일 승률이 보입니다. 중간에 상장폐지·거래정지된 종목은 마지막 거래 가격에 판 것으로 계산했습니다. 상승·하락 국면은 그날 코스피가 60일 이동평균 위인지 아래인지로 나눴습니다. 재무 값은 그달 첫 영업일 KRX 값(OpenDART를 쓰는 대형주는 그날까지 공시된 최근 4개 분기 실적) 기준이며, 달 중간의 액면분할·무상증자는 가격을 그달 첫날 기준으로 되돌려 맞췄습니다. 과거 성과가 앞으로의 수익을 보장하지 않습니다.</p></details></div>
</div></section>
<section class="band flow" id="flow"><div class="wrap"><div id="flowBody"></div><p class="note">외국인·기관(기관합계) 순매수는 KRX 투자자별 거래실적 기준이며 개인은 따로 보여 주지 않습니다. 종목을 누르면 종목 분석으로 갑니다(관심종목에는 분석 화면의 ☆로 넣습니다). 매수·매도 권유가 아닙니다.</p></div></section>
<section class="band watch" id="watch"><div class="wrap"><div id="watchBody"></div><p class="note">시세·순매수는 KRX 정규장 기준이며 마지막 수집 시점 값입니다(넥스트레이드 장 전·후 시세는 없음). ETF는 수집할 때 함께 받습니다. 매수·매도 권유가 아닙니다.</p></div></section>
<section class="band mac" id="mac"><div class="wrap"><div id="macBody"></div><p class="note">지수·투자자별 순매수·업종 지수는 KRX 기준이고, 시장 체력은 우선주·스팩을 뺀 전 종목으로 계산했습니다. 장중 값은 수집 시점 기준입니다. 매수·매도 권유가 아닙니다.</p></div></section>
<section class="band ana" id="ana"><div class="wrap"><div id="anaBody"></div><p class="note">관심종목 목록은 이 PC의 브라우저에 저장됩니다. 이 화면은 투자 판단을 돕는 참고 자료이며 매수·매도 권유가 아닙니다.</p></div></section>
<div id="bar"><span id="barTxt"></span><button type="button" id="barBtn">결과 보기</button></div>

<script>
{
const F=[
 ['시가총액(억)','시가총액','억원','규모·유동성'],['거래대금20일(억)','20일 평균 거래대금','억원','규모·유동성'],
 ['PER','PER','배','가치·재무'],['PBR','PBR','배','가치·재무'],['ROE','ROE','%','가치·재무'],['배당수익률','배당수익률','%','가치·재무'],['이익성장률','이익 성장률(1년 전 대비)','%','가치·재무'],['흑자전환','흑자 전환(1년 전 적자 → 지금 흑자)','b','가치·재무'],
 ['정배열','이동평균 정배열(5>20>60>120)','b','기술적'],['골든크로스5일','최근 5일 내 골든크로스(5·20일선)','b','기술적'],['20일선돌파','20일선 돌파(최근 3일)','b','기술적'],['60일선돌파','60일선 돌파(최근 3일)','b','기술적'],['120일선돌파','120일선 돌파(최근 3일)','b','기술적'],['이격도20','20일 이격도','%','기술적'],['이격도60','60일 이격도','%','기술적'],['이격도120','120일 이격도','%','기술적'],['RSI14','RSI(14)','','기술적'],['거래량배율','거래량 배율(20일 평균 대비)','배','기술적'],['52주고가대비','52주 고가 대비','%','기술적'],['52주신고가','오늘 52주 신고가','b','기술적'],['변동성60일','60일 변동성(연율)','%','기술적'],
 ['등락률','당일 등락률','%','수급·모멘텀'],['수익률1M','1개월 수익률','%','수급·모멘텀'],['수익률3M','3개월 수익률','%','수급·모멘텀'],['수익률6M','6개월 수익률','%','수급·모멘텀'],['수익률12M','12개월 수익률','%','수급·모멘텀'],
 ['외국인순매수5일(억)','외국인 순매수 5일','억원','수급·모멘텀'],['외국인순매수20일(억)','외국인 순매수 20일','억원','수급·모멘텀'],['기관순매수5일(억)','기관 순매수 5일','억원','수급·모멘텀'],['기관순매수20일(억)','기관 순매수 20일','억원','수급·모멘텀'],['수급강도20일','수급 강도(외국인+기관 20일 ÷ 시총)','%','수급·모멘텀'],
 ['공매도비중(%)','공매도 비중(최근일, 거래대금 대비)','%','공매도'],['공매도비중20일(%)','공매도 비중 20일 평균','%','공매도'],['공매도잔고비율(%)','공매도 잔고(상장주식 대비)','%','공매도'],['공매도잔고(억)','공매도 잔고 금액','억원','공매도'],['잔고변화20일(%)','공매도 잔고 20일 변화','%','공매도']
].map(([k,l,u,g])=>({k,l,u,g}));
const SHORT_KEYS=['공매도비중(%)','공매도비중20일(%)','공매도잔고비율(%)','공매도잔고(억)','잔고변화20일(%)'];
/* 공매도 자료를 받지 못한 날은 공매도 항목을 목록에서 숨긴다 */
const FA=()=>F.filter(f=>f.g!=='공매도'||D.some(o=>fin(o[f.k])));
const FM=Object.fromEntries(F.map(f=>[f.k,f]));
const WG=[['가치','value','낮은 PER·PBR, 높은 배당'],['퀄리티','quality','높은 ROE'],['모멘텀','mom','3·6개월 수익률, 52주 고가 근접'],['수급','flow','외국인·기관 순매수 강도'],['성장','growth','이익 성장률(최근 4분기 또는 연간, 1년 전 대비)']];
const P=/*PRESETS*/[{"main":1,"id":"qvm","n":"가치+모멘텀","c":[["PER",0,15],["PBR",null,1.5],["ROE",8,null],["시가총액(억)",50000,null],["수익률6M",0,null],["이격도20",null,110],["거래대금20일(억)",10,null]],"w":{"value":2,"quality":2,"mom":2,"flow":1}},{"main":1,"id":"value","n":"저평가 우량주","c":[["PER",0,12],["PBR",null,1],["ROE",8,null],["시가총액(억)",50000,null],["거래대금20일(억)",5,null]],"w":{"value":3,"quality":2,"mom":0,"flow":1}},{"main":1,"id":"div","n":"고배당","c":[["배당수익률",4,null],["PER",0,15],["시가총액(억)",50000,null],["거래대금20일(억)",3,null]],"w":{"value":3,"quality":1,"mom":0,"flow":0}},{"id":"strong","n":"강한 추세","c":[["정배열",1],["52주고가대비",90,null],["수익률6M",20,null],["RSI14",50,70],["시가총액(억)",50000,null],["거래대금20일(억)",30,null]],"w":{"value":0,"quality":0,"mom":3,"flow":2}},{"id":"early","n":"수급 유입 초기","c":[["외국인순매수5일(억)",0,null],["기관순매수5일(억)",0,null],["거래량배율",2,null],["등락률",0,5],["52주고가대비",85,null],["시가총액(억)",50000,null],["거래대금20일(억)",10,null]],"w":{"value":0,"quality":0,"mom":1,"flow":3}},{"id":"breakout","n":"이평선 돌파","c":[["20일선돌파",1],["이격도20",100,200],["등락률",0,null],["거래량배율",1.5,null],["시가총액(억)",50000,null],["거래대금20일(억)",10,null]],"w":{"value":0,"quality":0,"mom":2,"flow":2}},{"id":"trend","n":"추세 추종","c":[["정배열",1],["이격도20",100,112],["RSI14",50,70],["수익률3M",10,null],["52주고가대비",85,null],["시가총액(억)",50000,null],["거래대금20일(억)",10,null]],"w":{"value":0,"quality":1,"mom":3,"flow":1}},{"id":"break","n":"거래량 돌파","c":[["거래량배율",3,null],["등락률",3,null],["52주고가대비",90,null],["시가총액(억)",50000,null],["거래대금20일(억)",10,null]],"w":{"value":0,"quality":0,"mom":2,"flow":2}},{"id":"rebound","n":"과매도 반등","c":[["RSI14",null,30],["PBR",null,1.5],["ROE",5,null],["시가총액(억)",50000,null]],"w":{"value":2,"quality":2,"mom":0,"flow":1}},{"id":"flow","n":"외국인·기관 동반 매수","c":[["외국인순매수20일(억)",0,null],["기관순매수20일(억)",0,null],["수급강도20일",0.5,null],["이격도20",null,110],["시가총액(억)",50000,null]],"w":{"value":1,"quality":0,"mom":1,"flow":3}},{"id":"garp","n":"저PER 고성장","c":[["PER",0,15],["이익성장률",20,null],["ROE",8,null],["시가총액(억)",50000,null],["거래대금20일(억)",10,null]],"w":{"value":2,"quality":1,"mom":1,"flow":0,"growth":3}},{"id":"mix","n":"퀀트 복합","c":[["PER",0,15],["PBR",null,1.5],["ROE",5,null],["수익률6M",0,null],["수급강도20일",0,null],["시가총액(억)",50000,null]],"w":{"value":2,"quality":1,"mom":2,"flow":1}}]/*PRESETS*/;
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const fin=v=>typeof v==='number'&&isFinite(v);
const nf=(v,d=1)=>fin(v)?v.toLocaleString('ko-KR',{maximumFractionDigits:d,minimumFractionDigits:0}):'–';
const eok=v=>!fin(v)?'–':Math.abs(v)>=10000?nf(v/10000,1)+'조':nf(v,0)+'억';
function fv(k,v){const f=FM[k];if(!f)return nf(v);if(f.u==='b')return v===1?'예':v===0?'아니오':'–';if(f.u==='억원')return eok(v);return nf(v,k==='거래량배율'||k==='PBR'?2:1)+(f.u==='배'?'배':f.u==='%'?'%':'')}
let S={preset:'value',conds:[],w:{},mkt:'',exPref:true,exSpac:true,exLoss:false,sort:'score',topN:'50',view:'one',watch:'',wl:[],custom:{},base:'',autoReload:true,sugDone:{}};
let D=[],cols=new Set(),isSample=true,srcName='',baseDay='';
const EP=p=>S.custom&&S.custom[p.id]?{...p,c:S.custom[p.id].c,w:S.custom[p.id].w,mod:1}:p;
const toConds=c=>c.map(([k,a,b])=>FM[k].u==='b'?{k,v:a}:{k,min:a,max:b});
function applyPreset(id){const p=EP(P.find(x=>x.id===id));S.preset=id;S.base=id;S.conds=toConds(p.c);S.w={...p.w}}
try{const s=JSON.parse(localStorage.getItem('krxScreener')||'null');if(s&&Array.isArray(s.conds))S={...S,...s};else applyPreset('value')}catch(e){applyPreset('value')}
/* v1.26: '월간 추천'이 따로 탭이 됐다. 예전 '조건 검색' 첫 화면(월간 추천 + 접힌 조건)은 한 번만 월간 추천 탭으로 옮기고, '자세히 보기' 값은 버린다 */
if(S.ui!==2){if(!S.view||S.view==='scr')S.view='one';S.ui=2;delete S.detail}
const save=()=>{try{localStorage.setItem('krxScreener',JSON.stringify(S))}catch(e){}};

/* ---------- sample data: fictional tickers, indicators computed from simulated prices ---------- */
function makeSample(){
 let seed=20261127;const r=()=>(seed=seed*16807%2147483647)/2147483647;const g=()=>{let u=0;for(let i=0;i<6;i++)u+=r();return u-3};
 const pre=['알파','베타','감마','델타','시그마','오메가','제타','카파','람다','타우','세타','에타'],suf=['전자','반도체','화학','바이오','제약','건설','증권','식품','에너지','소재','기계','중공업','통신','게임','유통','부품','홀딩스','엔터'];
 const out=[];
 for(let i=0;i<190;i++){
  const name=i%47===13?pre[i%12]+'스팩'+(i%9+1)+'호':pre[i%12]+suf[(i*7+Math.floor(i/12))%18]+(i%41===5?'우':'');
  const code='S'+String(10000+i*37).slice(-5)+(name.endsWith('우')?'5':'');
  const vol=.01+r()*.02,drift=g()*.0015,n=260;let p=3000+r()*120000;const c=[],v=[];const base=1e5+r()*2e6;
  for(let t=0;t<n;t++){p*=Math.exp(drift+vol*g()*1.2);c.push(Math.round(p));v.push(base*(.5+r()))}
  if(r()<.08){v[n-1]*=3+r()*4;c[n-1]=Math.round(c[n-2]*(1.03+r()*.12))}
  const last=c[n-1],ma=w=>c.slice(-w).reduce((a,b)=>a+b,0)/w,m5=ma(5),m20=ma(20),m60=ma(60),m120=ma(120);
  let up=0,dn=0;for(let t=1;t<n;t++){const d=c[t]-c[t-1];up=up+(Math.max(d,0)-up)/14;dn=dn+(Math.max(-d,0)-dn)/14}
  const m5s=t=>c.slice(t-4,t+1).reduce((a,b)=>a+b,0)/5,m20s=t=>c.slice(t-19,t+1).reduce((a,b)=>a+b,0)/20;
  let gc=0;if(m5s(n-1)>m20s(n-1))for(let t=n-6;t<n-1;t++)if(m5s(t)<=m20s(t))gc=1;
  const mAt=(w,t)=>c.slice(t-w+1,t+1).reduce((x,y)=>x+y,0)/w;
  const cr=w=>(c[n-1]>mAt(w,n-1)&&[1,2,3].some(k=>c[n-k]>mAt(w,n-k)&&c[n-k-1]<=mAt(w,n-k-1)))?1:0;
  const hi=Math.max(...c.slice(-250))*1.01,v20=v.slice(-21,-1).reduce((a,b)=>a+b,0)/20,ret=d=>(last/c[n-1-d]-1)*100;
  const rets=[];for(let t=n-60;t<n;t++)rets.push(c[t]/c[t-1]-1);const mu=rets.reduce((a,b)=>a+b,0)/60;
  const cap=Math.exp(6+r()*6.5),per=r()<.16?NaN:Math.exp(1.6+g()*.55+.6),pbr=Math.exp(-.2+g()*.6),div=r()<.25?0:Math.max(0,2+g()*2.6);
  const f20=g()*cap*.006+ret(60)*cap*.00008,i20=g()*cap*.005;
  out.push({'기준일':'20261127','종목코드':code,'종목명':name,'시장':r()<.45?'KOSPI':'KOSDAQ','종가':last,'등락률':(last/c[n-2]-1)*100,'시가총액(억)':cap,'거래대금20일(억)':cap*(.002+r()*.012),
   'PER':per,'PBR':pbr,'ROE':fin(per)?pbr/per*100:-(r()*15),'배당수익률':div,'이익성장률':g()*25+8,'흑자전환':+(r()<.05),'MA5':m5,'MA20':m20,'MA60':m60,'MA120':m120,'정배열':+(m5>m20&&m20>m60&&m60>m120),'골든크로스5일':gc,'20일선돌파':cr(20),'60일선돌파':cr(60),'120일선돌파':cr(120),'이격도20':last/m20*100,'이격도60':last/m60*100,'이격도120':last/m120*100,
   'RSI14':dn>0?100-100/(1+up/dn):100,'거래량배율':v[n-1]/v20,'52주고가대비':last/hi*100,'52주신고가':+(last*1.01>=hi*.999),'수익률1M':ret(20),'수익률3M':ret(60),'수익률6M':ret(120),'수익률12M':ret(245),
   '변동성60일':Math.sqrt(rets.reduce((a,b)=>a+(b-mu)**2,0)/59*252)*100,'외국인순매수5일(억)':f20*(.2+r()*.3),'외국인순매수20일(억)':f20,'기관순매수5일(억)':i20*(.2+r()*.3),'기관순매수20일(억)':i20,
   '수급강도20일':(f20+i20)/cap*100,'우선주':+name.endsWith('우'),'스팩':+name.includes('스팩'),'최근종가':c.slice(-60)});
 }
 return out;
}

/* ---------- CSV ---------- */
function parseCSV(t){const rows=[];let row=[],f='',q=false;for(let i=0;i<t.length;i++){const ch=t[i];if(q){if(ch==='"'){if(t[i+1]==='"'){f+='"';i++}else q=false}else f+=ch}else if(ch==='"')q=true;else if(ch===','){row.push(f);f=''}else if(ch==='\n'||ch==='\r'){if(ch==='\r'&&t[i+1]==='\n')i++;row.push(f);rows.push(row);row=[];f=''}else f+=ch}if(f||row.length){row.push(f);rows.push(row)}return rows.filter(r=>r.length>1||r[0])}
function loadCSV(buf,name){
 let txt;try{txt=new TextDecoder('utf-8',{fatal:true}).decode(buf)}catch(e){txt=new TextDecoder('euc-kr').decode(buf)}
 loadText(txt,name);renderPicker();
}
function loadText(txt,name){
 const rows=parseCSV(txt.replace(/^﻿/,''));if(rows.length<2)throw new Error('행이 없습니다');
 const h=rows[0].map(s=>s.trim());if(!h.includes('종목코드')||!h.includes('종목명'))throw new Error('종목코드·종목명 열이 없습니다');
 const txtCols=new Set(['기준일','종목코드','종목명','시장','최근종가','재무기준']);
 D=rows.slice(1).map(r=>{const o={};h.forEach((k,i)=>{const v=(r[i]??'').trim();if(k==='종목코드')o[k]=v.padStart(6,'0');else if(k==='최근종가')o[k]=v?v.split('|').map(Number):[];else if(txtCols.has(k))o[k]=v;else o[k]=v===''?NaN:Number(v)});return o});
 cols=new Set(h);isSample=false;srcName=name;baseDay=D[0]['기준일']||'';
}
function useSample(){D=makeSample();cols=new Set(Object.keys(D[0]));isSample=true;baseDay='20261127'}

/* ---------- filter & score ---------- */
const condTxt=c=>{const f=FM[c.k];if(f.u==='b')return f.l+(c.v?'':' 아님');const u=f.u==='억원'?'억':f.u;const a=fin(c.min)?nf(c.min,2):'',b=fin(c.max)?nf(c.max,2):'';return f.l+' '+(a&&b?a+'~'+b+u:a?a+u+' 이상':b?b+u+' 이하':'(제한 없음)')};
const pass=(o,c)=>{const v=o[c.k];if(!fin(v))return false;if(FM[c.k].u==='b')return v===c.v;return(!fin(c.min)||v>=c.min)&&(!fin(c.max)||v<=c.max)};
function pctRank(arr,key,asc){const vals=arr.map(o=>o[key]);const ok=vals.map((v,i)=>[v,i]).filter(x=>fin(x[0])).sort((a,b)=>asc?a[0]-b[0]:b[0]-a[0]);const out=new Array(arr.length).fill(0);const n=ok.length;ok.forEach(([,i],j)=>{out[i]=n>1?1-j/(n-1):1});return out}
function score(arr){scoreW(arr,S.w)}
function scoreW(arr,W){
 const g={value:[pctRank(arr,'PER',1),pctRank(arr,'PBR',1),pctRank(arr,'배당수익률',0)],quality:[pctRank(arr,'ROE',0)],mom:[pctRank(arr,'수익률6M',0),pctRank(arr,'수익률3M',0),pctRank(arr,'52주고가대비',0)],flow:[pctRank(arr,'수급강도20일',0)],growth:[pctRank(arr,'이익성장률',0)]};
 const tw=WG.reduce((a,[, k])=>a+(+W[k]||0),0)||1;
 arr.forEach((o,i)=>{let s=0;for(const[,k]of WG){const l=g[k];s+=(+W[k]||0)*l.reduce((a,x)=>a+x[i],0)/l.length}o._s=s/tw*100});
}
function run(){
 let u=D.filter(o=>(!S.mkt||o['시장']===S.mkt)&&!(S.exPref&&o['우선주']===1)&&!(S.exSpac&&o['스팩']===1)&&!(S.exLoss&&!fin(o['PER'])));
 const steps=[{l:(S.mkt||'전체')+' 대상',n:u.length}];let cur=u;
 const active=S.conds.filter(c=>cols.has(c.k)&&(FM[c.k].u==='b'||fin(c.min)||fin(c.max)));
 for(const c of active){cur=cur.filter(o=>pass(o,c));steps.push({l:condTxt(c),n:cur.length})}
 score(cur);
 const key=S.sort;cur.sort(key==='score'?(a,b)=>b._s-a._s:(a,b)=>{const x=a[key],y=b[key];return(fin(y)?y:-Infinity)-(fin(x)?x:-Infinity)});
 return{universe:u.length,steps,res:cur,active};
}

/* ---------- render ---------- */
function renderPresets(){
 const others=P.filter(p=>!p.main),inOther=others.some(p=>p.id===S.preset);
 $('presets').innerHTML=P.filter(p=>p.main).map(p=>`<button class="chip" type="button" data-p="${p.id}" aria-pressed="${S.preset===p.id}">${p.n}${EP(p).mod?'*':''}</button>`).join('')
  +`<select class="more${inOther?' on':''}" id="morePreset" aria-label="다른 전략"><option value="">다른 전략</option>${others.map(p=>`<option value="${p.id}"${S.preset===p.id?' selected':''}>${p.n}${EP(p).mod?'*':''}</option>`).join('')}</select>`
  +(S.preset?'':`<span class="note2">직접 설정 중</span>`);
}
function renderConds(){
 $('conds').innerHTML=S.conds.map((c,i)=>{const f=FM[c.k],miss=!cols.has(c.k);const u=f.u==='억원'?'억':f.u;
  const ctl=f.u==='b'?`<select data-i="${i}" data-f="v" aria-label="${f.l}"><option value="1"${c.v===1?' selected':''}>예</option><option value="0"${c.v===0?' selected':''}>아니오</option></select>`
   :`<span class="rng"><input type="number" step="any" inputmode="decimal" data-i="${i}" data-f="min" value="${fin(c.min)?c.min:''}" aria-label="${f.l} 최소" placeholder="최소">~<input type="number" step="any" inputmode="decimal" data-i="${i}" data-f="max" value="${fin(c.max)?c.max:''}" aria-label="${f.l} 최대" placeholder="최대">${u}</span>`;
  return`<div class="cond${miss?' miss':''}"><div class="nm">${f.l}<small>${miss?'불러온 파일에 이 열이 없어 건너뜁니다':f.g}</small></div>${ctl}<button class="x" type="button" data-del="${i}" aria-label="${f.l} 조건 삭제">×</button></div>`}).join('')||'<p class="hint">조건이 없습니다. 아래에서 지표를 추가하세요.</p>';
}
function renderStatic(){
 renderPicker();
 $('weights').innerHTML=WG.map(([n,k,d])=>`<label class="w" title="${d}"><span>${n}</span><input type="range" min="0" max="5" step="1" id="w_${k}" data-w="${k}"><output id="o_${k}"></output></label>`).join('');
}
function renderPicker(){
 const FL=FA(),groups=[...new Set(FL.map(f=>f.g))];
 $('addSel').innerHTML=groups.map(g=>`<optgroup label="${g}">${FL.filter(f=>f.g===g).map(f=>`<option value="${f.k}">${f.l}</option>`).join('')}</optgroup>`).join('');
 $('sort').innerHTML=`<option value="score">종합 점수순</option>`+FL.filter(f=>f.u!=='b').map(f=>`<option value="${f.k}">${f.l} 높은순</option>`).join('');
 if($('sort')&&S.sort)$('sort').value=S.sort;
}
function syncInputs(){
 $('mkt').value=S.mkt;$('exPref').checked=S.exPref;$('exSpac').checked=S.exSpac;$('exLoss').checked=S.exLoss;$('sort').value=S.sort;$('topN').value=S.topN;
 for(const[,k]of WG){$('w_'+k).value=S.w[k]||0;$('o_'+k).textContent=S.w[k]||0}
}
/* 오늘의 봉: 전일 종가 기준, 화면 목록에서 가장 크게 움직인 종목이 꽉 차게(최소 ±3%) 그린다. 빨강=종가가 시가 이상, 파랑=시가보다 낮음 */
let CR=0.1;
function candleScale(rows){let m=0.03;for(const o of rows){const pv=o['종가']/(1+o['등락률']/100);if(fin(pv)&&pv>0)for(const k of['고가','저가']){const v=o[k];if(fin(v)&&v>0)m=Math.max(m,Math.abs(v/pv-1))}}CR=Math.min(m,0.3)}
/* 종목 분석이 길어(휴대폰 9천 px) 맨 위에 '바로 가기'를 둔다: 제목(h3)마다 단추, 누르면 그 자리로(주소의 #은 바꾸지 않음) */
function renderAna(){renderAna0();anaNav()}
function anaNav(){const b=$('anaBody');if(!b)return;b.querySelectorAll('.anav').forEach(e=>e.remove());
 const hs=[...b.querySelectorAll('h3')].filter(h=>!h.closest('details:not([open])'));if(hs.length<3)return;
 const nav=document.createElement('nav');nav.className='anav';nav.setAttribute('aria-label','종목 분석 안에서 바로 가기');
 hs.forEach((h,i)=>{if(!h.id)h.id='ans'+i;const b2=document.createElement('button');b2.type='button';b2.dataset.anav=h.id;
  b2.textContent=(h.firstChild&&h.firstChild.nodeType===3?h.firstChild.textContent:h.textContent).replace(/\s*[(（].*$/,'').trim()||h.textContent.trim();nav.appendChild(b2)});
 const g=b.querySelector('.mgrid');if(g)g.after(nav);else b.prepend(nav)}
document.addEventListener('click',e=>{const a=e.target.closest('[data-anav]');if(!a)return;const h=document.getElementById(a.dataset.anav);if(h)h.scrollIntoView({behavior:matchMedia('(prefers-reduced-motion: reduce)').matches?'auto':'smooth',block:'start'})});
function candle(o,H=26){
 const op=o['시가'],hi=o['고가'],lo=o['저가'],cl=o['종가'],ch=o['등락률'];
 if(![op,hi,lo,cl,ch].every(fin)||op<=0||hi<=0||lo<=0)return'';
 const pv=cl/(1+ch/100),R=CR,W=9,y=p=>Math.max(1,Math.min(H-1,H/2-(p/pv-1)/R*(H/2-1))),up=cl>=op,c=up?'var(--up)':'var(--dn)';
 const t1=y(Math.max(op,cl)),t2=y(Math.min(op,cl));
 return`<svg class="cdl" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" aria-label="오늘 봉"><title>오늘 봉(가운데 눈금이 전날 종가) · 시가 ${nf(op,0)} · 고가 ${nf(hi,0)} · 저가 ${nf(lo,0)} · 종가 ${nf(cl,0)}</title><rect x="0" y="0" width="${W}" height="${H}" rx="2" fill="var(--soft)"/><line x1="0" x2="${W}" y1="${H/2}" y2="${H/2}" stroke="var(--rule)" stroke-width="1"/><line x1="${W/2}" x2="${W/2}" y1="${y(hi)}" y2="${y(lo)}" stroke="${c}" stroke-width="1"/><rect x="1" y="${t1}" width="${W-2}" height="${Math.max(1,t2-t1)}" fill="${c}"/></svg>`;
}
function spark(a){if(!a||a.length<2)return'<svg class="spark"></svg>';const mn=Math.min(...a),mx=Math.max(...a),W=92,H=30;const pts=a.map((v,i)=>`${(i/(a.length-1)*W).toFixed(1)},${(H-2-(v-mn)/((mx-mn)||1)*(H-4)).toFixed(1)}`).join(' ');return`<svg class="spark" viewBox="0 0 ${W} ${H}" preserveAspectRatio="none" aria-hidden="true"><polyline points="${pts}" fill="none" stroke="${a[a.length-1]>=a[0]?'var(--up)':'var(--dn)'}" stroke-width="1.5" vector-effect="non-scaling-stroke"/></svg>`}
let last={res:[]},OPENROWS=new Set();
function render(){try{renderToday()}catch(e){console.error(e)}
 const R=run();last=R;const n=R.res.length;
 const mx=Math.max(1,R.steps[0].n);
 $('sieve').innerHTML=R.steps.map((s,i)=>`<div class="sv${i===R.steps.length-1?' last':''}"><span class="l" title="${esc(s.l)}">${esc(s.l)}</span><span class="bar"><i style="width:${Math.max(s.n?0.6:0,s.n/mx*100)}%"></i></span><span class="n">${nf(s.n,0)}</span></div>`).join('');
 $('finding').innerHTML=R.active.length?`조건 ${R.active.length}개를 모두 통과한 종목은 <b>${nf(R.universe,0)}개 중 ${nf(n,0)}개</b>입니다.`:`조건이 없어 대상 <b>${nf(R.universe,0)}개</b> 종목을 모두 보여 줍니다.`;
 renderStat();renderMkt();
 condTgLabel(R);
 $('rTitle').textContent=`추천 종목 ${nf(n,0)}개`;$('barTxt').textContent=`통과 ${nf(n,0)}종목`;requestAnimationFrame(barMode);
 RI=recentInfo(R);renderChg(R);
 const shown=+S.topN?R.res.slice(0,+S.topN):R.res;candleScale(shown);
 const keys=[...new Set(R.active.map(c=>c.k).concat(['PER','PBR','RSI14']))].filter(k=>cols.has(k)).slice(0,5);
 OPENROWS=new Set([...document.querySelectorAll('#list .row.open')].map(r=>r.dataset.c));
 $('list').innerHTML=shown.length?shown.map((o,i)=>{const ch=o['등락률'];const cl=ch>0?'up':ch<0?'dn':'';
  const real=/^[0-9A-Z]{6}$/.test(o['종목코드'])&&!isSample;
  return`<div class="row${OPENROWS.has(o['종목코드'])?' open':''}" data-i="${i}" data-c="${esc(o['종목코드'])}"><span class="rk">${i+1}</span><span class="nm2">${candle(o,30)}<span class="nmx"><b>${esc(o['종목명'])}${rTag(o['종목코드'])}</b><span>${esc(o['종목코드'])} · ${esc(o['시장'])}</span></span></span>${spark(o['최근종가'])}<span class="px">${nf(o['종가'],0)}원<small class="${cl}">${fin(ch)?(ch>0?'▲':ch<0?'▼':'')+nf(Math.abs(ch),2)+'%':'–'}</small></span><span class="kv">${keys.map(k=>`<span>${esc(FM[k]?FM[k].l.replace(/\(.*\)/,''):k)} <b>${esc(fv(k,o[k]))}</b></span>`).join('')}</span><span class="sc"><span>${nf(o._s,0)}점</span><i><em style="width:${o._s.toFixed(0)}%"></em></i></span>
  <div class="det"><div class="dg">${F.filter(f=>cols.has(f.k)).map(f=>`<div><span>${esc(f.l.replace(/\(.*\)/,''))}</span><b>${esc(fv(f.k,o[f.k]))}</b></div>`).join('')}</div>${real?`<a href="https://finance.naver.com/item/main.naver?code=${esc(o['종목코드'])}" target="_blank" rel="noopener">네이버 증권에서 보기</a>`:''}${real&&(DAILY||(EXT&&EXT.daily))?`<button class="btn" type="button" data-ana="${esc(o['종목코드'])}">분석 보기</button>`:''}${DAILY||(EXT&&EXT.daily)?`<button class="btn addw" type="button" data-addw="${esc(o['종목코드'])}">${S.wl.includes(o['종목코드'])?'관심종목에 추가됨':'관심종목 추가'}</button>`:''}</div></div>`}).join('')
  :`<p class="empty">조건을 모두 만족하는 종목이 없습니다. 위 막대에서 종목 수가 크게 줄어드는 조건을 완화해 보세요.</p>`;
 renderPresets();renderSaveBar();renderWl();save();schedulePerf();
}
/* ---------- 신규 편입·이탈·연속 일수 (최근 10영업일) ---------- */
let RI=null;
const dd=x=>String(x).replace(/\d{4}(\d{2})(\d{2})/,'$1.$2');
function prevIdx(X){const ds=X.meta.dates;let l=ds.length-1;if(ds[l]===baseDay)l--;return l}
function usable(X,c){return FM[c.k]&&(FM[c.k].u==='b'?X.meta.bits.includes(c.k):!!X.f[c.k])}
function recentInfo(R){
 if(!RH||isSample||!R.active.length)return null;const X=RH,last=prevIdx(X);if(last<0)return null;
 const tests=hTests(X,R.active),streak=new Map(),today=new Set();
 for(const o of R.res){const c=o['종목코드'];today.add(c);const m=X.ix.get(c);let s=1;if(m!==undefined)for(let n=last;n>=0;n--){if(hPass(X,m,n,tests,S))s++;else break}streak.set(c,s)}
 const dropped=[];for(let m=0;m<X.M;m++)if(!today.has(X.meta.codes[m])&&hPass(X,m,last,tests,S))dropped.push(X.meta.names[m]||X.meta.codes[m]);
 return{streak,dropped,prev:X.meta.dates[last],full:last+2};
}
function rTag(code){if(!RI)return'';const s=RI.streak.get(code);if(!s)return'';return s===1?'<i class="ntag new">신규</i>':`<i class="ntag">${s>=RI.full?s+'일+':s+'일째'}</i>`}
function renderChg(R){const el=$('chg');if(!el)return;if(!RI){el.hidden=true;return}
 let nNew=0;RI.streak.forEach(s=>{if(s===1)nNew++});const dr=RI.dropped;
 el.innerHTML=`${dd(RI.prev)}보다 새로 들어온 종목 <b>${nNew}개</b> · 빠진 종목 <b>${dr.length}개</b>`+(dr.length?` <details><summary>빠진 종목 보기</summary> ${esc(dr.slice(0,60).join(', '))}${dr.length>60?' 외':''}</details>`:'')+` <span title="이름 옆 '신규'는 오늘 처음 조건을 통과한 종목, 'N일째'는 N영업일 연속 통과한 종목입니다(최근 ${RI.full}영업일 기준).">ⓘ</span>`;
 el.hidden=false}
function wlChanges(o){const X=RH;if(!X||isSample||!o)return[];const last=prevIdx(X);if(last<0)return[];const m=X.ix.get(o['종목코드']),out=[];
 for(const p of P){const cs=toConds(EP(p).c).filter(c=>(FM[c.k].u==='b'||fin(c.min)||fin(c.max))&&usable(X,c)&&cols.has(c.k));if(!cs.length)continue;
  const now=cs.every(c=>pass(o,c)),was=m!==undefined&&hPass(X,m,last,hTests(X,cs),null);if(now!==was)out.push({n:p.n,on:now})}
 return out}
function renderWl(){
 const box=$('wlBox'),outer=$('wlOuter');if(!box)return;const off=()=>{box.innerHTML='';outer.hidden=true};
 if(!RH||isSample||!S.wl.length)return off();const X=RH,last=prevIdx(X);if(last<0)return off();
 const items=[];
 for(const code of S.wl){const o=D.find(r=>r['종목코드']===code);if(!o)continue;const m=X.ix.get(code),ch=[];
  for(const x of wlChanges(o))ch.push(x.on?`<span class="up">'${esc(x.n)}' 새로 통과</span>`:`<span class="dn">'${esc(x.n)}' 조건에서 벗어남</span>`)
  if(ch.length)items.push(`<li><b>${esc(o['종목명'])}</b>: ${ch.join(' · ')}</li>`)}
 if(!items.length)return off();
 box.innerHTML=`<div class="wlx"><b class="t">관심종목 변화 (${dd(X.meta.dates[last])} 대비)</b><ul>${items.join('')}</ul></div>`;outer.hidden=false;
}
/* 인터넷용 큰 데이터(과거 성과 hist 약 13MB, 일별 시세 daily 약 9MB, 최근 recent 약 1MB)는 필요한 화면을 열 때만 받는다.
   월간 추천만 보는 휴대폰은 페이지(약 0.8MB)만 받는다. 조건 검색은 결과에 쓰는 recent만 바로 받고, 과거 성과(hist·daily)는
   그 칸 가까이 내려갔을 때 받는다. 받은 파일은 하루 한 번만 바뀌어 브라우저가 다시 쓰지 않는다. */
const EXTP={};let PIO=null;
function perfSoon(){if(EXTP.hist||PIO)return;const el=$('perf');
 if(!el||!('IntersectionObserver' in window)){needExt('all');return}
 PIO=new IntersectionObserver(es=>{if(!es.some(x=>x.isIntersecting))return;PIO.disconnect();PIO=null;needExt('all')},{rootMargin:'0px 0px 1500px 0px'});PIO.observe(el)}
function needExt(what){
 if(!EXT)return;
 const want=new Set();
 if(what==='all'){want.add('hist');want.add('daily');want.add('recent')}
 else if(what==='scr'){want.add('recent');perfSoon()}
 else if(what==='ana'||what==='watch'){want.add('hist');want.add('daily')}
 else if(what==='flow'||what==='mac')want.add('daily');
 const get=async u=>{const r=await fetch(u);if(!r.ok)throw new Error(r.status);if(LK&&LKEY&&/\.enc$/.test(u))return JSON.parse(await lkOpen(LKEY,await r.arrayBuffer()));return r.json()};
 for(const k of want){if(EXTP[k])continue;
  if(!EXT[k]){if(k==='hist'){EXTP[k]=true;initPerf()}continue}
  if(k==='hist'&&$('perfNote'))$('perfNote').textContent='과거 데이터를 받는 중입니다(약 13MB, 하루 한 번)…';
  EXTP[k]=get(EXT[k]).then(async j=>{if(k==='hist'){HIST=j;await initPerf()}else if(k==='daily'){DAILY=j;await initDaily()}else{RECENT=j;await initRecent()}render()})
   .catch(e=>{EXTP[k]=null;if(k==='hist'&&$('perfNote'))$('perfNote').textContent='과거 데이터를 받지 못했습니다. 잠시 뒤 새로 고침해 주세요.'})}
}
async function initRecent(){if(!RECENT)return;try{RH=await unpack(RECENT)}catch(e){return}render()}
function full(){renderConds();syncInputs();render()}

/* ---------- events ---------- */
const custom=()=>{S.preset=''};
$('presets').addEventListener('click',e=>{const b=e.target.closest('[data-p]');if(!b)return;applyPreset(b.dataset.p);full()});
$('presets').addEventListener('change',e=>{if(e.target.id!=='morePreset'||!e.target.value)return;applyPreset(e.target.value);full()});
$('conds').addEventListener('input',e=>{const t=e.target,i=+t.dataset.i;if(!t.dataset.f)return;const c=S.conds[i];c[t.dataset.f]=t.dataset.f==='v'?+t.value:(t.value===''?null:+t.value);custom();render()});
$('conds').addEventListener('click',e=>{const b=e.target.closest('[data-del]');if(!b)return;S.conds.splice(+b.dataset.del,1);custom();full()});
$('addBtn').addEventListener('click',()=>{const k=$('addSel').value;S.conds.push(FM[k].u==='b'?{k,v:1}:{k,min:null,max:null});custom();full();const ins=$('conds').querySelectorAll('input,select');ins[ins.length-1]?.focus()});
$('weights').addEventListener('input',e=>{const k=e.target.dataset.w;if(!k)return;S.w[k]=+e.target.value;$('o_'+k).textContent=e.target.value;custom();render()});
['mkt','sort','topN'].forEach(id=>$(id).addEventListener('change',e=>{S[id]=e.target.value;render()}));
['exPref','exSpac','exLoss'].forEach(id=>$(id).addEventListener('change',e=>{S[id]=e.target.checked;render()}));
$('list').addEventListener('click',e=>{if(e.target.closest('a,.det'))return;const r=e.target.closest('.row');if(r)r.classList.toggle('open')});
/* 휴대폰 아래 띠의 단추: 결과를 보고 있으면 '조건 고치기'(목록 끝의 조건으로 바로), 조건을 보고 있으면 '결과 보기' */
function barMode(){const tg=$('condTg'),b=$('barBtn');if(!tg||!b)return;const toCond=tg.getBoundingClientRect().top>innerHeight-70;
 if(b.dataset.m!==(toCond?'c':'r')){b.dataset.m=toCond?'c':'r';b.textContent=toCond?'조건 고치기':'결과 보기'}}
let barRaf=0;addEventListener('scroll',()=>{if(!barRaf)barRaf=requestAnimationFrame(()=>{barRaf=0;barMode()})},{passive:true});addEventListener('resize',barMode);
$('barBtn').addEventListener('click',()=>{const sm=matchMedia('(prefers-reduced-motion: reduce)').matches?'auto':'smooth';
 if($('barBtn').dataset.m==='c'){if(!S.condOpen)$('condTg').click();$('condTg').scrollIntoView({behavior:sm,block:'start'})}else $('results').scrollIntoView({behavior:sm})});
$('copy').addEventListener('click',async()=>{const ks=['종목코드','종목명','시장','종가','등락률',...new Set(last.active.map(c=>c.k)),'PER','PBR','ROE','RSI14'].filter((k,i,a)=>a.indexOf(k)===i&&cols.has(k));
 const lines=[['순위',...ks,'점수'].join('\t'),...last.res.map((o,i)=>[i+1,...ks.map(k=>fin(o[k])?+o[k].toFixed(2):o[k]??''),o._s.toFixed(1)].join('\t'))];
 try{await navigator.clipboard.writeText(lines.join('\n'));$('status').textContent=`${last.res.length}개 종목을 표 형태로 복사했습니다. 엑셀이나 시트에 붙여 넣으세요.`}catch(err){$('status').textContent='이 화면에서는 복사가 막혀 있습니다.'}});
async function readFile(f){if(!f)return;try{loadCSV(await f.arrayBuffer(),f.name);$('status').textContent=`${f.name}에서 ${nf(D.length,0)}종목을 불러왔습니다.`;full()}catch(err){$('status').textContent='파일을 읽지 못했습니다: '+err.message}}
$('file').addEventListener('change',e=>readFile(e.target.files[0]));
document.addEventListener('dragover',e=>{e.preventDefault();document.body.classList.add('drop')});
document.addEventListener('dragleave',e=>{if(!e.relatedTarget)document.body.classList.remove('drop')});
document.addEventListener('drop',e=>{e.preventDefault();document.body.classList.remove('drop');readFile(e.dataTransfer.files[0])});

let EMB=/*__EMBED__*/"";const EMB_NAME=/*__NAME__*/"";
const LK=/*LK*/null/*LK*/;  // 인터넷용 페이지에 암호가 걸려 있으면 {salt, iter}: 데이터(EMB·PERF·SUG·데이터 파일)는 잠긴 글자이고 암호로 푼다
const VER=/*__VERSION__*/"",ASOF=/*AS*//*__ASOF__*/""/*AS*/;
let HIST=/*HX*//*__HIST__*/null/*HX*/,RECENT=/*RX*//*__RECENT__*/null/*RX*/;
const EXT=/*EX*/null/*EX*/;  // 인터넷용: 큰 데이터를 따로 떼어 둔 파일(하루 한 번만 바뀌어 휴대폰이 다시 받지 않음)
const FAIL=/*F*/null/*F*/;
const PUBLIC=/*PB*/false/*PB*/,PUB=/*PU*/null/*PU*/,NOTICE=/*NT*/null/*NT*/;
const COST=0.3;  // 왕복 거래 비용(%)
let H=null,RH=null,PP=null,PPR=null,perfTimer=0;
function pfmt(v,n){if(v===null||v===undefined||!isFinite(v))return'<span class="pempty">–</span>';const c=v>0?'up':v<0?'dn':'';return`<span class="${c}">${v>0?'+':''}${nf(v,2)}%</span>`+(n!==undefined?`<small>${nf(n,0)}건</small>`:'')}
async function loadHist(){H=await unpack(HIST)}
async function unpack(META){
 const bin=Uint8Array.from(atob(META.blob),c=>c.charCodeAt(0));
 const buf=await new Response(new Blob([bin]).stream().pipeThrough(new DecompressionStream('gzip'))).arrayBuffer();
 const N=META.dates.length,M=META.codes.length,L=N*M;let off=0;const f={};
 for(const[k,enc,sc]of META.fields){const q=new Int16Array(buf,off,L);off+=L*2;const o=new Float32Array(L);
  for(let i=0;i<L;i++){const v=q[i];o[i]=v===-32768?NaN:enc==='lin'?v/sc:enc==='log'?Math.pow(10,v/1000):Math.sign(v)*(Math.pow(10,Math.abs(v)/1000)-1)}
  f[k]=o}
 return{N,M,f,bits:new Uint8Array(buf,off,L),pref:META.codes.map(c=>c.slice(-1)!=='0'),spac:META.names.map(n=>n.includes('스팩')),meta:META,ix:new Map(META.codes.map((c,i)=>[c,i]))};
}
/* 조건 검사(압축 패널용). X=unpack 결과 */
function hTests(X,conds){return conds.filter(c=>FM[c.k]&&(FM[c.k].u==='b'||fin(c.min)||fin(c.max))).map(c=>FM[c.k].u==='b'?{b:X.meta.bits.indexOf(c.k),v:c.v}:{a:X.f[c.k],min:fin(c.min)?c.min:-Infinity,max:fin(c.max)?c.max:Infinity}).filter(t=>t.a||t.b>=0)}
function hPass(X,m,n,tests,opt){const i=m*X.N+n;if(isNaN(X.f['등락률'][i]))return false;
 if(opt){if(opt.mkt&&X.meta.mkts[m]!==opt.mkt)return false;if(opt.exPref&&X.pref[m])return false;if(opt.exSpac&&X.spac[m])return false;if(opt.exLoss&&isNaN(X.f.PER[i]))return false}
 for(const t of tests){if(t.a){const v=t.a[i];if(!(v>=t.min&&v<=t.max))return false}else if(((X.bits[i]>>t.b)&1)!==t.v)return false}return true}
/* 비교 기준: 시가총액 5조 원 이상 보통주를 모두 같은 금액씩 산 바구니(같은 시점·같은 기간, 왕복 0.3% 차감) */
const EW_CAP=50000;let EWB=null;
function ewBench(){if(EWB)return EWB;const{N,M,f}=H,cap=f['시가총액(억)'],E={};
 for(const h of [5,20,60,120]){const a=f['_r'+h];E[h]=new Array(N).fill(null);if(!a||!cap)continue;
  for(let n=0;n<N;n++){let s=0,c=0;for(let m=0;m<M;m++){if(H.pref[m]||H.spac[m])continue;const i=m*N+n;if(isNaN(f['등락률'][i])||!(cap[i]>=EW_CAP))continue;const r=a[i];if(isNaN(r))continue;s+=r;c++}if(c>=5)E[h][n]=s/c-COST}}
 if(f._q20&&cap){const a=f._q20;E.q20=new Array(N).fill(null);  // 한 달마다 이어 붙일 때 쓰는 '시가 → 시가'(밤사이 등락 포함)
  for(let n=0;n<N;n++){let s=0,c=0;for(let m=0;m<M;m++){if(H.pref[m]||H.spac[m])continue;const i=m*N+n;if(isNaN(f['등락률'][i])||!(cap[i]>=EW_CAP))continue;const r=a[i];if(isNaN(r))continue;s+=r;c++}if(c>=5)E.q20[n]=s/c-COST}}
 return EWB=E}
function benchFor(opt){const REG=HIST.regime||[],EB=ewBench(),HZ=HIST.kospi[120]?[5,20,60,120]:[5,20,60],k={},e={},q=!!(EB.q20&&HIST.kq&&HIST.kq['20']);
 for(const h of HZ){let ks=0,kc=0,es=0,ec=0;const X=[],ER=new Array(H.N).fill(null),KR=new Array(H.N).fill(null);
  for(let n=0;n<H.N;n++){if(opt.reg&&REG[n]!==opt.reg)continue;const kr=HIST.kospi[h][n],er=EB[h][n];if(kr!==null){ks+=kr;kc++}if(er!==null){es+=er;ec++}if(kr!==null&&er!==null)X.push([er,kr]);
   const qq=h===20&&q;KR[n]=qq?HIST.kq['20'][n]:kr;const g=qq?EB.q20[n]:er;ER[n]=g===null?null:g+COST}
  k['r'+h]=kc?ks/kc:null;k['n'+h]=kc;e['r'+h]=ec?es/ec:null;e['n'+h]=ec;
  if(h!==5){Object.assign(e,xStats(X,h));e['c'+h]=chainEx(ER,KR,h,null,0.05)}}  // 대형주 바구니는 달마다 거의 그대로라 교체 5%로 본다
 return{k,e}}
function perfFor(conds,w,opt,rec){
 const{N,M,f}=H,tests=hTests(H,conds),REG=HIST.regime||[],EB=ewBench();
 const G={value:[['PER',1],['PBR',1],['배당수익률',0]],quality:[['ROE',0]],mom:[['수익률6M',0],['수익률3M',0],['52주고가대비',0]],flow:[['수급강도20일',0]],growth:[['이익성장률',0]]};
 const HZ=HIST.kospi[120]?[5,20,60,120]:[5,20,60],R={},X={},XP={},K={},E={},W={20:null,60:null,120:null};HZ.forEach(h=>{R[h]=[];X[h]=[];XP[h]=[];K[h]=[];E[h]=[]});let pass=0,days=0,nd=0;
 /* 그림(이어서 투자)용: 시점별 바구니 수익(비용 전)·코스피·고른 종목. 20일은 '시가 → 시가'(_q20, 밤사이 등락 포함)가 있으면 그것으로 */
 const RD={},KD={},PKS=new Array(N).fill(null),q=!!(f._q20&&HIST.kq&&HIST.kq['20']),QD=q?new Array(N).fill(null):null,KQ=q?new Array(N).fill(null):null;HZ.forEach(h=>{RD[h]=new Array(N).fill(null);KD[h]=new Array(N).fill(null)});
 for(let n=0;n<N;n++){
  if(opt.reg&&REG[n]!==opt.reg)continue;nd++;
  for(const h of HZ)KD[h][n]=HIST.kospi[h][n];if(q)KQ[n]=HIST.kq['20'][n];
  const idx=[];
  for(let m=0;m<M;m++)if(hPass(H,m,n,tests,opt))idx.push(m*N+n);
  pass+=idx.length;if(!idx.length)continue;days++;
  const sc=new Float64Array(idx.length);
  for(const[g,items]of Object.entries(G)){const wg=+w[g]||0;if(!wg)continue;const acc=new Float64Array(idx.length);
   for(const[k,asc]of items){if(!f[k])continue;const ok=[];for(let j=0;j<idx.length;j++){const v=f[k][idx[j]];if(isFinite(v))ok.push([v,j])}
    ok.sort((a,b)=>asc?a[0]-b[0]:b[0]-a[0]);const c=ok.length;ok.forEach(([,j],r)=>{acc[j]+=c>1?1-r/(c-1):1})}
   for(let j=0;j<idx.length;j++)sc[j]+=wg*acc[j]/items.length}
  const order=[...idx.keys()].sort((a,b)=>sc[b]-sc[a]).slice(0,20);
  if(rec)rec[n]=order.map(j=>(idx[j]-n)/N);
  /* 포트폴리오 방식: 그 시점 상위 종목을 같은 금액씩 산 바구니 하나 = 표본 하나(종목 수가 많은 시점이 더 무겁게 세지지 않게) */
  for(const h of HZ){const kr=HIST.kospi[h][n],er=EB[h]?EB[h][n]:null,arr=f['_r'+h];let s=0,c=0;for(const j of order){const r0=arr[idx[j]];if(isNaN(r0))continue;s+=r0;c++}
   if(!c)continue;const r=s/c-COST;RD[h][n]=s/c;R[h].push(r);if(kr!==null){X[h].push(r-kr);XP[h].push([r,kr]);K[h].push(kr)}if(er!==null)E[h].push(er);
   if(h in W&&(W[h]===null||r<W[h]))W[h]=r}
  PKS[n]=new Set(order.map(j=>(idx[j]-n)/N));
  if(q){let s=0,c=0;for(const j of order){const v=f._q20[idx[j]];if(isNaN(v))continue;s+=v;c++}if(c)QD[n]=s/c}
 }
 const mean=a=>a.length?a.reduce((x,y)=>x+y,0)/a.length:null,out={days,nd,pass:nd?pass/nd:0,worst:W[20],worst60:W[60],worst120:W[120]};
 for(const h of HZ){out['r'+h]=mean(R[h]);out['x'+h]=mean(X[h]);out['k'+h]=mean(K[h]);out['e'+h]=mean(E[h]);out['n'+h]=R[h].length;out['w'+h]=R[h].length?R[h].filter(r=>r>0).length/R[h].length*100:null;
  if(h!==5){Object.assign(out,xStats(XP[h],h));out['c'+h]=h===20&&q?chainEx(QD,KQ,20,PKS):chainEx(RD[h],KD[h],h,PKS)}}
 return out;
}
const DEF={mkt:'',exPref:true,exSpac:true,exLoss:false};
const condList=cs=>cs.filter(c=>FM[c.k]&&(FM[c.k].u==='b'||fin(c.min)||fin(c.max))).map(condTxt).join(', ')||'조건 없음';
const wTxt=w=>WG.filter(([,k])=>+w[k]).map(([n,k])=>n+' '+w[k]).join('·')||'가중치 없음';
const FEW=30;  // 시점 수가 이보다 적으면 흐리게(참고만)
function pc(r,h){if(!r)return'<td>'+pfmt(null)+'</td>';const n=r['n'+h],x=r['k'+h],e=r['e'+h],w=h===20?r.worst:h===60?r.worst60:r.worst120;return`<td class="${n<FEW?'few':''}" title="시점마다 상위 종목을 같은 금액씩 산 바구니의 평균 수익률(괄호는 가장 나빴던 시점) · ${nf(n,0)}개 시점${h===20&&r.w20!==null?' · 20일 뒤 이익이 난 시점 '+nf(r.w20,0)+'%':''}">${pfmt(r['r'+h])}${w===null||w===undefined?'':`<small class="wst"> (최악 ${(w>0?'+':'')+nf(w,2)}%)</small>`}${r['r'+h]===null||x===null||x===undefined?'':`<small class="kx">같은 기간 코스피 ${(x>0?'+':'')+nf(x,2)}%</small>`}${r['r'+h]===null||e===null||e===undefined?'':`<small class="kx">같은 기간 대형주 동일 비중 ${(e>0?'+':'')+nf(e,2)}%</small>`}</td>`}
function bRow(nameHtml,b,tip){return`<tr class="bm"><td class="nm">${nameHtml}</td><td>–</td>${[20,60,120].map(h=>`<td title="${tip} · ${nf(b['n'+h]||0,0)}개 시점 평균">${pfmt(b['r'+h])}</td>`).join('')}</tr>`}
function pw(r,h){const v=r?(h===20?r.worst:r.worst60):null;return`<td class="${r&&r['n'+h]<FEW?'few':''}">${pfmt(v)}</td>`}
function pRow(cls,nameHtml,r){return`<tr class="${cls}"><td class="nm">${nameHtml}${r&&r.pass<1?'<small class="lowp">통과 종목이 거의 없어 결과가 불안정합니다. 시가총액 등 조건을 낮춰 보세요.</small>':''}</td><td>${r?nf(r.pass,1)+'개':'–'}</td>${pc(r,20)}${pc(r,60)}${pc(r,120)}</tr>`}
function drawPerf(){
 if(!H)return;noteTrial();
 const cur=perfFor(S.conds,S.w,{...S,reg:S.reg||0});renderReg();renderPerfCtl();
 const ex=[S.mkt||'전 시장',S.exPref?'우선주 제외':'',S.exSpac?'스팩 제외':'',S.exLoss?'적자 제외':''].filter(Boolean).join('·'),tbl=S.pv==='table';
 $('perfBoard').hidden=tbl;$('perfTblWrap').hidden=!tbl;
 if(tbl)drawPerfTable(cur,ex);else drawPerfBoard(cur,ex);
 const qb=$('qvBox');if(qb&&qb.open)renderQV();
}
function drawPerfTable(cur,ex){
 $('perfTbl').innerHTML='<thead><tr><th>조건</th><th>시점당 통과</th><th>20일 후 수익률</th><th>60일 후 수익률</th><th>120일 후 수익률</th></tr></thead><tbody>'
  +pRow('cur',`<b>현재 조건</b>${S.conds.some(c=>SHORT_KEYS.includes(c.k)&&(fin(c.min)||fin(c.max)))?'<small class="dn">공매도 조건은 과거 자료가 짧아(2025년 4월 재개) 과거 성과 계산에서 빠집니다</small>':''}<small>${S.preset?esc((P.find(p=>p.id===S.preset)||{}).n||''):S.base?esc((P.find(p=>p.id===S.base)||{}).n||'')+'을(를) 고친 상태':'직접 설정'} · ${esc(ex)}</small>`,cur)
  +(()=>{const b=benchFor({reg:S.reg||0});return bRow('<b>비교: 코스피 지수</b><small>지수를 그대로 산 경우</small>',b.k,'코스피 지수 등락률')+bRow('<b>비교: 대형주 동일 비중</b><small>시가총액 5조 원 이상 전 종목을 같은 금액씩 · 왕복 0.3% 차감</small>',b.e,'시가총액 5조 원 이상 보통주 전체를 같은 금액씩 산 경우')})()
  +P.map((p,i)=>pRow(S.preset===p.id?'on':'',`<div class="pn"><b>${esc(p.n)}${EP(p).mod?' <em class="modt">수정됨</em>':''}${guardTag(i)}</b><button class="mini" type="button" data-pp="${p.id}">조건 수정</button></div>`,PP&&PP[i])).join('')+'</tbody>';
}
/* ---------- 과거 성과 한눈에(그림): 코스피 대비 ----------
   막대 = 규칙대로 N일마다 상위 20종목을 같은 금액씩 바꿔 가며 '이어서' 투자했을 때(복리, 비용 반영) 코스피보다 1년에 몇 %p 더(덜) 벌었는지.
   단순 평균에 곱하는 연 환산은 변동이 작은 전략을 불리하게 보이게 해(가치 계열은 부호가 바뀜) 실제 투자 결과에 가까운 복리로 보여 준다.
   판정은 시점별 차이의 t값(기간이 겹치는 만큼 표본 수를 줄여 계산): |t|≥2 꾸준히, 1~2 편, 1 미만 비슷. 종목이 나온 시점이 적은 전략은 판정하지 않는다. */
let POPEN=new Set();
const phList=()=>HIST&&HIST.kospi&&HIST.kospi[120]?[20,60,120]:[20,60];
const PH_NAME={20:'한 달마다',60:'석 달마다',120:'반년마다'};
const curPH=()=>{const hs=phList();return hs.includes(+S.ph)?+S.ph:20};
const fpp=(v,d=1)=>fin(v)?`${v>0?'+':''}${nf(v,d)}%p`:'–',fpc=(v,d=1)=>fin(v)?`${v>0?'+':''}${nf(v,d)}%`:'–';
const niceMax=v=>[2,3,5,8,10,15,20,30,40,60,100].find(x=>x>=v)||Math.ceil(v/50)*50;
/* 시점별 초과 수익 요약: 승률·t값. X는 [전략 수익, 코스피 수익] 쌍. t값은 로그 수익 차이로 계산해 막대(복리 차이)와 같은 것을 잰다(겹치는 기간 감안) */
function xStats(X,h){const n=X.length,o={};o['xn'+h]=n;if(!n)return o;const L=X.map(([r,k])=>Math.log(1+r/100)-Math.log(1+k/100)),m=L.reduce((a,b)=>a+b,0)/n;let v=0;L.forEach(x=>v+=(x-m)**2);
 const sd=n>1?Math.sqrt(v/(n-1)):0,ne=n*Math.min(1,(HIST.step||10)/h),w=X.filter(([r,k])=>r>k).length;
 o['xw'+h]=w/n*100;o['xwn'+h]=w;o['xt'+h]=sd>0&&ne>=2?m/(sd/Math.sqrt(ne)):null;return o}
/* 규칙대로 h일마다 바꿔 가며 이어서 투자했다면(복리). rd: 시점별 바구니 수익(비용 전), kd: 같은 기간 코스피, pk: 시점별 고른 종목(바뀐 만큼만 비용).
   시작일을 h/간격 가지로 바꿔 평균. 통과 종목이 없던 시점은 코스피를 그대로 든 것으로 본다. pk가 없으면(대형주 바구니) 교체 비율 fixTurn */
function chainEx(rd,kd,h,pk,fixTurn){const step=HIST.step||10,jump=Math.max(1,Math.round(h/step)),res=[];
 for(let s=0;s<jump;s++){let ca=1,ck=1,k=0,held=0,prev=null,ts=0,tn=0;
  for(let n=s;n<rd.length;n+=jump){const kr=kd[n];if(kr===null||kr===undefined||!isFinite(kr))continue;
   const r=rd[n];let net=kr;
   if(r!==null&&r!==undefined&&isFinite(r)){const cur=pk?pk[n]:null;let turn=1;
    if(prev)turn=cur&&prev instanceof Set?[...cur].filter(m=>!prev.has(m)).length/Math.max(1,cur.size):(fixTurn??1);
    prev=cur||true;net=r-COST*turn;held++;if(tn++)ts+=turn}
   else prev=null;
   ca*=1+net/100;ck*=1+kr/100;k++}
  if(k>=4){const y=k*h/250;res.push({ex:(Math.pow(ca/ck,1/y)-1)*100,a:(Math.pow(ca,1/y)-1)*100,ak:(Math.pow(ck,1/y)-1)*100,k,held:held/k,turn:tn>1?ts/(tn-1):null})}}
 if(!res.length)return null;const m=key=>{const v=res.map(x=>x[key]).filter(x=>x!==null);return v.length?v.reduce((a,b)=>a+b,0)/v.length:null};
 return{ex:m('ex'),a:m('a'),ak:m('ak'),k:Math.round(m('k')),held:m('held'),turn:m('turn'),jump:res.length}}
function pVerdict(r,h,few){if(few)return{k:'few',t:'표본 적음',g:'·'};if(!r||!fin(r['xt'+h]))return{k:'few',t:'계산 못 함',g:'·'};const t=r['xt'+h];
 return t>=2?{k:'up2',t:'꾸준히 앞섬',g:'▲'}:t>=1?{k:'up1',t:'앞선 편',g:'△'}:t>-1?{k:'eq',t:'우연 수준',g:'~'}:t>-2?{k:'dn1',t:'뒤처진 편',g:'▽'}:{k:'dn2',t:'꾸준히 뒤처짐',g:'▼'}}
function renderPerfCtl(){const el=$('perfCtl');if(!el)return;const h=curPH(),v=S.pv==='table'?'table':'bar';
 el.innerHTML=`${v==='bar'?`<span class="lab">종목을 바꾸는 주기</span><span class="grp" role="group" aria-label="종목을 바꾸는 주기">${phList().map(x=>`<button type="button" data-ph="${x}" aria-pressed="${x===h}" title="${x}영업일마다 상위 20종목으로 바꿈">${PH_NAME[x]}</button>`).join('')}</span>`:''}<span class="grp" role="group" aria-label="보기 방식"><button type="button" data-pv="bar" aria-pressed="${v==='bar'}">그림</button><button type="button" data-pv="table" aria-pressed="${v==='table'}">표(숫자 전부)</button></span>`;
 el.hidden=false}
function drawPerfBoard(cur,exTxt){const el=$('perfBoard');if(!el)return;
 const h=curPH(),b=benchFor({reg:S.reg||0}),nd=cur?cur.nd:0;
 const rows=[{id:'_cur',cur:1,nm:'현재 조건',r:cur}].concat(P.map((p,i)=>({id:p.id,p,i,nm:p.n,r:PP&&PP[i]}))).concat([{id:'_ew',ref:1,nm:'대형주 동일 비중',r:b.e}]);
 rows.forEach(x=>{const c=x.r&&x.r['c'+h];x.v=c?c.ex:null;x.few=!x.ref&&!(x.r&&x.r['xn'+h]>=Math.max(FEW,(x.r.nd||nd)*0.5));x.vd=pVerdict(x.r,h,x.few)});
 /* 눈금: 대부분의 막대가 잘 보이게(크기 순 70% 지점의 1.5배, 5~40%p). 이보다 큰 값은 끝을 화살표로 표시 */
 const vis=rows.filter(x=>!x.few&&x.v!==null).map(x=>Math.abs(x.v)).sort((a,b)=>a-b),q70=vis.length?vis[Math.min(vis.length-1,Math.floor(vis.length*0.7))]:2,mx=niceMax(Math.min(40,Math.max(5,q70*1.5)));
 const main=rows.slice(1).filter(x=>!x.few&&x.v!==null).sort((a,b)=>b.v-a.v),rest=rows.slice(1).filter(x=>x.few||x.v===null).sort((a,b)=>(b.v??-1e9)-(a.v??-1e9)),order=[rows[0],...main,...rest];
 const sub=x=>{if(x.cur)return`${S.preset?`'${esc((P.find(p=>p.id===S.preset)||{}).n||'')}' 그대로`:S.base?esc((P.find(p=>p.id===S.base)||{}).n||'')+'을(를) 고친 상태':'직접 설정'} · ${esc(exTxt)}${S.conds.some(c=>SHORT_KEYS.includes(c.k)&&(fin(c.min)||fin(c.max)))?' · 공매도 조건은 과거 자료가 짧아 빠짐':''}`;
  if(x.ref)return'비교용 · 시가총액 5조 원 이상 보통주를 모두 같은 금액씩';const r=x.r;if(!r)return'';
  return x.few?`지난 ${nf(r.nd,0)}개 시점 중 ${nf(r['xn'+h]||0,0)}개에만 종목이 나옴`:`시점당 평균 ${nf(r.pass,1)}개 통과${r.pass<1?' · 결과가 불안정':''}`};
 const tags=x=>x.cur||x.ref?'':`${x.p.main?'<em class="tag rec">Claude 추천</em>':''}${S.preset===x.id?'<em class="tag pon">검색 중</em>':''}${EP(x.p).mod?'<em class="modt">수정됨</em>':''}${guardTag(x.i)}`;
 const bar=x=>{if(x.v===null)return'<span class="pbb"><i class="z"></i></span>';const w=Math.min(50,Math.abs(x.v)/mx*50),ov=Math.abs(x.v)>mx;
  return`<span class="pbb" title="코스피보다 연 ${fpp(x.v)}"><i class="z"></i><i class="bar ${x.ref?'ref':x.v>=0?'up':'dn'}${ov?' ov':''}" style="${x.v>=0?'left':'right'}:50%;width:${w.toFixed(2)}%"></i></span>`};
 const val=x=>`<span class="pbv"><b class="${x.v>0?'up':x.v<0?'dn':''}">${x.v===null?'–':'연 '+fpp(x.v)}</b><small>${x.r&&fin(x.r['xw'+h])?'승률 '+nf(x.r['xw'+h],0)+'%':''}</small></span>`;
 const det=x=>{const r=x.r;if(!r)return'<div class="pbd"><p class="hint">계산할 자료가 없습니다.</p></div>';const c=r['c'+h],w=h===20?r.worst:h===60?r.worst60:r.worst120,n=r['xn'+h];
  return`<div class="pbd">${c?`<p><b>${PH_NAME[h]}(${h}영업일) 바꿔 가며 이어서 투자했다면</b> 연 ${pfmt(c.a)} · 같은 기간 코스피 연 ${pfmt(c.ak)} → <b class="${c.ex>0?'up':c.ex<0?'dn':''}">차이 연 ${fpp(c.ex)}</b><small> (시작일 ${c.jump}가지 평균${fin(c.turn)&&!x.ref?` · 바꿀 때마다 평균 ${nf(c.turn*100,0)}% 교체`:''}${c.held<0.98?` · 통과 종목이 없던 ${nf((1-c.held)*100,0)}% 기간은 코스피를 들고 있었다고 봄`:''})</small></p>`:''}
  ${x.ref?`<p>${h}일 한 번 평균: 대형주 동일 비중 ${pfmt(r['r'+h])} · 코스피 ${pfmt(b.k['r'+h])}</p>`:`<p>${h}일 한 번 평균: 이 전략 ${pfmt(r['r'+h])} · 같은 기간 코스피 ${pfmt(r['k'+h])} · 대형주 동일 비중 ${pfmt(r['e'+h])}</p>`}
  ${n?`<p>코스피보다 나았던 시점 ${nf(r['xwn'+h],0)}/${nf(n,0)}번(승률 ${nf(r['xw'+h],0)}%)${fin(w)&&!x.ref?` · 가장 나빴던 때 ${h}일 ${pfmt(w)}`:''}</p>`:''}
  <p class="hint">판정 '${x.vd.t}'${fin(r['xt'+h])&&!x.few?` (t ${nf(r['xt'+h],2)})`:''}: 코스피와의 차이가 시점마다의 흔들림에 비해 얼마나 큰지 본 값입니다. t가 ±2를 넘으면 '꾸준히', ±1~2면 '편', ±1 안쪽이면 우연과 구분되지 않는 '우연 수준'입니다(기간이 겹치는 것은 감안).${x.few?' 종목이 나온 시점이 절반이 안 되어 판정하지 않았습니다.':''}</p>
  ${x.p?`<p class="hint">조건: ${esc(condList(toConds(EP(x.p).c)))} · 가중치: ${esc(wTxt(EP(x.p).w))}</p><p><button class="mini" type="button" data-pp="${x.id}">이 전략으로 검색 · 조건 고치기</button></p>`:''}
  ${x.cur?`<p class="hint">조건: ${esc(condList(S.conds))} · 가중치: ${esc(wTxt(S.w))}</p>`:''}</div>`};
 const row=x=>`<details class="pbr${x.cur?' cur':''}${x.ref?' ref':''}${x.few?' few':''}${x.p&&S.preset===x.id?' on':''}" data-po="${x.id}"${POPEN.has(x.id)?' open':''}><summary>
  <span class="pbn"><span class="pbt"><b>${esc(x.nm)}</b>${tags(x)}</span><small>${sub(x)}</small></span>${bar(x)}${val(x)}<span class="pbj ${x.vd.k}">${x.vd.g} ${x.vd.t}</span></summary>${det(x)}</details>`;
 const cnt={u:0,e:0,d:0,f:0};order.forEach(x=>{if(!x.p)return;const k=x.vd.k;if(k==='few')cnt.f++;else if(k[0]==='u')cnt.u++;else if(k[0]==='d')cnt.d++;else cnt.e++});
 const ym=d=>d?d.slice(0,4)+'.'+d.slice(4,6):'',span=`${ym(HIST.dates[0])}~${ym(HIST.dates[HIST.dates.length-1])}`,regTxt=S.reg===1?' · 상승 국면만':S.reg===-1?' · 하락 국면만':'';
 const best=main.find(x=>x.p&&x.vd.k[0]==='u');
 el.innerHTML=`<p class="pbsum"><b>한눈에</b> <small>(${PH_NAME[h]} 바꿀 때 · ${span}${regTxt})</small> 기본 전략 ${P.length}개 중 코스피보다 <b class="up">앞선 전략 ${cnt.u}개</b> · 차이가 우연 수준 ${cnt.e}개 · <b class="dn">뒤처진 전략 ${cnt.d}개</b>${cnt.f?` · 표본 적음 ${cnt.f}개`:''}.${cnt.u===0?' 막대가 오른쪽이어도 차이가 시점마다의 흔들림 안쪽이면 우연 수준으로 봅니다. 이 기간 코스피를 꾸준히 이긴 단일 전략은 없었습니다.':best?` 가장 앞선 전략은 ${esc(best.nm)}(연 ${fpp(best.v)})입니다.`:''}</p>
 <div class="pbh" aria-hidden="true"><span class="hn">전략 · 줄을 누르면 자세히</span><span class="pbax"><em>${fpp(-mx,0)}</em><em>← 못함 · 코스피 · 나음 →</em><em>${fpp(mx,0)}</em></span><span class="hv">코스피 대비(연)</span><span class="hj">판정</span></div>
 <div class="pbl">${order.map(row).join('')}</div>
 <p class="hint pbfoot">막대: 규칙대로 ${PH_NAME[h]}(${h}영업일) 상위 20종목을 같은 금액씩 바꿔 가며 이어서 투자했을 때(복리, 거래 비용 0.3% 반영) 코스피보다 1년에 몇 %p 더(오른쪽) 또는 덜(왼쪽) 벌었는지입니다. 승률은 코스피보다 수익이 높았던 시점의 비율입니다. 점선 막대는 비교용(대형주 동일 비중)이고, 흐린 줄은 종목이 나온 시점이 적어 참고만 하세요. 여러 전략을 함께 보면 하나쯤은 우연히 좋아 보일 수 있습니다(퀀트 검증실 참고). 월간 추천은 세 전략이 함께 고른 종목·금융주 상한·한 달 교체를 합친 규칙이라 '월간 추천' 탭에 따로 기록이 있습니다.</p>`}
function condTgLabel(R){const tg=$('condTg');if(!tg)return;const op=!!S.condOpen,pn=S.preset?(P.find(p=>p.id===S.preset)||{}).n:S.base?((P.find(p=>p.id===S.base)||{}).n||'')+' 고침':'직접 설정';
 tg.setAttribute('aria-expanded',op);tg.innerHTML=`<span>${op?'조건 접기 ▴':'조건 고치기 ▾'}</span><small>${esc(pn||'')} · 조건 ${R?R.active.length:S.conds.length}개 · 대상·가중치</small>`}
$('condTg').addEventListener('click',()=>{S.condOpen=S.condOpen?0:1;save();document.body.classList.toggle('condOpen',!!S.condOpen);condTgLabel(last&&last.active?last:null)});
function goPreset(id){S.condOpen=1;document.body.classList.add('condOpen');applyPreset(id);full();const c=document.querySelector('aside .panel');c.scrollIntoView({behavior:'smooth',block:'start'});c.classList.add('flash');setTimeout(()=>c.classList.remove('flash'),1600)}
$('perfCtl').addEventListener('click',e=>{const a=e.target.closest('[data-ph]'),v=e.target.closest('[data-pv]');if(a){S.ph=+a.dataset.ph;save();drawPerf()}else if(v){S.pv=v.dataset.pv;save();drawPerf()}});
$('perfBoard').addEventListener('click',e=>{const b=e.target.closest('[data-pp]');if(b){e.preventDefault();goPreset(b.dataset.pp)}});
$('perfBoard').addEventListener('toggle',e=>{const d=e.target;if(!d.matches||!d.matches('details.pbr'))return;if(d.open)POPEN.add(d.dataset.po);else POPEN.delete(d.dataset.po)},true);

function renderSaveBar(){
 const el=$('saveBar');if(!el)return;const id=S.base,p=id&&P.find(x=>x.id===id);
 if(!p){el.innerHTML='';return}
 const mod=!!EP(p).mod;
 if(!S.preset)el.innerHTML=`<div class="sbar"><span>'${esc(p.n)}' 조건을 고친 상태입니다.</span><button class="btn dark" type="button" data-sv="save">이 전략에 저장</button><button class="btn" type="button" data-sv="undo">고치기 전으로</button></div>`;
 else el.innerHTML=mod?`<div class="sbar"><span>'${esc(p.n)}'은(는) 직접 고친 조건입니다.</span><button class="btn" type="button" data-sv="reset">기본값으로 되돌리기</button></div>`:'';
}
function recalcPreset(id){if(!H||!PP)return;const i=P.findIndex(x=>x.id===id);PPICK[i]=[];perfFor(toConds(EP(P[i]).c),EP(P[i]).w,DEF,PPICK[i]);PP[i]=perfFor(toConds(EP(P[i]).c),EP(P[i]).w,{...DEF,reg:S.reg||0});PPR=null}
function recalcAll(){PPICK=P.map(()=>[]);P.forEach((p,i)=>perfFor(toConds(EP(p).c),EP(p).w,DEF,PPICK[i]));PP=P.map(p=>perfFor(toConds(EP(p).c),EP(p).w,{...DEF,reg:S.reg||0}));PPR=null}
function curRegime(){const k=DAILY&&DAILY.kospi;if(!k)return 0;const a=k.filter(x=>x!==null);if(a.length<60)return 0;const m=a.slice(-60).reduce((x,y)=>x+y,0)/60;return a[a.length-1]>m?1:-1}
function renderReg(){
 const el=$('regBar');if(!el||!H||!HIST.regime)return;const R=HIST.regime,nu=R.filter(x=>x===1).length,nd=R.filter(x=>x===-1).length,now=curRegime();
 if(!PPR&&now){PPR=P.map(p=>perfFor(toConds(EP(p).c),EP(p).w,{...DEF,reg:now}))}
 let best='';if(PPR){let bi=-1;PPR.forEach((r,i)=>{if(r&&r.n20>=FEW&&r.x20!==null&&(bi<0||r.x20>PPR[bi].x20))bi=i});if(bi>=0)best=` 이런 시점에서 코스피를 가장 많이 이긴 전략은 <b>${esc(P[bi].n)}</b>(20일 평균 ${pfmt(PPR[bi].r20)}, 같은 기간 코스피 ${pfmt(PPR[bi].k20)})입니다.`}
 const b=(v,l,n)=>`<button class="chip" type="button" data-reg="${v}" aria-pressed="${(S.reg||0)===v}">${l} ${n}회</button>`;
 el.innerHTML=b(0,'전체 시점',R.length)+b(1,'상승 국면만',nu)+b(-1,'하락 국면만',nd)+(now?`<span>지금은 코스피가 60일선 ${now>0?'위(상승 국면)':'아래(하락 국면)'}입니다.${best}</span>`:'');
 el.hidden=false;
}
$('regBar').addEventListener('click',e=>{const b=e.target.closest('[data-reg]');if(!b)return;S.reg=+b.dataset.reg;save();PP=P.map(p=>perfFor(toConds(EP(p).c),EP(p).w,{...DEF,reg:S.reg}));drawPerf()});
$('saveBar').addEventListener('click',e=>{const b=e.target.closest('[data-sv]');if(!b)return;const id=S.base,a=b.dataset.sv;
 if(a==='save'){S.custom=S.custom||{};S.custom[id]={c:S.conds.filter(c=>FM[c.k]).map(c=>FM[c.k].u==='b'?[c.k,c.v]:[c.k,fin(c.min)?c.min:null,fin(c.max)?c.max:null]),w:{...S.w}};recalcPreset(id);applyPreset(id)}
 else if(a==='undo')applyPreset(id);
 else if(a==='reset'){delete S.custom[id];recalcPreset(id);applyPreset(id)}
 full();drawPerf()});
function schedulePerf(){if(!H)return;clearTimeout(perfTimer);perfTimer=setTimeout(drawPerf,120)}
const stepTxt=()=>(HIST&&HIST.step||5)>=10?'2주마다':'매주';
const spanTxt=()=>{const a=HIST.dates,y=Math.round((Date.parse(a[a.length-1].replace(/(\d{4})(\d{2})(\d{2})/,'$1-$2-$3'))-Date.parse(a[0].replace(/(\d{4})(\d{2})(\d{2})/,'$1-$2-$3')))/315576e5);return`최근 약 ${Math.max(1,y)}년 ${stepTxt()}`};
async function initPerf(){
 const d=x=>String(x).replace(/(\d{4})(\d{2})(\d{2})/,'$1.$2.$3');
 if(!HIST){$('perfNote').textContent='과거 성과는 PC에 설치한 검색기에서 볼 수 있습니다. 바탕화면의 \'오늘의 추천 종목\'을 여세요.';$('perfTbl').innerHTML='';return}
 $('perfNote').textContent='과거 데이터를 푸는 중입니다…';
 try{await loadHist()}catch(e){$('perfNote').textContent='이 브라우저에서는 과거 데이터를 풀지 못했습니다. 크롬이나 엣지 최신 버전에서 열어 주세요.';return}
 recalcAll();if(S.view==='ana')renderAna();
 $('perfNote').textContent=`${d(HIST.dates[0])}~${d(HIST.dates[HIST.dates.length-1])} ${stepTxt()} 하루씩 ${HIST.dates.length}개 시점, ${nf(HIST.codes.length,0)}종목으로 계산했습니다. 그날 알 수 있던 자료로 각 전략 상위 20종목을 골라 같은 금액씩 샀다고 보고 같은 기간 코스피와 비교합니다(거래 비용 0.3% 반영). '현재 조건' 줄은 위 조건 칸을 바꿀 때마다 다시 계산됩니다.`;
 drawPerf();
}
$('perfTbl').addEventListener('click',e=>{const b=e.target.closest('[data-pp]');if(b)goPreset(b.dataset.pp)});
let DAILY=/*DX*//*__DAILY__*/null/*DX*/;
let anaObs=[],PPICK=null,DQ=null,SHQ=null;
if(!Array.isArray(S.wl))S.wl=[];
async function loadDaily(){
 const bin=Uint8Array.from(atob(DAILY.blob),c=>c.charCodeAt(0));
 DQ=new Int16Array(await new Response(new Blob([bin]).stream().pipeThrough(new DecompressionStream('gzip'))).arrayBuffer());
 if(DAILY.sh&&DAILY.sh.blob){try{const b2=Uint8Array.from(atob(DAILY.sh.blob),c=>c.charCodeAt(0));SHQ=new Int16Array(await new Response(new Blob([b2]).stream().pipeThrough(new DecompressionStream('gzip'))).arrayBuffer())}catch(e){SHQ=null}}
 DAILY.T0=DAILY.dates.length;DAILY.fdates=DAILY.dates.slice(-DAILY.fdays);
 /* 장중에는 일별 데이터가 어제까지라서, 오늘 값은 지금 받은 시세로 한 칸 붙인다 */
 if(!isSample&&baseDay&&DAILY.dates[DAILY.T0-1]<baseDay){DAILY.dates=DAILY.dates.concat([baseDay]);
  const kv=ASOF&&ASOF.mkt&&ASOF.mkt.kospi?ASOF.mkt.kospi.v:null;  // 헤더의 코스피는 기준일(오늘) 값
  DAILY.kospi=DAILY.kospi.concat([kv]);DAILY.plus=1}
}
function series(code){
 const m=DAILY.codes.indexOf(code);if(m<0||!DQ)return null;
 const M=DAILY.codes.length,T=DAILY.T0||DAILY.dates.length,F=DAILY.fdays,dec=(off,len,fn)=>Array.from(DQ.subarray(off,off+len),v=>v===-32768?null:fn(v));
 const sl=v=>Math.sign(v)*(Math.pow(10,Math.abs(v)/1000)-1);
 const out={close:dec(m*T,T,v=>Math.pow(10,v/5000)),vol:dec(M*T+m*T,T,v=>Math.pow(10,v/3000)-1),fo:dec(2*M*T+m*F,F,sl),ins:dec(2*M*T+M*F+m*F,F,sl)};
 if(DAILY.cdays){const CD=DAILY.cdays,base=2*M*T+2*M*F,pad=Array(T-CD).fill(null);
  ['o','h','l'].forEach((k,j)=>{const r=dec(base+j*M*CD+m*CD,CD,v=>v/10000+1);out[k]=pad.concat(r.map((x,i)=>x===null||out.close[T-CD+i]===null?null:out.close[T-CD+i]*x))})}
 if(SHQ&&DAILY.sh){const n=DAILY.sh.days,M2=DAILY.codes.length,dc=(off)=>Array.from(SHQ.subarray(off,off+n),v=>v===-32768?null:v/100);out.sr=dc(m*n);out.sb=dc(M2*n+m*n)}
 if(DAILY.plus){const o=D.find(r=>r['종목코드']===code)||{},pv=out.vol.slice(-20).filter(v=>v!==null),avg=pv.length?pv.reduce((a,b)=>a+b,0)/pv.length:null;
  out.close.push(fin(o['종가'])?o['종가']:null);out.vol.push(fin(o['거래량배율'])&&avg!==null?o['거래량배율']*avg:null);
  if(out.o)[['o','시가'],['h','고가'],['l','저가']].forEach(([k,c])=>out[k].push(fin(o[c])&&o[c]>0?o[c]:null))}
 return out;
}
function setTabs(v){let on=null;[['tabOne','one'],['tabScr','scr'],['tabAna','ana'],['tabFlow','flow'],['tabMkt','mac'],['tabWatch','watch']].forEach(([id,k])=>{$(id).setAttribute('aria-selected',v===k);if(v===k)on=$(id)});
 /* 휴대폰에서 탭 줄이 옆으로 넘치면 고른 탭이 보이게 가로로만 옮긴다 */
 const tb=on&&on.parentElement;if(tb&&tb.scrollWidth>tb.clientWidth){const r=on.getBoundingClientRect(),q=tb.getBoundingClientRect();if(r.left<q.left+40||r.right>q.right-40)tb.scrollLeft+=r.left-q.left-(q.width-r.width)/2}tabFade()}
function tabFade(){const t=document.querySelector('.tabs');if(!t)return;const m=t.scrollWidth-t.clientWidth;t.classList.toggle('fl',m>2&&t.scrollLeft>2);t.classList.toggle('fr',m>2&&t.scrollLeft<m-2)}
document.querySelector('.tabs').addEventListener('scroll',tabFade,{passive:true});addEventListener('resize',tabFade);
/* 탭을 바꿀 때마다 브라우저 기록을 하나 남겨 휴대폰 '뒤로 가기'가 이전 탭으로 돌아가게 하고, 탭마다 보던 위치를 기억한다.
   같은 탭을 다시 누르면 맨 위로. o.top: 새 종목 분석처럼 맨 위에서 시작, o.nav=false: 뒤로 가기로 온 경우(기록을 더 쌓지 않음) */
const SCR={};try{history.scrollRestoration='manual'}catch(e){}
function setView(v,o={}){const prev=document.body.dataset.view;if(prev&&prev!==v)SCR[prev]=scrollY;
 S.view=v;document.body.dataset.view=v;setTabs(v);save();needExt(v);if(v==='ana')renderAna();if(v==='flow')renderFlow();if(v==='mac')renderMac();if(v==='watch')renderWatch();
 if(o.nav!==false&&prev!==v){try{history.pushState({v},'')}catch(e){}}
 window.scrollTo({top:o.top||prev===v?0:(SCR[v]||0)})}
addEventListener('popstate',e=>{const v=e.state&&e.state.v;if(v&&v!==document.body.dataset.view)setView(v,{nav:false})});
/* (4) 종목을 누르면 분석만 연다(관심종목에 넣지 않음). 최근 본 종목은 따로 기억 */
function openAna(code){if(!code)return;S.watch=code;S.rv=[code,...(S.rv||[]).filter(c=>c!==code)].slice(0,8);save();setView('ana',{top:true})}
const nameOf=c=>(D.find(r=>r['종목코드']===c)||{})['종목명']||c;
function addWatch(q){
 q=String(q||'').trim();if(!q)return false;
 const o=D.find(r=>r['종목코드']===q.toUpperCase())||D.find(r=>r['종목명']===q)||D.find(r=>String(r['종목명']).replace(/\s/g,'').includes(q.replace(/\s/g,'')));
 const wm=$('wlMsg');if(!o){if(wm)wm.textContent=`'${q}'에 맞는 종목을 찾지 못했습니다.`;return false}
 if(!S.wl.includes(o['종목코드']))S.wl.push(o['종목코드']);
 S.watch=o['종목코드'];if(wm)wm.textContent='';save();return true;
}
function renderWatchChips(){
 const el=$('watchChips');
 el.innerHTML=`<form class="wadd" id="wlForm"><input id="wlAdd" list="stockNames" placeholder="종목명 또는 코드" aria-label="관심종목 추가" autocomplete="off"><button class="btn" type="submit">추가</button></form>`
  +S.wl.filter(c=>D.some(r=>r['종목코드']===c)).map(c=>`<span class="wchip${S.watch===c?' on':''}"><button type="button" data-w="${esc(c)}">${esc(nameOf(c))}</button><button type="button" class="wx" data-wx="${esc(c)}" aria-label="${esc(nameOf(c))} 관심종목에서 빼기">×</button></span>`).join('')
  +(()=>{const rv=(S.rv||[]).filter(c=>!S.wl.includes(c)&&D.some(r=>r['종목코드']===c)).slice(0,6);return rv.length?'<span class="rvlab">최근 본</span>'+rv.map(c=>`<span class="wchip rv${S.watch===c?' on':''}"><button type="button" data-w="${esc(c)}">${esc(nameOf(c))}</button></span>`).join(''):''})()
  +`<span class="note2" id="wlMsg"></span>`;
 if(!$('stockNames')){const dl=document.createElement('datalist');dl.id='stockNames';document.body.appendChild(dl)}
 $('stockNames').innerHTML=D.filter(r=>r['우선주']!==1&&r['스팩']!==1).map(r=>`<option value="${esc(r['종목명'])}">${esc(r['종목코드'])}</option>`).join('');
}
const pctOf=(arr,v)=>{const a=arr.filter(x=>x!==null&&isFinite(x));if(!a.length||!isFinite(v))return null;return a.filter(x=>x<v).length/a.length*100};
const ma=(a,w)=>a.map((_,i)=>{if(i<w-1)return null;let s=0;for(let j=i-w+1;j<=i;j++){if(a[j]===null)return null;s+=a[j]}return s/w});
const ema=(a,n)=>{const k=2/(n+1);let e=null,c=0;return a.map(v=>{if(v===null)return null;e=e===null?v:e+k*(v-e);c++;return c>=n?e:null})};
function rsiOf(a,n=14){let up=null,dn=null,p=null,c=0;return a.map(v=>{if(v===null)return null;if(p===null){p=v;return null}const d=v-p;p=v;c++;
 const u=Math.max(d,0),w=Math.max(-d,0);up=up===null?u:up+(u-up)/n;dn=dn===null?w:dn+(w-dn)/n;return c<n?null:dn>0?100-100/(1+up/dn):100})}
function bollOf(a,n=20,k=2){const m=ma(a,n);return{u:m.map((x,i)=>{if(x===null)return null;let s=0;for(let j=i-n+1;j<=i;j++)s+=(a[j]-x)**2;return x+k*Math.sqrt(s/n)}),l:[],m}}
function signalsOf(c){const m5=ma(c,5),m20=ma(c,20),out=[];
 for(let i=1;i<c.length;i++){if(c[i]===null)continue;const s=[];
  if(m20[i]!==null&&m20[i-1]!==null&&c[i-1]!==null&&c[i]>m20[i]&&c[i-1]<=m20[i-1])s.push('b');
  if(m5[i]!==null&&m20[i]!==null&&m5[i-1]!==null&&m20[i-1]!==null&&m5[i]>m20[i]&&m5[i-1]<=m20[i-1])s.push('g');
  if(i>=120){let mx=-Infinity;for(let j=Math.max(0,i-250);j<i;j++)if(c[j]!==null&&c[j]>mx)mx=c[j];if(c[i]>=mx*0.999)s.push('n')}
  out[i]=s.length?s:null}return out}
const MK={b:['▲','var(--m20)','20일선 돌파'],g:['◆','var(--up)','골든크로스(5·20일)'],n:['★','var(--mark)','종가 신고가'],v:['●','var(--fo)','거래량 급증 양봉'],r:['▼','var(--dn)','RSI 30 아래로'],l:['▽','var(--in)','볼린저 하단 이탈'],m:['✚','var(--m120)','MACD 골든크로스'],h:['⇣','var(--dn)','공매도 비중 급증'],s:['⇡','var(--up)','공매도 잔고 급감']};
const SIGK='bgnvrlm',MARKK='bgnvr';  // 성적표에 쓰는 신호 / 차트에 표시하는 신호
function svgChart(el,draw){const ro=new ResizeObserver(()=>{const W=el.clientWidth,H=el.clientHeight;if(W>0&&H>0)el.innerHTML=draw(W,H)});ro.observe(el);anaObs.push(ro)}
function niceStep(x){const p=Math.pow(10,Math.floor(Math.log10(x||1))),r=x/p;return(r<1.5?1:r<3?2:r<7?5:10)*p}
function monthTicks(dates,W){const out=[];let last='';dates.forEach((d,i)=>{if(!d)return;const m=d.slice(0,6);if(m!==last){last=m;out.push([i,d])}});const step=W<520?3:1;return out.filter((_,k)=>k>0&&k%step===0)}
function lineSvg(W,H,dates,ser,opt={}){
 let R=Math.max(W<520?46:58,opt.minR||0);const L=8,T=10,B=22,volH=opt.vol?Math.round((H-T-B)*0.22):0,ph=H-T-B-volH-(volH?6:0);
 const all=ser.flatMap(s=>s.v).concat(opt.cd?opt.cd.h.concat(opt.cd.l):[],opt.band?opt.band.u.concat(opt.band.l):[],opt.cloud?opt.cloud.A.concat(opt.cloud.B):[],opt.bars||[]).filter(v=>v!==null&&v!==undefined&&isFinite(v));if(!all.length)return'<p class="hint">데이터 없음</p>';
 let lo=Math.min(...all),hi=Math.max(...all);if(opt.zero){lo=Math.min(lo,0);hi=Math.max(hi,0)}if(opt.hl)for(const h of opt.hl){lo=Math.min(lo,h.v);hi=Math.max(hi,h.v)}const pad=(hi-lo)*0.06||1;lo-=pad;hi+=pad;if(opt.lo!==undefined){lo=opt.lo;hi=opt.hi}
 const adp=(()=>{const st=niceStep((hi-lo)/4);return st<0.1?2:st<1?1:0})();  // 작은 값(%)은 소수점까지
 {const st=niceStep((hi-lo)/4);let mx=0;for(let v=Math.ceil(lo/st)*st;v<=hi;v+=st)mx=Math.max(mx,nf(v,adp).length);R=Math.max(R,Math.round(mx*7.4+12),opt.minR||0)}  // 큰 가격(백만 원대)도 오른쪽 눈금이 잘리지 않게
 // 지지·저항 같은 가격선 이름표는 오른쪽 눈금 자리에 색 이름표로(차트 안 캔들·선과 겹치지 않게)
 const tw=t=>[...String(t)].reduce((a,ch)=>a+(/[가-힣]/.test(ch)?11:6.8),0),tags=(opt.hl||[]).filter(h=>h.r);if(tags.length)R=Math.max(R,Math.round(Math.max(...tags.map(h=>tw(h.t)))+16));
 const n=dates.length,X=i=>L+(W-L-R)*i/Math.max(1,n-1),Y=v=>T+ph*(1-(v-lo)/(hi-lo));
 const step=niceStep((hi-lo)/4);let g='',lab='';
 const ty=tags.map(h=>Y(h.v)),to=tags.map((_,i)=>i).sort((a,b)=>ty[a]-ty[b]);for(let k=1;k<to.length;k++){const a=to[k-1],b=to[k];if(ty[b]-ty[a]<17)ty[b]=ty[a]+17}
 for(let v=Math.ceil(lo/step)*step;v<=hi;v+=step)g+=`<line x1="${L}" x2="${W-R}" y1="${Y(v)}" y2="${Y(v)}" stroke="var(--rule)"/>`+(ty.some(y=>Math.abs(y-Y(v))<11)?'':`<text x="${W-R+6}" y="${Y(v)+4}" class="ax">${nf(v,adp)}</text>`);
 if(opt.zero)g+=`<line x1="${L}" x2="${W-R}" y1="${Y(0)}" y2="${Y(0)}" stroke="var(--mute)"/>`;
 if(opt.hl){const left=opt.hl.filter(h=>!h.r),ys=left.map(h=>Y(h.v)+(h.v>=(lo+hi)/2?13:-4)),ord=left.map((_,i)=>i).sort((a,b)=>ys[a]-ys[b]);
  for(let k=1;k<ord.length;k++){const a=ord[k-1],b=ord[k];if(ys[b]-ys[a]<13)ys[b]=ys[a]+13}
  opt.hl.forEach(h=>{g+=`<line x1="${L}" x2="${W-R}" y1="${Y(h.v)}" y2="${Y(h.v)}" stroke="${h.c}" stroke-dasharray="4 3" opacity=".8"/>`});
  // 이름표는 캔들·이평선을 다 그린 뒤 맨 위에 얹는다
  left.forEach((h,i)=>{lab+=`<text x="${L+4}" y="${ys[i].toFixed(1)}" class="ax" style="fill:${h.c};stroke:var(--bg);stroke-width:3.5px;stroke-linejoin:round;paint-order:stroke">${h.t}</text>`});
  tags.forEach((h,i)=>{const y=ty[i];lab+=`<line x1="${W-R}" x2="${W-R+3}" y1="${Y(h.v)}" y2="${y}" stroke="${h.c}" style="stroke:${h.c}"/><rect x="${W-R+3}" y="${(y-8).toFixed(1)}" width="${R-5}" height="16" rx="3" style="fill:${h.c}"/><text x="${W-R+8}" y="${(y+4).toFixed(1)}" class="ax" style="fill:var(--bg);font-weight:600">${h.t}</text>`})}
 g+=monthTicks(dates,W).map(([i,d])=>`<text x="${X(i)}" y="${H-6}" class="ax" text-anchor="middle">${d.slice(2,4)}.${d.slice(4,6)}</text>`).join('');
 if(opt.vol){const mv=Math.max(...opt.vol.filter(v=>v!==null),1),bw=Math.max(1,(W-L-R)/n*0.7),y0=T+ph+6+volH;
  g+=opt.vol.map((v,i)=>v===null?'':`<rect x="${X(i)-bw/2}" y="${y0-volH*v/mv}" width="${bw}" height="${volH*v/mv}" fill="var(--mute)" opacity=".35"/>`).join('')}
 if(opt.vp){const vp=opt.vp,mx=Math.max(...vp.b,1),pw=(W-L-R)*0.24;vp.b.forEach((x,q)=>{if(!x)return;const y1=Y(vp.lo+vp.st*(q+1)),y2=Y(vp.lo+vp.st*q);g+=`<rect x="${L}" y="${(y1+0.5).toFixed(1)}" width="${(pw*x/mx).toFixed(1)}" height="${Math.max(0.5,y2-y1-1).toFixed(1)}" fill="${q===vp.poc?'var(--mark)':'var(--mute)'}" opacity="${q===vp.poc?0.3:0.16}"/>`})}
 if(opt.cloud){const{A,B:Bc}=opt.cloud;for(let i=0;i<n-1;i++){const a0=A[i],b0=Bc[i],a1=A[i+1],b1=Bc[i+1];if([a0,b0,a1,b1].some(v=>v===null||v===undefined))continue;
  g+=`<polygon points="${X(i).toFixed(1)},${Y(a0).toFixed(1)} ${X(i+1).toFixed(1)},${Y(a1).toFixed(1)} ${X(i+1).toFixed(1)},${Y(b1).toFixed(1)} ${X(i).toFixed(1)},${Y(b0).toFixed(1)}" fill="${a0+a1>=b0+b1?'var(--up)':'var(--dn)'}" opacity=".1"/>`}}
 if(opt.band){const pts=(a,rev)=>{const p=[];a.forEach((v,i)=>{if(v!==null)p.push(X(i).toFixed(1)+','+Y(v).toFixed(1))});return rev?p.reverse():p};
  const up=pts(opt.band.u),dn=pts(opt.band.l,1);if(up.length)g+=`<polygon points="${up.concat(dn).join(' ')}" fill="var(--mark)" opacity=".08"/><polyline points="${up.join(' ')}" fill="none" stroke="var(--mark)" stroke-dasharray="3 3" opacity=".7"/><polyline points="${dn.join(' ')}" fill="none" stroke="var(--mark)" stroke-dasharray="3 3" opacity=".7"/>`}
 if(opt.bars){const bw=Math.max(1,(W-L-R)/n*0.7);g+=opt.bars.map((v,i)=>v===null?'':`<rect x="${X(i)-bw/2}" y="${Math.min(Y(v),Y(0))}" width="${bw}" height="${Math.abs(Y(v)-Y(0))||0.5}" fill="${opt.barc||(v>=0?'var(--up)':'var(--dn)')}" opacity=".55"/>`).join('')}
 if(opt.cd){const bw=Math.max(1.5,(W-L-R)/n*0.62),cd=opt.cd;for(let i=0;i<n;i++){const o=cd.o[i],h=cd.h[i],l=cd.l[i],c=cd.c[i];if([o,h,l,c].some(v=>v===null||v===undefined))continue;
  const col=c>=o?'var(--up)':'var(--dn)',y1=Y(Math.max(o,c)),y2=Y(Math.min(o,c));g+=`<line x1="${X(i)}" x2="${X(i)}" y1="${Y(h)}" y2="${Y(l)}" stroke="${col}"/><rect x="${X(i)-bw/2}" y="${y1}" width="${bw}" height="${Math.max(1,y2-y1)}" fill="${col}"/>`}}
 for(const s of ser){let d='',pen=false;s.v.forEach((v,i)=>{if(v===null||!isFinite(v)){pen=false;return}d+=(pen?'L':'M')+X(i).toFixed(1)+' '+Y(v).toFixed(1);pen=true});
  g+=`<path d="${d}" fill="none" stroke="${s.c}" stroke-width="${s.w||1.4}" stroke-linejoin="round"/>`;
  const li=s.v.map((v,i)=>v!==null&&isFinite(v)?i:-1).filter(i=>i>=0).pop();if(s.end&&li!==undefined)g+=`<circle cx="${X(li)}" cy="${Y(s.v[li])}" r="3" fill="${s.c}"/>`}
 if(opt.marks){opt.marks.forEach((ks,i)=>{if(!ks)return;const base=opt.cd&&opt.cd.l[i]!==null&&opt.cd.l[i]!==undefined?opt.cd.l[i]:opt.mv[i];if(base===null||base===undefined)return;
  ks.forEach((k,j)=>{const[s,c]=MK[k];g+=`<text x="${X(i)}" y="${Math.min(T+ph-2,Y(base)+12+j*10)}" text-anchor="middle" font-size="10" fill="${c}" style="fill:${c}">${s}</text>`})})}
 g+=lab;
 return`<svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" data-l="${L}" data-r="${R}" data-n="${n}">${g}</svg>`;
}
function barSvg(W,H,dates,ser){
 const L=8,R=W<520?46:58,T=8,B=20,n=dates.length,all=ser.flatMap(s=>s.v).filter(v=>v!==null);if(!all.length)return'<p class="hint">데이터 없음</p>';
 const m=Math.max(...all.map(Math.abs),1)*1.08,ph=H-T-B,X=i=>L+(W-L-R)*(i+0.5)/n,Y=v=>T+ph/2-ph/2*v/m,bw=(W-L-R)/n/ser.length*0.8,step=niceStep(m/2);let g='';
 for(let v=-Math.floor(m/step)*step;v<=m;v+=step)g+=`<line x1="${L}" x2="${W-R}" y1="${Y(v)}" y2="${Y(v)}" stroke="${Math.abs(v)<1e-9?'var(--mute)':'var(--rule)'}"/><text x="${W-R+6}" y="${Y(v)+4}" class="ax">${nf(v,0)}</text>`;
 ser.forEach((s,k)=>{g+=s.v.map((v,i)=>v===null?'':`<rect x="${X(i)-bw*ser.length/2+bw*k}" y="${Math.min(Y(v),Y(0))}" width="${bw}" height="${Math.abs(Y(v)-Y(0))||0.5}" fill="${s.c}"/>`).join('')});
 g+=dates.map((d,i)=>i%10===5?`<text x="${X(i)}" y="${H-5}" class="ax" text-anchor="middle">${d.slice(4,6)}.${d.slice(6,8)}</text>`:'').join('');
 return`<svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}">${g}</svg>`;
}
function rangeBar(label,arr,cur,unit){
 const a=arr.filter(v=>v!==null&&isFinite(v)&&v>0);if(!a.length||!isFinite(cur))return`<div class="rb"><div class="rbh"><b>${label}</b><span>값 없음(적자이거나 자료 부족)</span></div></div>`;
 const lo=Math.min(...a,cur),hi=Math.max(...a,cur),s=[...a].sort((x,y)=>x-y),med=s[Math.floor(s.length/2)],pos=v=>(v-lo)/((hi-lo)||1)*100,p=pctOf(a,cur);
 const where=p<25?'1년 중 낮은 편':p>75?'1년 중 높은 편':'1년 중 중간';
 return`<div class="rb"><div class="rbh"><b>${label} ${nf(cur,2)}${unit}</b><span>${where} (하위 ${nf(p,0)}%)</span></div><div class="rbt"><i class="med" style="left:${pos(med)}%"></i><i class="cur" style="left:${pos(cur)}%"></i></div><div class="rbl"><span>최저 ${nf(lo,2)}</span><span>중앙 ${nf(med,2)}</span><span>최고 ${nf(hi,2)}</span></div></div>`;
}
/* ---------- 종목 분석: 보조 지표 ---------- */
/* 일별 데이터는 압축하면서 0.05% 안팎 오차가 생겨, 가격을 보여 줄 때는 호가 단위로 맞춘다 */
const tk=p=>{if(p===null||p===undefined||!isFinite(p))return p;const t=p<2000?1:p<5000?5:p<20000?10:p<50000?50:p<200000?100:p<500000?500:1000;return Math.round(p/t)*t};
const hhv=(a,n)=>a.map((_,i)=>{if(i<n-1)return null;let m=-Infinity;for(let j=i-n+1;j<=i;j++){const v=a[j];if(v===null||v===undefined)return null;if(v>m)m=v}return m});
const llv=(a,n)=>a.map((_,i)=>{if(i<n-1)return null;let m=Infinity;for(let j=i-n+1;j<=i;j++){const v=a[j];if(v===null||v===undefined)return null;if(v<m)m=v}return m});
function stochOf(h,l,c,n=14,s=3){const H1=hhv(h,n),L1=llv(l,n),raw=c.map((v,i)=>v===null||H1[i]===null||L1[i]===null?null:H1[i]>L1[i]?(v-L1[i])/(H1[i]-L1[i])*100:50),k=ma(raw,s);return{k,d:ma(k,s)}}
function atrOf(h,l,c,n=14){let a=null,cnt=0;return c.map((v,i)=>{if(v===null||h[i]===null||l[i]===null)return cnt>=n?a:null;const pc=i>0&&c[i-1]!==null?c[i-1]:v,tr=Math.max(h[i]-l[i],Math.abs(h[i]-pc),Math.abs(l[i]-pc));cnt++;a=a===null?tr:a+(tr-a)/n;return cnt>=n?a:null})}
function ichiOf(h,l,c){const mid=n=>{const H1=hhv(h,n),L1=llv(l,n);return H1.map((x,i)=>x===null||L1[i]===null?null:(x+L1[i])/2)};
 const t=mid(9),k=mid(26),b=mid(52),N=c.length,A=Array(N+26).fill(null),B=Array(N+26).fill(null);
 t.forEach((x,i)=>{if(x!==null&&k[i]!==null)A[i+26]=(x+k[i])/2});b.forEach((x,i)=>{if(x!==null)B[i+26]=x});return{t,k,A,B}}
const hlOf=sr=>({h:sr.close.map((v,i)=>sr.h&&sr.h[i]!==null&&sr.h[i]!==undefined?sr.h[i]:v),l:sr.close.map((v,i)=>sr.l&&sr.l[i]!==null&&sr.l[i]!==undefined?sr.l[i]:v)});
/* 신호가 '처음 생긴 날'(같은 신호가 5일 안에 또 나오면 한 번으로) */
function sigEvents(c,v,rsi,bbL,mh){const m5=ma(c,5),m20=ma(c,20),N=c.length,out=Array(N).fill(null),last={};
 for(let i=1;i<N;i++){const x=c[i],p=c[i-1];if(x===null||p===null)continue;const s=[];
  if(m20[i]!==null&&m20[i-1]!==null&&x>m20[i]&&p<=m20[i-1])s.push('b');
  if(m5[i]!==null&&m20[i]!==null&&m5[i-1]!==null&&m20[i-1]!==null&&m5[i]>m20[i]&&m5[i-1]<=m20[i-1])s.push('g');
  if(i>=120){let mx=-Infinity;for(let j=Math.max(0,i-250);j<i;j++)if(c[j]!==null&&c[j]>mx)mx=c[j];if(x>=mx*0.999)s.push('n')}
  const va=v.slice(Math.max(0,i-20),i).filter(y=>y!==null&&y!==undefined),av=va.length>=10?va.reduce((a,b)=>a+b,0)/va.length:null;if(av&&v[i]!==null&&v[i]>=2*av&&x/p-1>=0.03)s.push('v');
  if(rsi[i]!==null&&rsi[i-1]!==null&&rsi[i]<=30&&rsi[i-1]>30)s.push('r');
  if(bbL[i]!==null&&bbL[i-1]!==null&&x<bbL[i]&&p>=bbL[i-1])s.push('l');
  if(mh[i]!==null&&mh[i-1]!==null&&mh[i]>0&&mh[i-1]<=0)s.push('m');
  const f=s.filter(k=>!(last[k]!==undefined&&i-last[k]<=5));s.forEach(k=>last[k]=i);out[i]=f.length?f:null}
 return out}
function indOf(c){const bb=bollOf(c),e12=ema(c,12),e26=ema(c,26),mac=e12.map((v,i)=>v===null||e26[i]===null?null:v-e26[i]),msig=ema(mac,9);
 return{bb,bbL:bb.m.map((x,i)=>x===null||bb.u[i]===null?null:2*x-bb.u[i]),rsi:rsiOf(c),mac,msig,mh:mac.map((v,i)=>v===null||msig[i]===null?null:v-msig[i])}}
/* 지지·저항: 기간 안에서 주가가 꺾인 고점·저점(앞뒤 k칸보다 높거나 낮은 곳)을 1.5% 안팎으로 묶고, 여러 번 꺾인 가격대를 고른다 */
function srLevels(h,l,c,s,e,k){const piv=[];for(let i=Math.max(s,k);i<e-k;i++){let hi=h[i]!==null,lo=l[i]!==null;for(let j=i-k;j<=i+k&&(hi||lo);j++){if(j===i)continue;if(h[j]!==null&&h[j]>h[i])hi=false;if(l[j]!==null&&l[j]<l[i])lo=false}if(hi)piv.push(h[i]);if(lo)piv.push(l[i])}
 const last=c[e-1];if(last===null||last===undefined||!piv.length)return{up:[],dn:[]};piv.sort((a,b)=>a-b);const tol=last*0.015,cl=[];
 for(const v of piv){const g=cl[cl.length-1];if(g&&v-g.v<=tol){g.s+=v;g.n++;g.v=g.s/g.n}else cl.push({v,s:v,n:1})}
 const pick=a=>{const two=a.filter(x=>x.n>=2).slice(0,2);return two.length?two:a.slice(0,1)};
 return{up:pick(cl.filter(x=>x.v>last*1.003).sort((a,b)=>a.v-b.v)),dn:pick(cl.filter(x=>x.v<last*0.997).sort((a,b)=>b.v-a.v))}}
/* 매물대: 기간 안 거래량을 가격대(24칸)에 나눠 쌓는다(그날 고가~저가에 고르게) */
function vpOf(h,l,v,s,e,nb=24){let lo=Infinity,hi=-Infinity;for(let i=s;i<e;i++){if(l[i]!==null&&l[i]<lo)lo=l[i];if(h[i]!==null&&h[i]>hi)hi=h[i]}if(!(hi>lo))return null;const st=(hi-lo)/nb,b=new Array(nb).fill(0);
 for(let i=s;i<e;i++){const x=v[i];if(!x||h[i]===null||l[i]===null)continue;const a=Math.max(0,Math.min(nb-1,Math.floor((l[i]-lo)/st))),z=Math.max(0,Math.min(nb-1,Math.floor((h[i]-lo)/st)));for(let q=a;q<=z;q++)b[q]+=x/(z-a+1)}
 let poc=0;b.forEach((x,i)=>{if(x>b[poc])poc=i});return{lo,hi,st,b,poc}}

/* ---------- 가격 차트 묶음(종목 분석·시장 탭 공통): 끌어서 이동, 확대·축소, 십자선 ---------- */
const CG={};
const pgInd=()=>Object.assign({bb:0,sig:1,rsi:1,macd:1,sto:0,ichi:0,vp:1,sr:1},S.anaInd||{});
const mxInd=()=>Object.assign({bb:0,rsi:1,macd:0,sto:0,ichi:0,vp:0,sr:0},(S.mk||{}).ind||{});
function pgSeries(sr,tf){const D0=DAILY.dates,c0=sr.close,n0=c0.length,{h:h0,l:l0}=hlOf(sr),o0=c0.map((v,i)=>sr.o&&sr.o[i]!==null&&sr.o[i]!==undefined?sr.o[i]:null);
 if(tf!=='w')return{dates:D0.slice(0,n0),o:o0,h:h0,l:l0,c:c0.slice(),v:sr.vol.slice()};
 const wk=d=>{const t=Date.UTC(+d.slice(0,4),+d.slice(4,6)-1,+d.slice(6,8));return t-((new Date(t).getUTCDay()+6)%7)*864e5};
 const G={dates:[],o:[],h:[],l:[],c:[],v:[]};let key=null,j=-1;
 for(let i=0;i<n0;i++){const c=c0[i];if(c===null)continue;const kk=wk(D0[i]);
  if(kk!==key){key=kk;j++;G.dates.push(D0[i]);G.o.push(o0[i]);G.h.push(h0[i]);G.l.push(l0[i]);G.c.push(c);G.v.push(sr.vol[i]||0)}
  else{G.dates[j]=D0[i];G.h[j]=Math.max(G.h[j],h0[i]);G.l[j]=Math.min(G.l[j],l0[i]);G.c[j]=c;G.v[j]+=sr.vol[i]||0}}
 return G}
/* o: {tf, MAW(이평 기간 3개), per(처음 보여 줄 칸 수), ind(켜진 지표), pre(요소 id 앞글자), idx(지수면 1), volL, ttl, sig} */
function cgMake(key,id,G,o){const N=G.c.length,I=indOf(G.c),X={ma:o.MAW.map(w=>ma(G.c,w)),...I,sto:stochOf(G.h,G.l,G.c),atr:atrOf(G.h,G.l,G.c),ichi:ichiOf(G.h,G.l,G.c)};
 X.sig=o.sig?sigEvents(G.c,G.v,X.rsi,X.bbL,X.mh):Array(N).fill(null);
 const span0=Math.max(10,Math.min(N,o.per||N)),old=CG[key],keep=old&&old.id===id&&old.tf===o.tf&&old.span0===span0;
 return CG[key]={key,id,G,X,N,span0,...o,win:keep?{e:old.win.e>=old.N?N:old.win.e,span:old.win.span}:{e:N,span:span0},hv:null}}
const cgEl=(P,k)=>$(P.pre+k);
function cgZoomTo(P,span,mid){const w=P.win,mn=Math.min(P.tf==='w'?8:20,P.N);span=Math.max(mn,Math.min(P.N,Math.round(span)));
 if(w.e<P.N&&mid!==null&&mid!==undefined)w.e=Math.round(mid+span/2);w.span=span}
function pgPaint(el,fn){if(!el)return;const W=el.clientWidth,Hh=el.clientHeight;if(W>0&&Hh>0)el.innerHTML=fn(W,Hh)+'<div class="xh"></div>'}
function cgDraw(P){if(!P||!cgEl(P,'Price'))return;const{G,X,N,tf}=P,ind=P.ind();
 let{e,span}=P.win;span=Math.max(Math.min(tf==='w'?8:20,N),Math.min(span,N));e=Math.max(span,Math.min(e,N));P.win={e,span};const s=e-span;
 const fut=ind.ichi&&e===N?Math.min(26,Math.max(5,Math.round(span*0.15))):0,n=span+fut;
 const sp=a=>{const r=a.slice(s,e+fut);while(r.length<n)r.push(null);return r};P.view={s,e,n};
 const dates=sp(G.dates).map(d=>d||''),ser=[{v:sp(X.ma[2]),c:'var(--m120)'},{v:sp(X.ma[1]),c:'var(--m60)'},{v:sp(X.ma[0]),c:'var(--m20)'}];
 if(ind.ichi)ser.push({v:sp(X.ichi.t),c:'var(--fo)',w:1},{v:sp(X.ichi.k),c:'var(--in)',w:1});
 const cOnly=G.c.map((v,i)=>G.o[i]===null?v:null);if(cOnly.slice(s,e).some(v=>v!==null))ser.push({v:sp(cOnly),c:'var(--ink)',w:1.8});
 const px=v=>P.idx?nf(v,2):nf(tk(v),0);let hl=[];const vp=ind.vp?vpOf(G.h,G.l,G.v,s,e):null;
 if(ind.sr){const r=srLevels(G.h,G.l,G.c,s,e,tf==='w'?2:5);P.sr=r;
  r.up.forEach(x=>hl.push({v:x.v,t:`${px(x.v)}${x.n>1?` ×${x.n}`:''}`,c:'var(--up)',r:1}));r.dn.forEach(x=>hl.push({v:x.v,t:`${px(x.v)}${x.n>1?` ×${x.n}`:''}`,c:'var(--dn)',r:1}))}
 else{const w=G.c.slice(s,e).filter(v=>v!==null);if(w.length){const a=Math.max(...w),b=Math.min(...w);hl=[{v:a,t:'기간 최고 '+px(a),c:'var(--up)'},{v:b,t:'기간 최저 '+px(b),c:'var(--dn)'}]}}
 const marks=ind.sig&&P.sig&&tf==='d'?sp(X.sig).map(a=>{const f=a?a.filter(k=>MARKK.includes(k)):[];return f.length?f:null}):null;
 const el=cgEl(P,'Price');pgPaint(el,(W,Hh)=>lineSvg(W,Hh,dates,ser,{vol:G.v.some(v=>v)?sp(G.v):null,hl,vp,cd:{o:sp(G.o),h:sp(G.h),l:sp(G.l),c:sp(G.c)},band:ind.bb?{u:sp(X.bb.u),l:sp(X.bbL)}:null,cloud:ind.ichi?{A:sp(X.ichi.A),B:sp(X.ichi.B)}:null,marks,mv:sp(G.c)}));
 const sv=el.querySelector('svg'),R0=sv?+sv.dataset.r:0;
 pgPaint(cgEl(P,'Rsi'),(W,Hh)=>lineSvg(W,Hh,dates,[{v:sp(X.rsi),c:'var(--ink)',w:1.4}],{lo:0,hi:100,hl:[{v:70,t:'70',c:'var(--up)'},{v:30,t:'30',c:'var(--dn)'}],minR:R0}));
 pgPaint(cgEl(P,'Sto'),(W,Hh)=>lineSvg(W,Hh,dates,[{v:sp(X.sto.k),c:'var(--ink)',w:1.4},{v:sp(X.sto.d),c:'var(--mark)',w:1.2}],{lo:0,hi:100,hl:[{v:80,t:'80',c:'var(--up)'},{v:20,t:'20',c:'var(--dn)'}],minR:R0}));
 pgPaint(cgEl(P,'Macd'),(W,Hh)=>lineSvg(W,Hh,dates,[{v:sp(X.mac),c:'var(--ink)',w:1.4},{v:sp(X.msig),c:'var(--mark)',w:1.2}],{bars:sp(X.mh),zero:1,minR:R0}));
 cgLegend(P);cgHover(P,P.hv)}
function cgLegend(P){const ind=P.ind(),{tf,MAW}=P,{s,e}=P.view,u=tf==='w'?'주':'일',cnt={},vc=['m20','m60','m120'],sg=ind.sig&&P.sig&&tf==='d';
 if(sg)for(let i=s;i<e;i++){const a=P.X.sig[i];if(a)a.forEach(k=>cnt[k]=(cnt[k]||0)+1)}
 const lg=cgEl(P,'Leg');if(lg)lg.innerHTML=`<i style="--c:var(--up)"></i>상승 봉<i style="--c:var(--dn)"></i>하락 봉${MAW.map((w,k)=>`<i style="--c:var(--${vc[k]})"></i>${w}${u}선`).join('')}<i style="--c:var(--mute);opacity:.4"></i>${P.volL}`
  +(ind.bb?'<i style="--c:var(--mark);opacity:.6"></i>볼린저(20·2σ)':'')+(ind.ichi?'<i style="--c:var(--fo)"></i>전환선<i style="--c:var(--in)"></i>기준선<i style="--c:var(--up);opacity:.35"></i>구름':'')
  +(ind.vp?'<i style="--c:var(--mark);opacity:.4"></i>매물대':'')+(ind.sr?'<i style="--c:var(--up)"></i>저항(오른쪽 빨간 이름표)<i style="--c:var(--dn)"></i>지지(파란 이름표)':'')
  +(sg?[...MARKK].map(k=>`<span class="mk"><b style="color:${MK[k][1]}">${MK[k][0]}</b>${MK[k][2]} ${cnt[k]||0}</span>`).join(''):'');
 const t=cgEl(P,'Title'),d=a=>a?a.slice(2,4)+'.'+a.slice(4,6)+'.'+a.slice(6,8):'';if(t)t.textContent=`${P.ttl} (${P.idx?'':tf==='w'?'주봉 · ':'일봉 · '}${d(P.G.dates[s])} ~ ${d(P.G.dates[e-1])})`}
function pgIdx(el,x){const sv=el&&el.querySelector('svg');if(!sv)return null;const r=sv.getBoundingClientRect(),L=+sv.dataset.l,R=+sv.dataset.r,n=+sv.dataset.n;
 return Math.max(0,Math.min(n-1,Math.round((x-r.left-L)/Math.max(1,r.width-L-R)*(n-1))))}
function cgHover(P,j){if(!P||!P.view)return;const{s,e}=P.view,on=j!==null&&j!==undefined;let i=on?s+j:e-1;if(i>=e)i=e-1;P.hv=on?j:null;
 const wrap=cgEl(P,'Wrap');if(wrap)wrap.querySelectorAll('.ch').forEach(el=>{const sv=el.querySelector('svg'),xh=el.querySelector('.xh');if(!sv||!xh)return;if(!on){xh.style.display='none';return}
  const L=+sv.dataset.l,R=+sv.dataset.r,n=+sv.dataset.n,W=sv.getBoundingClientRect().width;xh.style.display='block';xh.style.left=(L+(W-L-R)*(i-s)/Math.max(1,n-1)).toFixed(1)+'px'});
 const{G,X,MAW,tf}=P,ind=P.ind(),d=G.dates[i],c=G.c[i],pc=i>0?G.c[i-1]:null,ch=c!==null&&pc?(c/pc-1)*100:null;
 const f0=v=>v===null||v===undefined||!isFinite(v)?'–':nf(v,P.idx||Math.abs(v)<100?2:0),pf=v=>v===null?'':`<span class="${v>0?'up':v<0?'dn':''}">${v>0?'+':''}${nf(v,2)}%</span>`,fp=v=>P.idx?f0(v):f0(tk(v));
 const parts=[`<b>${d?d.slice(2,4)+'.'+d.slice(4,6)+'.'+d.slice(6,8):''}${tf==='w'?' 주':''}${on?'':' (마지막)'}</b>`];
 if(G.o[i]!==null)parts.push(G.h[i]===G.l[i]?`시 ${fp(G.o[i])}`:`시 ${fp(G.o[i])} 고 ${fp(G.h[i])} 저 ${fp(G.l[i])}`);parts.push(`종 <b>${fp(c)}</b> ${pf(ch)}`);
 if(G.v[i])parts.push(`${P.volL} ${nf(G.v[i],0)}`);parts.push(MAW.map((w,k)=>`${w}${tf==='w'?'주':'일'} ${f0(X.ma[k][i])}`).join(' '));
 if(ind.rsi&&X.rsi[i]!==null)parts.push(`RSI ${nf(X.rsi[i],0)}`);if(ind.sto&&X.sto.k[i]!==null)parts.push(`스토캐스틱 ${nf(X.sto.k[i],0)}/${X.sto.d[i]===null?'–':nf(X.sto.d[i],0)}`);
 if(ind.macd&&X.mac[i]!==null)parts.push(`MACD ${f0(X.mac[i])}`);if(X.atr[i]!==null)parts.push(`ATR ${f0(X.atr[i])}`);
 const sg=P.sig?X.sig[i]:null;if(sg)parts.push(sg.map(k=>`<span style="color:${MK[k][1]}">${MK[k][0]}</span>${MK[k][2]}`).join(' '));
 const hv=cgEl(P,'Hv');if(hv)hv.innerHTML=parts.join('<span class="sep">·</span>')}
function cgBind(P){const wrap=cgEl(P,'Wrap');if(!wrap)return;const pts=new Map();let drag=null,pinch=null,raf=0;
 const redraw=()=>{if(!raf)raf=requestAnimationFrame(()=>{raf=0;cgDraw(P)})},chartOf=t=>t&&t.closest?t.closest('.ch'):null;
 wrap.addEventListener('pointerdown',ev=>{const el=chartOf(ev.target);if(!el)return;pts.set(ev.pointerId,{x:ev.clientX,y:ev.clientY});
  if(pts.size===2){const[a,b]=[...pts.values()];pinch={d:Math.hypot(a.x-b.x,a.y-b.y)||1,span:P.win.span,mid:P.win.e-P.win.span/2};drag=null;return}
  const sv=el.querySelector('svg');if(!sv)return;const r=sv.getBoundingClientRect();
  drag={x:ev.clientX,e:P.win.e,moved:false,pw:Math.max(50,r.width-(+sv.dataset.l)-(+sv.dataset.r)),el};try{wrap.setPointerCapture(ev.pointerId)}catch(_){}});
 wrap.addEventListener('pointermove',ev=>{if(pts.has(ev.pointerId))pts.set(ev.pointerId,{x:ev.clientX,y:ev.clientY});
  if(pinch&&pts.size>=2){const[a,b]=[...pts.values()],d=Math.hypot(a.x-b.x,a.y-b.y);cgZoomTo(P,pinch.span/(d/pinch.d),pinch.mid);redraw();return}
  if(drag){const dx=ev.clientX-drag.x;if(Math.abs(dx)>6)drag.moved=true;if(drag.moved){P.win.e=drag.e-Math.round(dx/drag.pw*P.win.span);redraw();return}}
  if(ev.pointerType==='mouse'&&!drag){const el=chartOf(ev.target);if(el)cgHover(P,pgIdx(el,ev.clientX))}});
 const end=ev=>{pts.delete(ev.pointerId);if(pts.size<2)pinch=null;if(drag&&!drag.moved&&ev.type==='pointerup')cgHover(P,pgIdx(drag.el,ev.clientX));if(!pts.size)drag=null};
 wrap.addEventListener('pointerup',end);wrap.addEventListener('pointercancel',end);
 wrap.addEventListener('pointerleave',ev=>{if(ev.pointerType==='mouse'&&!drag)cgHover(P,null)});
 wrap.addEventListener('wheel',ev=>{const horiz=Math.abs(ev.deltaX)>Math.abs(ev.deltaY);if(!ev.ctrlKey&&!horiz)return;ev.preventDefault();
  if(horiz)P.win.e+=Math.round(ev.deltaX/40*Math.max(1,P.win.span/60));else cgZoomTo(P,P.win.span*(ev.deltaY>0?1.15:1/1.15),P.win.e-P.win.span/2);redraw()},{passive:false});
 const ro=new ResizeObserver(()=>cgDraw(P));ro.observe(wrap);anaObs.push(ro)}
/* 차트 위 버튼: ＋·－·최근 (data-cg = 묶음 이름) */
document.addEventListener('click',e=>{const az=e.target.closest('[data-az]');if(!az)return;const P=CG[az.dataset.cg];if(!P)return;const w=P.win,k=az.dataset.az;
 if(k==='now'){w.e=P.N;w.span=P.span0}else cgZoomTo(P,w.span*(k==='in'?1/1.5:1.5),w.e-w.span/2);cgDraw(P)});
const zoomBtns=key=>`<span class="grp"><button type="button" data-cg="${key}" data-az="out" aria-label="축소">－</button><button type="button" data-cg="${key}" data-az="in" aria-label="확대">＋</button><button type="button" data-cg="${key}" data-az="now">최근</button></span>`;
const subCharts=(pre,ind)=>(ind.rsi?`<div class="lg sub">RSI(14) · 70 이상 과열, 30 이하 과매도</div><div class="ch" id="${pre}Rsi" style="height:100px"></div>`:'')
 +(ind.sto?`<div class="lg sub"><i style="--c:var(--ink)"></i>스토캐스틱 %K(14·3)<i style="--c:var(--mark)"></i>%D(3) · 80 이상 과열, 20 이하 과매도</div><div class="ch" id="${pre}Sto" style="height:100px"></div>`:'')
 +(ind.macd?`<div class="lg sub"><i style="--c:var(--ink)"></i>MACD(12·26)<i style="--c:var(--mark)"></i>시그널(9)<i style="--c:var(--up);opacity:.55"></i>차이</div><div class="ch" id="${pre}Macd" style="height:110px"></div>`:'');
const CG_HINT='차트를 좌우로 끌면 기간이 움직이고, 두 손가락으로 벌리거나 오므리면 확대·축소됩니다(PC는 Ctrl+마우스 휠, 또는 ＋·－ 버튼). 차트를 누르거나 마우스를 올리면 그날 값이 차트 위에 나옵니다.';

/* ================= 퀀트 검증실 =================
   DB증권 「금융 AI '딸깍'의 무게」(ACM ICAIF 2026 정리)에서 가져온 점검 네 가지를 개인 검색기 크기로 옮긴 것:
   1) 다중 검정 보정(디플레이티드 샤프의 생각): 여러 조건을 시험할수록 우연히 좋아 보이는 전략이 나오므로, 시험 횟수만큼 기준을 높인다
   2) 실현 손익 기반 신뢰 가드레일(Conformal Trust Control): 끝난 거래의 성과로 전략 신뢰 계수를 조절, 0이면 대형주 바구니로 돌아간다
   3) 실질 분산(STRAPSim + 수익률 상관 4사분면): 전략끼리 담은 종목과 성과가 사실상 같은지
   4) 국면 조건화(REGIMERANK의 생각): 추세×변동성 4국면에서 어떤 팩터가 통했는지 */
const hashStr=t=>{let h=5381;for(let i=0;i<t.length;i++)h=((h<<5)+h+t.charCodeAt(i))|0;return(h>>>0).toString(36)};
function noteTrial(){try{const k=hashStr(JSON.stringify([S.conds.filter(c=>FM[c.k]&&(FM[c.k].u==='b'||fin(c.min)||fin(c.max))).map(c=>[c.k,c.min,c.max,c.v]),WG.map(([,k])=>+S.w[k]||0),S.mkt,S.exPref,S.exSpac,S.exLoss]));
 if(!Array.isArray(S.trials))S.trials=[];if(!S.trials.includes(k)){S.trials.push(k);if(S.trials.length>500)S.trials.shift();save()}}catch(_){}}
/* 표준정규 분위수(Acklam 근사) */
function normInv(p){const a=[-39.69683028665376,220.9460984245205,-275.9285104469687,138.357751867269,-30.66479806614716,2.506628277459239],b=[-54.47609879822406,161.5858368580409,-155.6989798598866,66.80131188771972,-13.28068155288572],c=[-.007784894002430293,-.3223964580411365,-2.400758277161838,-2.549732539343734,4.374664141464968,2.938163982698783],d=[.007784695709041462,.3224671290700398,2.445134137142996,3.754408661907416];
 const q=Math.min(p,1-p);let x;if(q<0.02425){const t=Math.sqrt(-2*Math.log(q));x=(((((c[0]*t+c[1])*t+c[2])*t+c[3])*t+c[4])*t+c[5])/((((d[0]*t+d[1])*t+d[2])*t+d[3])*t+1)}
 else{const t=q-0.5,r=t*t;x=(((((a[0]*r+a[1])*r+a[2])*r+a[3])*r+a[4])*r+a[5])*t/(((((b[0]*r+b[1])*r+b[2])*r+b[3])*r+b[4])*r+1)}return p<0.5?(q<0.02425?x:x):-x}
const meanOf=a=>a.length?a.reduce((x,y)=>x+y,0)/a.length:null,sdOf=a=>{const m=meanOf(a);return a.length>1?Math.sqrt(a.reduce((x,y)=>x+(y-m)*(y-m),0)/(a.length-1)):null};
/* 날짜별 전략 수익(20일, 비용 차감)과 대형주 동일 비중 대비 초과 */
function exSeries(pk){const{N,f}=H,EB=ewBench(),r20=f._r20,out=Array(N).fill(null);if(!pk)return out;
 for(let n=0;n<N;n++){const ms=pk[n];if(!ms||!ms.length)continue;let s=0,c=0;for(const m of ms){const v=r20[m*N+n];if(!isNaN(v)){s+=v;c++}}const e=EB[20]?EB[20][n]:null;if(c&&e!==null)out[n]={r:s/c-COST,ex:s/c-COST-e}}
 return out}
/* 1) 통계 신뢰도: 2주 간격 표본의 20일 수익은 반씩 겹치므로 실질 표본 수는 절반으로 본다 */
function sigStat(ser){const ex=ser.filter(x=>x).map(x=>x.ex);if(ex.length<20)return null;const m=meanOf(ex),sd=sdOf(ex),ne=ex.length/(20/(HIST.step||10)),t=sd>0?m/(sd/Math.sqrt(ne)):0;
 const hy={};ser.forEach((x,n)=>{if(!x)return;const d=HIST.dates[n],k=d.slice(0,4)+(d.slice(4,6)<='06'?'a':'b');(hy[k]=hy[k]||[]).push(x.ex)});const hv=Object.values(hy).filter(a=>a.length>=4);
 return{m,t,n:ex.length,hw:hv.filter(a=>meanOf(a)>0).length,hn:hv.length,shp:sd>0?m/sd*Math.sqrt(250/20):0}}
/* 2) 신뢰 가드레일: 앞 2년(52개 시점)으로 손실 예산(초과 수익 하위 10%)을 정하고, 끝난 최근 26개 시점에서 예산을 넘긴 비율이 10%를 넘으면 신뢰 계수를 낮춘다 */
const GR_WARM=52,GR_WIN=26,GR_EPS=0.10;
function guardOf(ser){const idx=[];ser.forEach((x,n)=>{if(x)idx.push(n)});if(idx.length<GR_WARM+20)return null;
 const warm=idx.slice(0,GR_WARM).map(n=>ser[n].ex).sort((a,b)=>a-b),c=warm[Math.floor(warm.length*GR_EPS)];
 const lam=n=>{const done=idx.filter(k=>k<=n-2&&k>=n-2-GR_WIN*1.2).slice(-GR_WIN).map(k=>ser[k].ex);if(done.length<10)return 1;const b=done.filter(v=>v<c).length/done.length;return b<=GR_EPS?1:Math.max(0,1-(b-GR_EPS)/0.2)};
 const raw=[],grd=[];let pl=null,miss=0,save1=0;
 for(const n of idx.slice(GR_WARM)){const l=lam(n),e=ser[n].ex,cost=pl===null?0:Math.abs(l-pl)*COST;pl=l;raw.push(e);const g=l*e-cost;grd.push(g);if(e>g)miss+=e-g;else save1+=g-e}
 const w5=a=>{const b=a.slice().sort((x,y)=>x-y);const k=Math.max(1,Math.floor(b.length*0.05));return meanOf(b.slice(0,k))};
 const nowL=lam(HIST.dates.length+1);
 return{c,now:nowL,br:raw.filter(v=>v<c).length/raw.length,bg:grd.filter(v=>v<c).length/grd.length,mr:meanOf(raw),mg:meanOf(grd),wr:w5(raw),wg:w5(grd),n:raw.length,opp:miss,sav:save1}}
let GDC=null;
function guardAll(){if(!H||!PPICK)return null;if(GDC&&GDC.pk===PPICK)return GDC.g;GDC={pk:PPICK,g:P.map((p,i)=>guardOf(exSeries(PPICK[i])))};return GDC.g}
/* 가드레일 사용 중이면 전략 이름 옆에 '신뢰 0.35 · 비중 35%' 꼬리표 */
function guardTag(i){if(!S.guard)return'';const g=(guardAll()||[])[i];if(!g)return'';const l=g.now;
 return` <em class="tag ${l>=0.999?'':l<=0.001?'dn':'gw'}" title="5년 재현 기준 신뢰 계수. 이 전략 ${nf(l*100,0)}% + 대형주 동일 비중 ${nf(100-l*100,0)}%로 나눠 담는 것을 뜻합니다">${l>=0.999?'신뢰 정상':l<=0.001?'신뢰 0 · 쉬기':`신뢰 ${nf(l,2)} · 비중 ${nf(l*100,0)}%`}</em>`}
/* 3) 종목 유사도(STRAPSim 방식): 규모·가치·수익성·배당·변동성·모멘텀을 표준화한 거리 + 같은 테마면 더 비슷하게 */
let QSIM=null;
function simPrep(){if(QSIM&&QSIM.D===D)return QSIM;const keys=[['시가총액(억)',v=>Math.log10(Math.max(v,1))],['PBR',v=>v>0?1/v:null],['PER',v=>v>0?1/v:0],['ROE',v=>v],['배당수익률',v=>v],['변동성60일',v=>v],['수익률6M',v=>v],['수익률12M',v=>v]];
 const st=keys.map(([k,fn])=>{const a=D.map(o=>fin(o[k])?fn(o[k]):null).filter(v=>v!==null&&isFinite(v)).sort((x,y)=>x-y);const lo=a[Math.floor(a.length*0.01)],hi=a[Math.floor(a.length*0.99)],cl=a.map(v=>Math.min(hi,Math.max(lo,v)));return{k,fn,lo,hi,m:meanOf(cl),s:sdOf(cl)||1}});
 const vec=new Map(),th=new Map();for(const o of D){vec.set(o['종목코드'],st.map(q=>{const v=fin(o[q.k])?q.fn(o[q.k]):null;return v===null||!isFinite(v)?0:(Math.min(q.hi,Math.max(q.lo,v))-q.m)/q.s}))}
 try{for(const[nm,list]of themeList())for(const o of (themeMembers(list).out||[]))if(o&&o['종목코드'])(th.get(o['종목코드'])||th.set(o['종목코드'],new Set()).get(o['종목코드'])).add(nm)}catch(_){}
 return QSIM={D,vec,th,dim:keys.length}}
function stockSim(a,b){if(a===b)return 1;const Q=simPrep(),x=Q.vec.get(a),y=Q.vec.get(b);if(!x||!y)return 0;let d=0;for(let i=0;i<x.length;i++)d+=(x[i]-y[i])**2;let s=Math.exp(-d/(2*Q.dim*0.5));
 const ta=Q.th.get(a),tb=Q.th.get(b);if(ta&&tb&&[...ta].some(t=>tb.has(t)))s=0.6+0.4*s;return s}
function strapSim(A,B){if(!A.length||!B.length)return 0;const wa=new Map(A.map(c=>[c,1/A.length])),wb=new Map(B.map(c=>[c,1/B.length]));let sc=0;
 for(const c of A)if(wb.has(c)){const m=Math.min(wa.get(c),wb.get(c));sc+=m;wa.set(c,wa.get(c)-m);wb.set(c,wb.get(c)-m)}
 const pr=[];for(const a of A)for(const b of B)if(a!==b)pr.push([stockSim(a,b),a,b]);pr.sort((x,y)=>y[0]-x[0]);
 for(const[sv,a,b]of pr){const x=wa.get(a),y=wb.get(b);if(x<=1e-9||y<=1e-9)continue;const m=Math.min(x,y);sc+=sv*m;wa.set(a,x-m);wb.set(b,y-m)}return sc}
function picksToday(p,raw){const e=raw?p:EP(p),cs=toConds(e.c).filter(c=>cols.has(c.k)&&(FM[c.k].u==='b'||fin(c.min)||fin(c.max)));
 let u=D.filter(o=>o['우선주']!==1&&o['스팩']!==1);for(const c of cs)u=u.filter(o=>pass(o,c));scoreW(u,e.w);return u.sort((a,b)=>b._s-a._s).slice(0,20).map(o=>o['종목코드'])}
function corrOf(a,b){const x=[],y=[];a.forEach((v,i)=>{if(v&&b[i]){x.push(v.ex);y.push(b[i].ex)}});if(x.length<20)return null;const mx=meanOf(x),my=meanOf(y);let sxy=0,sx=0,sy=0;for(let i=0;i<x.length;i++){sxy+=(x[i]-mx)*(y[i]-my);sx+=(x[i]-mx)**2;sy+=(y[i]-my)**2}return sx&&sy?sxy/Math.sqrt(sx*sy):null}
/* 4) 국면별 팩터: 추세(코스피 60일선 위·아래) × 변동성(전 종목 60일 변동성 중앙값이 5년 중앙값보다 높은지) */
let QFM=null;
const QFACT=[['PBR 낮음','PBR',1,1],['PER 낮음(흑자)','PER',1,1],['ROE 높음','ROE',0],['배당 높음','배당수익률',0],['이익 성장','이익성장률',0],['6개월 모멘텀','수익률6M',0],['52주 고가 근접','52주고가대비',0],['1개월 낙폭(되돌림)','수익률1M',1],['저변동성','변동성60일',1],['수급 강도','수급강도20일',0],['RSI 낮음','RSI14',1],['소형주','시가총액(억)',1]];
function volOfDate(n){const{N,M,f,pref,spac}=H,v=f['변동성60일'],a=[];if(!v)return null;for(let m=0;m<M;m++){if(pref[m]||spac[m])continue;const x=v[m*N+n];if(isFinite(x))a.push(x)}a.sort((x,y)=>x-y);return a.length?a[a.length>>1]:null}
function factorMap(){if(QFM)return QFM;const{N,M,f,pref,spac}=H,r20=f._r20,liq=f['거래대금20일(억)'],REG=HIST.regime||[];
 const vols=[...Array(N).keys()].map(volOfDate),vs=vols.filter(v=>v!==null).sort((a,b)=>a-b),vmid=vs[vs.length>>1];
 const reg=n=>{const t=REG[n],v=vols[n];if(!t||v===null)return null;return(t>0?0:2)+(v>vmid?1:0)};  // 0 상승·안정 1 상승·불안 2 하락·안정 3 하락·불안
 const acc=QFACT.map(()=>[[],[],[],[]]),all=QFACT.map(()=>[]),cnt=[0,0,0,0];
 for(let n=0;n<N;n++){const g=reg(n);if(g===null)continue;const U=[];for(let m=0;m<M;m++){if(pref[m]||spac[m])continue;const i=m*N+n;if(isNaN(r20[i])||!(liq&&liq[i]>=10))continue;U.push(i)}if(U.length<200)continue;cnt[g]++;
  const um=meanOf(U.map(i=>r20[i]));
  QFACT.forEach(([,k,asc,pos],q)=>{const v=f[k];if(!v)return;const ok=U.filter(i=>isFinite(v[i])&&(!pos||v[i]>0)).sort((a,b)=>asc?v[a]-v[b]:v[b]-v[a]);if(ok.length<100)return;const top=ok.slice(0,Math.floor(ok.length/5)),sp=meanOf(top.map(i=>r20[i]))-um;acc[q][g].push(sp);all[q].push(sp)})}
 return QFM={vmid,cnt,acc,all,reg}}
function curQReg(){const t=curRegime();if(!t||!QFM)return null;const v=D.map(o=>o['변동성60일']).filter(fin).sort((a,b)=>a-b);if(!v.length)return null;return(t>0?0:2)+(v[v.length>>1]>QFM.vmid?1:0)}
function renderQV(){const el=$('qvBody');if(!el)return;if(!H||!PPICK){el.innerHTML='<p class="hint">과거 데이터를 푸는 중입니다…</p>';return}
 const K=Math.max(P.length,P.length+((S.trials||[]).length)),tstar=-normInv(0.05/(2*K)),pct=v=>v===null||v===undefined?'–':`<span class="${v>0?'up':v<0?'dn':''}">${v>0?'+':''}${nf(v,2)}%</span>`;
 const curPk=[];perfFor(S.conds,S.w,{...S,reg:0},curPk);
 const rows=[{nm:'현재 조건',ser:exSeries(curPk),cur:1},...P.map((p,i)=>({nm:p.n,p,ser:exSeries(PPICK[i])}))];
 rows.forEach(r=>{r.st=sigStat(r.ser);r.gd=guardOf(r.ser)});
 const verdict=st=>!st?'<span class="pempty">표본 부족</span>':st.t>=tstar?'<b class="up">우연 아님</b><small>시험 횟수 보정 후에도 유의</small>':st.t>=1.96?'<b>우연일 수 있음</b><small>보정 전에만 유의</small>':st.t<=-1.96?'<b class="dn">오히려 나쁨</b><small>대형주보다 유의하게 낮음</small>':'<span class="pempty">우연과 구분 안 됨</span>';
 const t1=`<h4>1. 과적합 점검 — 시험을 많이 할수록 기준이 높아집니다</h4>
 <p class="hint">여러 조건을 고쳐 볼수록 순전히 우연으로 좋아 보이는 조합이 나옵니다(P-해킹). 그래서 지금까지 이 기기에서 시험해 본 조건 수(기본 전략 ${P.length}개 + 직접 고친 조건 ${(S.trials||[]).length}개 = ${K}개)만큼 통과 기준을 높였습니다(본페로니 보정, t ≥ ${nf(tstar,2)}). 기준은 대형주 동일 비중 대비 20일 초과 수익이고, 2주 간격 표본은 20일 수익이 반씩 겹치므로 표본 수를 절반으로 봤습니다.</p>
 <div class="scroll"><table class="ptbl qt"><thead><tr><th>전략</th><th>대형주 대비 20일 초과</th><th>t값</th><th>반기별로 이긴 횟수</th><th>판정</th></tr></thead><tbody>${rows.map(r=>`<tr class="${r.cur?'cur':''}"><td class="nm"><b>${esc(r.nm)}</b>${r.p&&r.p.main?' <em class="tag rec">Claude 추천</em>':''}</td><td>${r.st?pct(r.st.m):'–'}</td><td>${r.st?nf(r.st.t,2):'–'}</td><td>${r.st?`${r.st.hw}/${r.st.hn}`:'–'}</td><td>${verdict(r.st)}</td></tr>`).join('')}</tbody></table></div>`;
 const lamTxt=l=>l>=0.999?'<b class="up">1.0 정상</b>':l<=0.001?'<b class="dn">0 · 쉬기</b>':`<b>${nf(l,2)} 줄이기</b>`;
 const TR=PERF&&PERF.trust,dd2=x=>String(x||'').replace(/(\d{4})(\d{2})(\d{2})/,'$1.$2.$3');
 const live=TR&&TR.rows&&TR.rows.length?`<h5>실제 기록 — ${dd2(TR.since)}부터 매일 남긴 신뢰 계수와 20일 뒤 실제 결과</h5>
 <p class="hint">가드레일을 쓸지는 위 5년 재현만으로 정해도 됩니다. 다만 추천 전략은 그 5년을 보고 고른 것이라, 같은 5년으로 다시 채점하면 좋게 나오기 쉽습니다(과적합). 그래서 규칙을 정한 뒤에 생긴, 아무도 미리 볼 수 없었던 날들로만 '과거 재현과 같은 성격으로 작동하는지'를 확인합니다. 실제 수집 데이터(빠진 날, 그날 기준 대형주, 그날 실제 추천 종목)도 그대로 반영됩니다. 같은 전략의 20일 결과는 날마다 겹치므로, 한 달치 기록은 독립적인 결과로 치면 한 번에 가깝습니다. 기록 파일: 설치 폴더의 '신뢰계수_기록.csv'.</p>
 <div class="scroll"><table class="ptbl qt"><thead><tr><th>전략</th><th>오늘 신뢰 계수</th><th>결과 나온 날</th><th>대형주 대비 평균<small>그대로 → 가드레일</small></th><th>예산 넘긴 비율<small>그대로 → 가드레일</small></th><th>가장 나빴던 날<small>그대로 → 가드레일</small></th><th>5년 재현과 비교</th></tr></thead><tbody>${TR.rows.map(r=>{const ok=r.closed>0,mo=r.months||0,rp=(rows.find(x=>x.p&&x.p.id===r.id)||{}).gd,sg=v=>v>0.05?1:v<-0.05?-1:0;
  const same=rp&&ok?(sg(r.bg-r.br)===sg(rp.bg*100-rp.br*100)||sg(r.bg-r.br)===0)&&sg(r.gworst-r.worst)>=0:null;
  const vd=!ok?'<span class="pempty">결과 기다리는 중(첫 결과는 약 한 달 뒤)</span>':!rp?'<span class="pempty">5년 재현 결과 없음</span>':`${same?'<b class="up">같은 성격</b><small>손실을 줄이는 쪽으로 작동</small>':'<b class="dn">다르게 작동</b><small>과거 재현과 방향이 다름</small>'}<small>기록 ${nf(mo,1)}개월${mo<3?' · 아직 참고 수준':mo<12?' · 방향을 보는 정도':''}</small>`;
  return`<tr><td class="nm"><b>${esc(r.n)}</b></td><td>${lamTxt(r.lam)}</td><td>${r.closed}일</td>${ok?`<td>${pct(r.raw)} → ${pct(r.grd)}</td><td>${nf(r.br,0)}% → <b>${nf(r.bg,0)}%</b></td><td>${pct(r.worst)} → ${pct(r.gworst)}</td>`:'<td>–</td><td>–</td><td>–</td>'}<td>${vd}</td></tr>`}).join('')}</tbody></table></div>`:`<p class="hint">실제 기록: 이 판부터 검색기가 수집할 때마다 전략별 신뢰 계수를 '신뢰계수_기록.csv'에 남기고, 20거래일 뒤 실제 결과를 채웁니다. 첫 결과는 약 한 달 뒤, 판정은 6개월쯤 뒤에 이 자리에 나옵니다.</p>`;
 const gm=rows.filter(r=>r.p&&r.p.main&&r.gd).map(r=>r.gd),gsum=gm.length?`<p class="qsum">5년 재현 결과(추천 전략 ${gm.length}개 평균): 가드레일을 쓰면 최악 5% 평균이 ${pct(meanOf(gm.map(g=>g.wr)))} → ${pct(meanOf(gm.map(g=>g.wg)))}로 줄고, 평균 초과는 ${pct(meanOf(gm.map(g=>g.mr)))} → ${pct(meanOf(gm.map(g=>g.mg)))}로 줄었습니다. <b>하락 방어를 더 원하면 켜고, 수익을 우선하면 끄세요.</b> 월간 추천에는 적용하지 않습니다(한 달마다 바꾸는 월간 추천 규칙에 대 보니 켰을 때 연 수익이 약 3%p 줄고 최대 낙폭은 오히려 커졌습니다).</p>
 <div class="fctl"><span class="grp"><button type="button" data-guard="0" aria-pressed="${!S.guard}">가드레일 끄기(수익 우선)</button><button type="button" data-guard="1" aria-pressed="${!!S.guard}">가드레일 켜기(하락 방어 우선)</button></span></div>
 <p class="hint">켜면 과거 성과 표와 종목 분석 '전략 점검'의 전략 이름 옆에 지금 신뢰 계수와 권장 비중이 나옵니다(예: 신뢰 0.35 · 비중 35% → 이 전략 35%, 나머지 65%는 대형주 동일 비중). 검색 결과 자체는 바뀌지 않습니다.</p>`:'';
 const t2=`<h4>2. 신뢰 가드레일 — 최근 실제 성과가 나빠지면 비중을 줄입니다</h4>
 <p class="hint">앞 2년(52개 시점)의 대형주 대비 초과 수익 하위 10%를 '손실 예산'으로 정하고, 이미 끝난 최근 26개 시점(약 1년)에서 예산을 넘긴 비율이 10%를 넘으면 신뢰 계수를 낮춥니다(30% 이상이면 0). 신뢰 계수가 0.6이면 이 전략에 60%, 나머지 40%는 대형주 동일 비중에 두는 식입니다. 모델을 다시 맞추지 않고 끝난 결과만 보고 조절하므로, 과거에 맞춘 값이 국면이 바뀌어 안 맞을 때 피해를 줄여 줍니다. 대신 위반 횟수만 줄일 뿐 한 번의 큰 손실은 막지 못하고, 강세장에서는 덜 버는 기회비용이 생깁니다. 비중을 바꿀 때마다 0.3%의 비용을 뺐습니다.</p>${gsum}
 <div class="scroll"><table class="ptbl qt"><thead><tr><th>전략</th><th>지금 신뢰 계수</th><th>예산 넘긴 비율<small>그대로 → 가드레일</small></th><th>평균 초과<small>그대로 → 가드레일</small></th><th>최악 5% 평균<small>그대로 → 가드레일</small></th></tr></thead><tbody>${rows.map(r=>{const g=r.gd;return`<tr class="${r.cur?'cur':''}"><td class="nm"><b>${esc(r.nm)}</b>${g?`<small>손실 예산 ${nf(g.c,2)}% · 시험 ${g.n}개 시점</small>`:''}</td>${g?`<td>${lamTxt(g.now)}</td><td>${nf(g.br*100,0)}% → <b>${nf(g.bg*100,0)}%</b></td><td>${pct(g.mr)} → ${pct(g.mg)}</td><td>${pct(g.wr)} → ${pct(g.wg)}</td>`:'<td colspan="4"><span class="pempty">표본 부족(통과 종목이 적은 날이 많음)</span></td>'}</tr>`}).join('')}</tbody></table></div>${live}`;
 // 3) 실질 분산
 const sel=rows.filter(r=>r.cur||(r.p&&r.p.main)),pk=new Map(sel.map(r=>[r,r.cur?run().res.slice(0,20).map(o=>o['종목코드']):picksToday(r.p)])),pairs=[];
 for(let i=0;i<sel.length;i++)for(let j=i+1;j<sel.length;j++){const a=sel[i],b=sel[j],A=pk.get(a),B=pk.get(b),em=!A.length||!B.length,ov=em?null:A.filter(c=>B.includes(c)).length/Math.max(A.length,B.length);pairs.push({a,b,ov,sim:em?null:strapSim(A,B),cor:corrOf(a.ser,b.ser),na:A.length,nb:B.length})}
 const quad=p=>p.cor===null?'–':p.sim===null?(p.cor>=0.5?'<b>성과가 함께 움직임</b><small>오늘 고른 종목이 없어 구성은 비교 못 함</small>':'<b class="up">성과는 따로</b><small>오늘 고른 종목이 없어 구성은 비교 못 함</small>'):p.sim>=0.4&&p.cor>=0.5?'<b class="dn">사실상 같은 전략</b><small>종목도 성과도 비슷 — 함께 쓰면 분산 효과 적음</small>':p.sim<0.4&&p.cor>=0.5?'<b>숨은 공통 요인</b><small>종목은 달라도 같은 이유로 함께 움직임</small>':p.sim>=0.4?'<b>겉만 비슷</b><small>종목은 비슷하지만 성과는 따로</small>':'<b class="up">실제로 분산</b><small>종목도 성과도 다름</small>';
 const t3=`<h4>3. 실질 분산 — 전략을 여러 개 써도 사실상 같은 전략일 수 있습니다</h4>
 <p class="hint">'구성 유사도'는 오늘 각 전략이 고른 상위 20종목을 STRAPSim 방식으로 비교한 값입니다. 같은 종목은 그대로 맞추고, 남은 비중은 규모·가치(PER·PBR)·ROE·배당·변동성·모멘텀이 비슷하거나 같은 테마인 종목끼리 짝지어 0~1로 셉니다(겹치는 종목만 세는 방식보다 실제 동조를 잘 잡습니다). '성과 상관'은 과거 5년 대형주 대비 20일 초과 수익의 상관계수입니다. 구성 유사도 0.4·상관 0.5를 기준으로 넷으로 나눴습니다.</p>
 <div class="scroll"><table class="ptbl qt"><thead><tr><th>전략 짝</th><th>같은 종목</th><th>구성 유사도</th><th>성과 상관</th><th>판정</th></tr></thead><tbody>${pairs.map(p=>`<tr><td class="nm"><b>${esc(p.a.nm)} × ${esc(p.b.nm)}</b></td><td>${p.ov===null?'–':nf(p.ov*100,0)+'%'}</td><td>${p.sim===null?'–':nf(p.sim,2)}</td><td>${p.cor===null?'–':nf(p.cor,2)}</td><td>${quad(p)}</td></tr>`).join('')}</tbody></table></div>`;
 // 4) 국면별 팩터
 const FMp=factorMap(),now=curQReg(),RN=['상승·안정','상승·불안','하락·안정','하락·불안'];
 const cell=(a,hl)=>{if(!a||a.length<6)return`<td class="${hl?'qnow':''}"><span class="pempty">–</span></td>`;const m=meanOf(a),w=a.filter(v=>v>0).length/a.length*100;return`<td class="${hl?'qnow':''}" style="background:${m>0?`rgba(214,40,40,${Math.min(0.35,m/8)})`:`rgba(30,90,200,${Math.min(0.35,-m/8)})`}">${m>0?'+':''}${nf(m,2)}<small>${nf(w,0)}%</small></td>`};
 const best=now===null?[]:QFACT.map((q,i)=>({q,m:FMp.acc[i][now].length>=6?meanOf(FMp.acc[i][now]):null,w:FMp.acc[i][now].length?FMp.acc[i][now].filter(v=>v>0).length/FMp.acc[i][now].length:0})).filter(x=>x.m!==null&&x.m>0&&x.w>=0.55).sort((a,b)=>b.m-a.m).slice(0,3);
 const t4=`<h4>4. 국면별 팩터 — 시장 상황에 따라 통하는 지표가 다릅니다</h4>
 <p class="hint">5년간 2주마다, 거래대금 10억 이상 종목을 지표 순서로 다섯 묶음으로 나눠 상위 20% 묶음의 20일 수익이 전체 평균보다 얼마나 높았는지(%p)와 그런 시점의 비율(작은 글씨)입니다. 국면은 코스피가 60일선 위·아래인지(추세)와 전 종목 60일 변동성 중앙값이 5년 중앙값보다 높은지(변동성)로 넷으로 나눴습니다. 논문(REGIMERANK)처럼 위기에는 가격·기술 지표가, 안정기에는 실적·가치 지표가 통하는지 직접 확인해 볼 수 있습니다. 시점 수: ${RN.map((n,i)=>`${n} ${FMp.cnt[i]}`).join(' · ')}.</p>
 ${now===null?'':`<p class="qsum">지금은 <b>${RN[now]}</b> 국면입니다.${best.length?` 이 국면에서 과거에 꾸준히 통했던 지표: <b>${best.map(x=>x.q[0]).join(' · ')}</b>.`:' 이 국면에서 꾸준히 통한 지표가 뚜렷하지 않습니다.'}</p>`}
 <div class="scroll"><table class="ptbl qt qf"><thead><tr><th>지표(상위 20%)</th>${RN.map((n,i)=>`<th class="${i===now?'qnow':''}">${n}${i===now?' (지금)':''}</th>`).join('')}<th>전체</th></tr></thead><tbody>${QFACT.map((q,i)=>`<tr><td class="nm"><b>${q[0]}</b></td>${[0,1,2,3].map(g=>cell(FMp.acc[i][g],g===now)).join('')}${cell(FMp.all[i],0)}</tr>`).join('')}</tbody></table></div>`;
 el.innerHTML=`<p class="hint">ACM ICAIF 2026(DB증권 정리)에서 기관이 AI·퀀트 신호를 실제 돈에 쓰기 전에 거치는 점검을 이 검색기의 과거 5년 데이터로 해 봅니다. 과거 데이터는 그날 공시돼 있던 실적만 쓰도록(공시 다음 날부터) 만들어져 있어 미래 정보가 섞이지 않습니다. 모든 결과는 매매 비용 0.3%를 뺀 값이고, 과거가 앞으로를 보장하지 않습니다.</p>${t1}${t2}${t3}${t4}`}
document.addEventListener('toggle',e=>{if(e.target&&e.target.id==='qvBox'&&e.target.open)setTimeout(renderQV,30)},true);
document.addEventListener('click',e=>{const b=e.target.closest('[data-guard]');if(!b)return;S.guard=b.dataset.guard==='1'?1:0;save();drawPerf();renderToday();if(document.body.dataset.view==='ana')renderAna()});

/* ================= 월간 추천 =================
   5년 검증(포트폴리오 방식: 한 달마다 교체·같은 금액씩·바뀐 만큼 비용)에서 지수·대형주보다 꾸준했던 규칙 하나만 보여 준다.
   가치 계열 세 전략(가치+모멘텀·저평가 우량주·고배당)은 과거 성과가 거의 같이 움직여 하나로 묶고, 여러 전략이 함께 고른 종목을 앞에 둔다.
   금융주(은행·증권·보험 등)는 목록의 1/4 안팎까지만 담는다(가치 전략은 금융주에 몰리기 쉬움). 반대 근거는 '주의'로 보여 주기만 한다(빼면 과거 성과가 오히려 나빴다).
   이번 달 목록은 수집기가 매달 첫 확정 수집(보통 그달 첫 거래일 장 마감 자료) 때 고정해 남긴 기록(PERF.one.snaps)을 쓰고,
   이 규칙의 5년 기록(PERF.one.bt)도 수집기가 미리 계산해 둔 값이라 과거 데이터를 받지 않아도 바로 보인다. 규칙은 수집기(one_rank·one_select·one_backtest)와 같다. */
const ONE_IDS=['qvm','value','div'],ONE_NS=[10,20,30],ONE_FINCAP={10:3,20:5,30:8},WD='일월화수목금토';
const FIN_KW=['금융','증권','보험','화재','생명','은행','뱅크','카드','캐피탈','손해','해상','저축','신탁','인베스트','투자'],FIN_NAMES=new Set(['신한지주','코리안리','카카오페이']);
const isFin=nm=>{const n=String(nm||'');return FIN_NAMES.has(n)||(!n.includes('생명과학')&&FIN_KW.some(k=>n.includes(k)))};
/* 함께 고른 순 목록([코드,이름,고른 전략 수])에서 금융주 상한을 적용해 n개 */
function oneSelect(top,n){const cap=ONE_FINCAP[n]||Math.max(1,Math.floor(n/4)),out=[];let nf=0;
 for(const t of top){if(isFin(t[1])){if(nf>=cap)continue;nf++}out.push(t);if(out.length>=n)break}return out}
function quickFlags(o){const f=[],vv=QVOL||(QVOL=D.map(x=>x['변동성60일']).filter(fin).sort((a,b)=>a-b));
 if(!fin(o['PER'])&&o['우선주']!==1)f.push('적자');
 if(fin(o['거래대금20일(억)'])&&o['거래대금20일(억)']<10)f.push('거래가 적음');
 const fo=o['외국인순매수20일(억)'],ins=o['기관순매수20일(억)'];if(fin(fo)&&fin(ins)&&fin(o['시가총액(억)'])&&-(fo+ins)/o['시가총액(억)']>=0.002)f.push('외국인·기관 순매도');
 if(fin(o['이익성장률'])&&o['이익성장률']<0)f.push('이익 감소');
 if(fin(o['RSI14'])&&o['RSI14']>=75)f.push('단기 과열');
 if(fin(o['이격도20'])&&o['이격도20']>=115)f.push('20일선과 많이 벌어짐');
 if(fin(o['잔고변화20일(%)'])&&o['잔고변화20일(%)']>=30&&fin(o['공매도잔고비율(%)'])&&o['공매도잔고비율(%)']>=0.3)f.push('공매도 잔고 증가');
 if(fin(o['변동성60일'])&&vv.length&&o['변동성60일']>=vv[Math.floor(vv.length*0.8)])f.push('변동성 큼');
 return f}
let QVOL=null;
/* 여러 전략이 함께 고른 순(같으면 평균 순위가 앞선 순). 수집기(one_rank)와 같은 규칙 */
function oneOrder(lists){const cnt=new Map(),rk=new Map();lists.forEach(a=>(a||[]).forEach((c,i)=>{cnt.set(c,(cnt.get(c)||0)+1);rk.set(c,(rk.get(c)||0)+i+1)}));
 return[...cnt.keys()].sort((a,b)=>cnt.get(b)-cnt.get(a)||rk.get(a)/cnt.get(a)-rk.get(b)/cnt.get(b)).map(c=>({c,n:cnt.get(c)}))}
const onePresets=()=>ONE_IDS.map(id=>P.find(p=>p.id===id)).filter(Boolean);
function oneToday(){const row=new Map(D.map(o=>[o['종목코드'],o]));return oneOrder(onePresets().map(p=>picksToday(p,1))).map(x=>[x.c,(row.get(x.c)||{})['종목명']||x.c,x.n])}
const ymdDot=d=>d?`${d.slice(4,6)}.${d.slice(6,8)}`:'–',ym=d=>d?d.slice(0,4)+'.'+d.slice(4,6):'–';
const ymdW=d=>{if(!d)return'–';const t=new Date(+d.slice(0,4),+d.slice(4,6)-1,+d.slice(6,8));return`${ymdDot(d)}(${WD[t.getDay()]})`};
/* 다음 교체일(다음 달 첫 평일, 고정 공휴일만 피한 예상) */
function oneNext(d){let y=+d.slice(0,4),m=+d.slice(4,6)+1;if(m>12){m=1;y++}const HOL=['0101','0301','0501','0505','0606','0815','1003','1009','1225'];
 for(let k=1;k<=10;k++){const t=new Date(y,m-1,k),md=String(m).padStart(2,'0')+String(k).padStart(2,'0');if(t.getDay()%6===0||HOL.includes(md))continue;return{m,t:`${m}.${String(k).padStart(2,'0')}(${WD[t.getDay()]})`}}
 return{m,t:''}}
const pct=(v,d=1,p=true)=>fin(v)?`<span class="${v>0?'up':v<0?'dn':''}">${v>0&&p?'+':''}${nf(v,d)}%</span>`:'–';
const pctp=(v,d=1)=>fin(v)?`<span class="${v>0?'up':v<0?'dn':''}">${v>0?'+':''}${nf(v,d)}%p</span>`:'–';
/* 누적 그래프(선 3개: 월간 추천·코스피·대형주 동일 비중). 색은 데이터 시각화 점검(색약 구분·대비)을 통과한 값. 대형주는 점선으로도 구분 */
let ONECH=null;
function oneChart(ch,W){if(!ch||!ch.a||ch.a.length<2)return'';const Hh=190,L=10,R=104,T=12,B=24;
 const A=ch.a,Kc=ch.k,E=ch.e,lab=ch.d,n=A.length,lo=Math.min(...A,...Kc,...E),hi=Math.max(...A,...Kc,...E),X=i=>L+(W-L-R)*i/(n-1),Y=v=>T+(Hh-T-B)*(hi-v)/((hi-lo)||1);
 const path=arr=>arr.map((v,i)=>(i?'L':'M')+X(i).toFixed(1)+','+Y(v).toFixed(1)).join('');
 let ticks='',py='';lab.forEach((d,i)=>{const y=d.slice(0,4);if(d&&y!==py&&i>0&&i<n-1){ticks+=`<line class="g" x1="${X(i).toFixed(1)}" x2="${X(i).toFixed(1)}" y1="${T}" y2="${Hh-B}"/><text class="ax" x="${X(i).toFixed(1)}" y="${Hh-6}" text-anchor="middle">${y}</text>`}if(d)py=y});
 /* 오른쪽 끝 이름표 3개가 겹치지 않게 */
 const ends=[{k:'a',y:Y(A[n-1]),t:'월간 추천 ×'+nf(A[n-1],2),c:''},{k:'k',y:Y(Kc[n-1]),t:'코스피 ×'+nf(Kc[n-1],2),c:' m2'},{k:'e',y:Y(E[n-1]),t:'대형주 ×'+nf(E[n-1],2),c:' m'}].sort((p,q)=>p.y-q.y);
 for(let i=1;i<ends.length;i++)if(ends[i].y-ends[i-1].y<15)ends[i].y=ends[i-1].y+15;
 for(let i=ends.length-1;i>=0;i--){const mx=Hh-B-4-(ends.length-1-i)*15;if(ends[i].y>mx)ends[i].y=mx}
 ONECH={A,K:Kc,E,lab,X,n,W,L,R};
 return`<div class="onechw"><div class="oneleg"><span><i class="s1"></i>월간 추천(이 규칙)</span><span><i class="s2"></i>코스피</span><span><i class="s3"></i>대형주 동일 비중</span><span class="hint">처음 1을 넣었을 때</span></div>
 <svg class="onech" viewBox="0 0 ${W} ${Hh}" role="img" aria-label="월간 추천 규칙, 코스피, 대형주 동일 비중의 5년 누적 수익 그래프">
 <line class="g" x1="${L}" x2="${W-R}" y1="${Y(1).toFixed(1)}" y2="${Y(1).toFixed(1)}"/>${ticks}
 <path class="l3" d="${path(E)}"/><path class="l2" d="${path(Kc)}"/><path class="l1" d="${path(A)}"/>
 ${ends.map(e=>`<text class="lb${e.c}" x="${W-R+6}" y="${(e.y+4).toFixed(1)}">${e.t}</text>`).join('')}
 <line class="xh" x1="0" x2="0" y1="${T}" y2="${Hh-B}" visibility="hidden"/><rect class="hit" x="${L}" y="0" width="${W-L-R}" height="${Hh}"/></svg><div class="onetip" hidden></div></div>`}
function oneTipAt(svg,clientX){if(!ONECH)return;const r=svg.getBoundingClientRect(),{A,K,E,lab,X,n,W}=ONECH,x=(clientX-r.left)/r.width*W;
 let i=0,best=1e9;for(let k=0;k<n;k++){const d=Math.abs(X(k)-x);if(d<best){best=d;i=k}}
 const xh=svg.querySelector('.xh');xh.setAttribute('x1',X(i));xh.setAttribute('x2',X(i));xh.setAttribute('visibility','visible');
 const tip=svg.parentNode.querySelector('.onetip'),d=lab[i],pf=v=>`${v>=1?'+':''}${nf((v-1)*100,1)}%`;
 tip.innerHTML=`<b>${d?d.slice(0,4)+'.'+d.slice(4,6)+(i?'까지':' 시작'):'최근'}</b><span><i class="s1"></i>월간 추천 ${pf(A[i])}</span><span><i class="s2"></i>코스피 ${pf(K[i])}</span><span><i class="s3"></i>대형주 ${pf(E[i])}</span>`;
 tip.hidden=false;const px=X(i)/W*r.width;tip.style.left=Math.min(Math.max(px-70,0),r.width-150)+'px'}
document.addEventListener('pointermove',e=>{const s=e.target.closest&&e.target.closest('#todayBox .onech');if(s)oneTipAt(s,e.clientX)});
document.addEventListener('pointerdown',e=>{const s=e.target.closest&&e.target.closest('#todayBox .onech');if(s)oneTipAt(s,e.clientX)});
document.addEventListener('pointerout',e=>{const s=e.target.closest&&e.target.closest('#todayBox .onech');if(!s||(e.relatedTarget&&s.contains(e.relatedTarget)))return;const xh=s.querySelector('.xh');if(xh)xh.setAttribute('visibility','hidden');const t=s.parentNode.querySelector('.onetip');if(t)t.hidden=true});
/* 연도별 표(그래프를 표로도 볼 수 있게) */
function oneYears(yrs){return`<div class="scroll"><table class="ptbl onet"><thead><tr><th>연도(교체 횟수)</th><th>월간 추천</th><th>코스피</th><th>차이</th><th>대형주 동일 비중</th></tr></thead><tbody>${yrs.map(([y,a,k,e,n])=>`<tr><td>${y}년 (${n}번)</td><td>${pct(a)}</td><td>${pct(k)}</td><td>${pctp(a-k)}</td><td>${pct(e)}</td></tr>`).join('')}</tbody></table></div>`}
/* 이 규칙의 5년 기록(수집기가 미리 계산) */
function oneRecord(N,el){const bt=PERF&&PERF.one&&PERF.one.bt,s=bt&&bt.by&&bt.by[String(N)];
 if(!s)return`<h3 class="oneh3">이 규칙의 5년 기록</h3><p class="hint">${PERF&&PERF.one?'수집기가 아직 5년 기록을 계산하지 않았습니다. 다음 장 마감 수집 뒤에 보입니다.':'아직 기록이 없습니다.'}</p>`;
 const W=Math.max(300,Math.min(640,(el.clientWidth||600)-36)),dd=d=>d?d.slice(0,4)+'.'+d.slice(4,6):'';
 return`<h3 class="oneh3">이 규칙의 5년 기록 <small>${dd(bt.from)}~${dd(bt.to)} · 한 달(20영업일)마다 교체 · ${N}개 같은 금액씩 · 비용 반영</small></h3>
  <div class="scroll"><table class="ptbl onet onesum"><thead><tr><th></th><th>월간 추천</th><th>코스피</th><th>대형주<br><small>동일 비중</small></th></tr></thead><tbody>
  <tr><td>연 수익<small>(가격만)</small></td><td><b>${pct(s.ann)}</b></td><td>${pct(s.annK)}</td><td>${pct(s.annE)}</td></tr>
  <tr><td>배당 포함<small>(추정, 세전)</small></td><td><b>${pct(s.ann+s.dy)}</b></td><td>${pct(s.annK+s.dyK)}</td><td>–</td></tr>
  <tr><td>배당수익률</td><td>${pct(s.dy,1,false)}</td><td>${pct(s.dyK,1,false)}</td><td>–</td></tr>
  <tr><td>최대 낙폭</td><td>${pct(s.mdd)}</td><td>${pct(s.mddK)}</td><td>${pct(s.mddE)}</td></tr>
  <tr><td>월간 추천이 이긴 반기</td><td>–</td><td>${s.winK}/${s.halves}</td><td>${s.winE}/${s.halves}</td></tr>
  <tr><td>월간 추천과의 차이<small>(연)</small></td><td>–</td><td>${pctp(s.exK)}</td><td>${pctp(s.exE)}</td></tr></tbody></table></div>
  ${oneChart(s.chart,W)}
  <p class="hint"><b>지수보다 뒤처진 구간:</b> ${dd(s.lagFrom)}부터 ${dd(s.lagTo)}까지 코스피가 크게 오르는 동안 월간 추천은 지수 대비 ${nf(s.lag,0)}%까지 뒤처졌고, 가장 길게는 ${s.lagLen}달 동안 지수를 따라잡지 못했습니다. 대신 하락장(2022년)에서는 지수보다 덜 빠졌습니다. 지수와 비슷하게 가길 원하면 아래 주문표에서 지수 ETF 비중을 두세요.</p>
  <p class="hint">수익은 교체 다음 날 시가에 사서 다음 교체 다음 날 시가에 판 것(${bt.gap?'밤사이 등락 포함':'예전 데이터라 밤사이 등락 제외'})이고 코스피도 같은 방식입니다. 배당은 그때 배당수익률 평균을 더한 추정치입니다(세전, 배당소득세 15.4%는 뺀 값이 아님). 시작일을 두 가지로 바꿔 계산한 평균이고, 낙폭·이긴 반기·뒤처짐은 더 나쁜 쪽입니다. 5년 동안 약 ${s.k}번 교체한 결과라 코스피와의 차이는 우연과 구분되지 않습니다(t ${nf(s.tK,2)}, 2 이상이면 확실한 편). <b>이 5년은 규칙을 고른 기간이기도 해서 실제보다 좋아 보일 수 있습니다.</b> 진짜 시험은 아래 '실제 기록'입니다. 과거가 앞으로를 보장하지 않습니다.</p>
  <details class="onedet"><summary>연도별로 보기</summary>${oneYears(s.years)}</details>`}
/* 실제 기록(수집기가 교체일마다 남김): 교체마다 목록 수익과 같은 기간 코스피·대형주 동일 비중 */
function oneLive(snaps,N){const done=snaps.filter(s=>s.r&&fin(s.r[N]));if(!done.length)return'';let cp=1,ck=1,ce=1,hk=true,he=true;
 const rows=done.map(s=>{cp*=1+s.r[N]/100;if(fin(s.kr))ck*=1+s.kr/100;else hk=false;if(fin(s.ew))ce*=1+s.ew/100;else he=false;
  return`<tr><td>${ymdW(s.d)}${s.start?' <small>기록 시작</small>':''}</td><td>${s.e?ymdDot(s.e)+' 시가 → '+(s.x?ymdDot(s.x)+' 시가':'진행 중'):'–'}</td><td>${pct(s.r[N],2)}</td><td>${pct(s.kr,2)}</td><td>${fin(s.kr)?pctp(s.r[N]-s.kr,2):'–'}</td><td>${pct(s.ew,2)}</td></tr>`}).join('');
 return`<h3 class="oneh3">실제 기록 <small>교체일마다 목록을 고정해 남긴 뒤의 결과 · 같은 금액씩 · 비용 반영</small></h3><div class="scroll"><table class="ptbl onet"><thead><tr><th>교체일(목록 고정)</th><th>보유</th><th>목록 ${N}개</th><th>코스피</th><th>차이</th><th>대형주 동일 비중</th></tr></thead><tbody>${rows}</tbody>
 ${done.length>1?`<tfoot><tr><td>누적</td><td>${done.length}번</td><td>${pct((cp-1)*100,2)}</td><td>${hk?pct((ck-1)*100,2):'–'}</td><td>${hk?pctp((cp-ck)*100,2):'–'}</td><td>${he?pct((ce-1)*100,2):'–'}</td></tr></tfoot>`:''}</table></div>
 <p class="hint">실제 기록이 1년(12번) 넘게 쌓인 뒤에 코스피와 비교해 이 규칙을 계속 쓸지 판단하는 것이 좋습니다. 배당은 들어 있지 않습니다.</p>`}
/* 교체일 주문표: 투자금과 지수 ETF 비중을 넣으면 종목별 수량·금액. 입력값은 이 휴대폰(브라우저)에만 저장되고 어디에도 보내지 않는다 */
function oneOrderSheet(list,prevList,row){ORDARGS=[list,prevList,row];const amt=+S.ordAmt||0,etf=+S.ordEtf||0,total=amt*10000,etfAmt=Math.round(total*etf/100),stock=total-etfAmt,per=list.length?stock/list.length:0;
 const prevSet=new Set((prevList||[]).map(t=>t[0])),curSet=new Set(list.map(t=>t[0])),won=v=>nf(Math.round(v),0)+'원';
 /* 1) 같은 금액씩 정수 주 수로 내림 → 2) 남는 돈으로, 목표에 가장 못 미친 종목부터 1주씩 더 산다(비싼 종목이 0주로 남지 않게) */
 const Q=list.map(t=>{const o=row.get(t[0]),p=o&&fin(o['종가'])?o['종가']:null;return{t,p,q:p?Math.floor(per/p):null}});
 let left=stock-Q.reduce((s,x)=>s+(x.q?x.q*x.p:0),0);
 for(let k=0;k<400;k++){const cand=Q.filter(x=>x.p&&x.p<=left).sort((a,b)=>(a.q*a.p/per)-(b.q*b.p/per));if(!cand.length||cand[0].q*cand[0].p+cand[0].p>per*1.15&&cand[0].q>0)break;cand[0].q++;left-=cand[0].p}
 let sum=0;const rows=Q.map(({t,p,q})=>{const a=q!==null?q*p:0;sum+=a;
  return`<tr><td>${esc(t[1])}</td><td>${prevList?(prevSet.has(t[0])?'계속 보유':'<b>새로 사기</b>'):'사기'}</td><td>${p?nf(p,0):'–'}</td><td>${q!==null?nf(q,0)+'주':'–'}</td><td>${q!==null?won(a):'–'}</td></tr>`});
 const sells=(prevList||[]).filter(t=>!curSet.has(t[0])).map(t=>{const o=row.get(t[0]),p=o&&fin(o['종가'])?o['종가']:null;return`<tr><td>${esc(t[1])}</td><td><b>팔기</b> <small>갖고 있는 만큼</small></td><td>${p?nf(p,0):'–'}</td><td>–</td><td>–</td></tr>`});
 const body=amt>0?`<div class="scroll"><table class="ptbl onet ordt"><thead><tr><th>종목</th><th>할 일</th><th>최근 종가</th><th>수량</th><th>금액</th></tr></thead><tbody>${sells.join('')}${rows.join('')}</tbody>
  <tfoot>${etf>0?`<tr><td>코스피200 지수 ETF</td><td>사기</td><td>–</td><td>–</td><td>${won(etfAmt)}</td></tr>`:''}<tr><td>종목 매수 합계</td><td colspan="3">${list.length}개 × 약 ${won(per)}</td><td>${won(sum)}</td></tr><tr><td>남는 현금</td><td colspan="3">수량을 정수로 맞춘 나머지</td><td>${won(total-etfAmt-sum)}</td></tr></tfoot></table></div>
  ${Q.some(x=>x.q===0)?'<p class="hint"><b>투자금이 적어 0주인 종목이 있습니다.</b> 투자금을 늘리거나 목록을 10개로 줄이면 고르게 담깁니다.</p>':''}
  <p class="hint">실제 매수는 교체 다음 날 시가라 금액이 조금 달라집니다. '계속 보유'는 이미 갖고 있으면 그대로 두고, 없으면 적힌 수량만큼 삽니다. 지수 ETF는 코스피200을 따르는 ETF(어느 운용사 것이든)를 뜻합니다. 참고: 과거 5년 기록에서 월간 추천 반, 코스피 반으로 나누면 지수 대비 최대 뒤처짐이 절반쯤으로 줄었습니다(그만큼 지수와 비슷하게 갑니다).</p>`:'<p class="hint">투자금을 넣으면 종목별 수량이 나옵니다.</p>';
 return`<details class="onedet ord"${S.ordOpen?' open':''}><summary>교체일 주문표 <small>투자금을 넣으면 종목별 수량을 계산합니다 · 입력값은 이 휴대폰에만 저장</small></summary>
  <div class="ordc"><label>투자금 <input type="text" id="ordAmt" inputmode="numeric" autocomplete="off" value="${amt||''}" placeholder="예: 1000"> 만원</label><label>지수 ETF 비중 <select id="ordEtf">${[0,30,50].map(v=>`<option value="${v}"${etf===v?' selected':''}>${v}%</option>`).join('')}</select></label></div><div id="ordBody">${body}</div></details>`}
/* 다음 거래일 추정(주말·양력 공휴일만 안다. 설·추석 연휴는 몰라서 '예정'으로 쓴다) */
const ONE_HOL=['0101','0301','0501','0505','0606','0815','1003','1009','1225'];
function nextTD(d){const t=new Date(+d.slice(0,4),+d.slice(4,6)-1,+d.slice(6,8));for(let k=0;k<12;k++){t.setDate(t.getDate()+1);const md=String(t.getMonth()+1).padStart(2,'0')+String(t.getDate()).padStart(2,'0');if(t.getDay()%6===0||ONE_HOL.includes(md))continue;return`${t.getFullYear()}${md}`}return''}
const todayYmd=()=>{const t=new Date();return`${t.getFullYear()}${String(t.getMonth()+1).padStart(2,'0')}${String(t.getDate()).padStart(2,'0')}`};
function renderToday(){const el=$('todayBox');if(!el)return;if(!D.length||!P.length){el.innerHTML='';renderOneBan(null);return}
 const ae=document.activeElement,foc=ae&&ae.id==='ordAmt'?[ae.selectionStart,ae.selectionEnd]:null;  // 투자금 입력 중 다시 그려도 입력칸·커서 유지
 const N=ONE_NS.includes(+S.todayN)?+S.todayN:20,row=new Map(D.map(o=>[o['종목코드'],o]));
 const ONE=PERF&&PERF.one,snaps=(ONE&&ONE.snaps)||[],cur=snaps[snaps.length-1],prv=snaps[snaps.length-2],day=String((D[0]||{})['기준일']||'');
 const today=oneToday(),rets=(ONE&&ONE.rets)||{};
 const list=oneSelect(cur?cur.top:today,N).map(([c,nm,k])=>({c,nm,k})),prevList=prv?oneSelect(prv.top,N):null;
 const prevSet=prevList?new Set(prevList.map(t=>t[0])):null,curSet=new Set(list.map(x=>x.c));
 const outs=prevList?prevList.filter(t=>!curSet.has(t[0])):[],nFin=list.filter(x=>isFin(x.nm)).length;
 const nIn=prevSet?list.filter(x=>!prevSet.has(x.c)).length:list.length;
 const ch=v=>fin(v)?`<span class="${v>0?'up':v<0?'dn':''}">${v>0?'+':''}${nf(v,2)}%</span>`:'–';
 const why=x=>{const o=row.get(x.c)||{},f=(k,d=1,u='')=>fin(o[k])?nf(o[k],d)+u:'–';return`<span class="nomob">${ONE_IDS.length}개 전략 중 <b>${x.k}개</b>가 고름</span><span class="onlymob" title="${ONE_IDS.length}개 전략 중 ${x.k}개가 고름">전략 <b>${x.k}</b>/${ONE_IDS.length}</span> · PBR ${f('PBR',2)} · ROE ${f('ROE',1,'%')} · 배당 ${f('배당수익률',1,'%')}${isFin(x.nm)?' · 금융':''}`};
 const item=x=>{const o=row.get(x.c),fl=o?quickFlags(o):[],r=rets[x.c];
  return`<li data-tc="${x.c}"><div class="tdn"><b>${esc(x.nm)}${prevSet&&!prevSet.has(x.c)?' <em class="onew">새로</em>':''}</b><span>${!o?'<small>오늘 자료에 없음(거래 정지·상장 폐지 등)</small>':(fin(o['종가'])?nf(o['종가'],0)+' ':'')+ch(o['등락률'])}</span></div>
  <div class="tdy"><span>${why(x)}</span>${cur&&cur.e&&fin(r)?`<span class="tdr">교체 후 ${ch(r)}</span>`:''}</div>${fl.length?`<div class="tdc">주의: ${fl.slice(0,3).join(' · ')}</div>`:''}</li>`};
 const nx=oneNext(cur?cur.d:day),stale=cur&&cur.d.slice(0,6)<day.slice(0,6);
 /* 맨 위 요약(한두 줄): 지금 목록·다음 교체일, 지금까지 결과 */
 let sum;
 if(!cur)sum=`<p class="onebar"><b>오늘 자료로 고른 목록</b> · 이번 달 목록은 아직 기록되지 않았습니다. 장 마감 뒤(밤 8시 30분) 수집 때 그날 자료로 고정해 남기고, 그때부터 실제 결과를 계산합니다.</p>`;
 else{const res=cur.r&&fin(cur.r[N])?`<div class="onestat"><span><small>${cur.x?'이 목록의 결과':'지금까지'}</small>${ch(cur.r[N])}</span>${fin(cur.kr)?`<span><small>같은 기간 코스피</small>${ch(cur.kr)}</span>`:''}${fin(cur.ew)?`<span><small>대형주 동일 비중</small>${ch(cur.ew)}</span>`:''}<small class="onesn">같은 금액씩 · 비용 반영</small></div>`:'';
  sum=`<p class="onebar"><b>${stale?'지난달 목록':'이번 달 목록'}</b> ${list.length}종목 · ${ymdDot(cur.d)} 장 마감 자료로 고정 · ${cur.e?ymdW(cur.e)+' 시가부터 보유':'다음 거래일 시가에 교체'} · 다음 교체 <b>${stale?'오늘 장 마감 뒤 정해짐':nx.t?nx.t+' 예정':nx.m+'월 첫 거래일'}</b></p>${res}`}
 const diff=cur?oneSelect(today,N).filter(t=>!curSet.has(t[0])).length:0;
 el.innerHTML=`<section class="today"><div class="tdtop"><h2>월간 추천</h2><span class="hint">${esc(day.replace(/(\d{4})(\d{2})(\d{2})/,'$1.$2.$3'))} 기준 · 규칙으로 걸러 낸 결과이며 매수 권유가 아닙니다</span></div>
 ${sum}
 <div class="fctl"><span class="grp">${ONE_NS.map(n=>`<button type="button" data-tn="${n}" aria-pressed="${N===n}">${n}개</button>`).join('')}</span><button type="button" class="lnk golink" data-go="perf">전략별 과거 성과 보기 ›</button></div>
 ${oneOrderSheet(list.map(x=>[x.c,x.nm,x.k]),prevList,row)}
 <ol class="tdl">${list.map(item).join('')}</ol>
 ${prevList?`<p class="hint">지난 교체(${ymdDot(prv.d)}) 대비 ${N}개 중 새로 들어온 종목 ${nIn}개${outs.length?`, 빠진 종목 ${outs.length}개: ${outs.map(t=>esc(t[1])).join(', ')}`:''}.</p>`:''}
 ${list.length<N?`<p class="hint">세 전략이 고른 종목에 금융주 상한을 적용하면 ${list.length}개라 ${list.length}개만 보입니다.</p>`:''}
 ${cur&&diff?`<p class="hint">오늘 자료로 다시 고르면 ${N}개 중 ${diff}개가 다릅니다. 교체는 다음 교체일에 합니다(과거 기록도 한 달에 한 번만 바꾼 결과이고, 자주 바꾸면 비용만 늘어납니다).</p>`:''}
 <details class="onedet rule"><summary>이 규칙은? <small>세 전략 · 한 달에 한 번 · 금융주 ${ONE_FINCAP[N]}개까지</small></summary><p class="hint">가치+모멘텀 · 저평가 우량주 · 고배당 세 전략이 함께 고른 종목을 앞에 둔 ${N}개를 같은 금액씩 담고, <b>한 달에 한 번</b>(매달 첫 거래일 장 마감 자료로 고른 뒤 다음 날 시가에) 바꾸는 규칙입니다. 세 전략은 과거 성과가 거의 같이 움직여 하나로 묶었고, 금융주(은행·증권·보험 등)는 ${ONE_FINCAP[N]}개까지만 담습니다(지금 ${nFin}개). '주의'는 참고로만 보여 줍니다(빼면 과거 성과가 오히려 나빴습니다).</p></details>
 ${oneRecord(N,el)}${oneLive(snaps,N)}
 <p class="hint">종목을 누르면 종목 분석(반대 근거 점검 포함)으로 갑니다. 관심종목에는 분석 화면의 ☆로 넣습니다. 왜 세 전략을 하나로 묶었는지는 <button type="button" class="lnk" data-go="qv">조건 검색 › 과거 성과 › 퀀트 검증실</button>에 근거가 있습니다.</p></section>`;
 if(foc){const a=$('ordAmt');if(a){a.focus();try{a.setSelectionRange(foc[0],foc[1])}catch(e){}}}
 const nt=cur?nextTD(cur.d):'',td=todayYmd(),hm=(d=>d.getHours()*100+d.getMinutes())(new Date());
 /* 교체일 전(주말 포함) → 다음 거래일 시가 / 교체일 9시 전 → 오늘 시가 / 교체일 장이 열린 뒤 → 시가는 지났다 / 그 뒤 → 교체일이 지났다 */
 const msg=!nt||td<nt?`다음 거래일 시가(${ymdW(nt)} 예정)에 바꿉니다`:td===nt&&hm<900?'오늘 시가에 바꿉니다':td===nt?'오늘이 교체일입니다 · 시가는 지났으니 아직 안 샀다면 지금 주문표대로 사면 됩니다':`교체일(${ymdW(nt)})이 지났습니다 · 아직 안 샀다면 주문표대로 사면 됩니다`;
 renderOneBan(cur&&!cur.e&&!stale?{msg,nb:nIn,ns:outs.length,nk:list.length-nIn,first:!prevList}:stale?{stale:1}:null)}
/* (2) 교체 안내 띠: 새 목록이 정해졌고 아직 사기 전(정한 날 밤 ~ 다음 거래일 장 시작), 또는 새 달 첫 거래일 낮(그날 밤 정해짐) */
function renderOneBan(b){const el=$('oneBan');if(!el)return;if(!b){el.hidden=true;el.innerHTML='';return}
 el.innerHTML=b.stale?`<div class="wrap"><div class="oneban"><span><b>월간 추천</b> · 이번 달 새 목록은 오늘 장 마감 뒤(밤 8시 30분 수집) 정해지고, 다음 거래일 시가에 바꿉니다.</span></div></div>`
  :`<div class="wrap"><div class="oneban"><span><b>월간 추천 교체</b> · ${b.msg} · ${b.first?`처음 사기 ${b.nb}종목`:`새로 사기 ${b.nb} · 팔기 ${b.ns} · 계속 보유 ${b.nk}`}</span><button type="button" class="btn dark" data-goorder="1">주문표 열기</button></div></div>`;
 el.hidden=false}
function goOrder(){S.ordOpen=1;save();if(document.body.dataset.view!=='one')setView('one');renderToday();
 setTimeout(()=>{const o=document.querySelector('#todayBox details.ord');if(o){o.open=true;o.scrollIntoView({behavior:'smooth',block:'start'})}},60)}
document.addEventListener('click',e=>{if(e.target.closest('[data-goorder]'))goOrder()});
document.addEventListener('click',e=>{if(e.target.closest('#todayBox .ord'))return;const t=e.target.closest('#todayBox [data-tc]');if(t){openAna(t.dataset.tc);return}
 const n=e.target.closest('#todayBox [data-tn]');if(n){S.todayN=+n.dataset.tn;save();renderToday();return}
 const g=e.target.closest('#todayBox [data-go]');if(g){const qv=g.dataset.go==='qv',t=qv?$('qvBox'):$('perf');setView('scr');if(qv&&t&&!t.open)t.open=true;setTimeout(()=>{if(t)t.scrollIntoView({behavior:'smooth',block:'start'})},60)}});
function ordRedraw(){const b=$('ordBody');if(!b||!ORDARGS){renderToday();return}const tmp=document.createElement('div');tmp.innerHTML=oneOrderSheet(...ORDARGS);const nb=tmp.querySelector('#ordBody');if(nb)b.innerHTML=nb.innerHTML}
document.addEventListener('input',e=>{if(e.target.id==='ordAmt'){S.ordAmt=Math.max(0,+String(e.target.value).replace(/[^0-9.]/g,'')||0);save();const d=e.target.closest('details');if(d)S.ordOpen=1;clearTimeout(ORDT);ORDT=setTimeout(ordRedraw,400)}});
document.addEventListener('change',e=>{if(e.target.id==='ordEtf'){S.ordEtf=+e.target.value||0;S.ordOpen=1;save();ordRedraw()}});
document.addEventListener('toggle',e=>{const d=e.target;if(d.classList&&d.classList.contains('ord')){S.ordOpen=d.open?1:0;save()}},true);
let ORDT=0,ORDARGS=null;
/* ================= 관심종목 실질 분산(MINGLE의 생각: 함께 움직이는 '허브' 종목) ================= */
function watchDiv(){if(!DAILY||!DQ)return'';const codes=[...new Set(S.wl)].filter(c=>DAILY.codes.includes(c));if(codes.length<3)return'';
 const R=codes.map(c=>{const sr=series(c),cl=sr.close.slice(-121),out=[];for(let i=1;i<cl.length;i++)out.push(cl[i]!==null&&cl[i-1]?cl[i]/cl[i-1]-1:null);return out});
 const cor=(a,b)=>{const x=[],y=[];a.forEach((v,i)=>{if(v!==null&&b[i]!==null){x.push(v);y.push(b[i])}});if(x.length<40)return null;const mx=meanOf(x),my=meanOf(y);let sxy=0,sx=0,sy=0;for(let i=0;i<x.length;i++){sxy+=(x[i]-mx)*(y[i]-my);sx+=(x[i]-mx)**2;sy+=(y[i]-my)**2}return sx&&sy?sxy/Math.sqrt(sx*sy):null};
 const n=codes.length,C=codes.map(()=>Array(n).fill(null)),pairs=[];for(let i=0;i<n;i++)for(let j=i+1;j<n;j++){const v=cor(R[i],R[j]);C[i][j]=C[j][i]=v;if(v!==null)pairs.push([v,i,j])}
 if(!pairs.length)return'';const avg=meanOf(pairs.map(p=>p[0])),eff=n/(1+(n-1)*Math.max(0,avg)),hub=codes.map((c,i)=>({c,m:meanOf(C[i].filter(v=>v!==null))})).sort((a,b)=>b.m-a.m);
 const nm=c=>esc((itemOf(c)||{})['종목명']||c);pairs.sort((a,b)=>b[0]-a[0]);
 return`<div class="wdiv"><b>관심종목 실질 분산</b> <span class="hint">최근 120거래일 일간 수익률 기준</span>
 <p>종목 ${n}개의 평균 상관계수는 <b>${nf(avg,2)}</b>로, 서로 따로 움직이는 종목 <b>약 ${nf(eff,1)}개</b>를 가진 효과입니다.${eff<n*0.5?' 생각보다 함께 움직이는 종목이 많습니다.':''}</p>
 <p>다른 종목과 가장 함께 움직이는 '허브': ${hub.slice(0,3).map(h=>`<b>${nm(h.c)}</b>(${nf(h.m,2)})`).join(', ')} — 이 종목이 빠질 때 관심종목 전체가 함께 빠지기 쉽습니다. 가장 비슷한 짝: ${pairs.slice(0,3).map(p=>`${nm(codes[p[1]])}–${nm(codes[p[2]])} ${nf(p[0],2)}`).join(', ')}.</p></div>`}

/* ================= 종목 분석: 반대 근거 점검(확증 편향 막기) ================= */
function counterCard(code,o,sr){const L=[],add=(t,why)=>L.push(`<li><b>${t}</b><span>${why}</span></li>`);
 const c=sr.close.filter(v=>v!==null),last=c[c.length-1];
 if(fin(o['RSI14'])&&o['RSI14']>=70)add('단기 과열',`RSI ${nf(o['RSI14'],0)} — 70 이상은 과거에 단기 되돌림이 잦았습니다.`);
 if(fin(o['이격도20'])&&o['이격도20']>=112)add('20일선과 너무 벌어짐',`20일선보다 ${nf(o['이격도20']-100,1)}% 위 — 평균으로 되돌아오는 조정이 흔합니다.`);
 try{const{h,l}=hlOf(sr),r=srLevels(h,l,sr.close,Math.max(0,sr.close.length-250),sr.close.length,5),u=r.up[0];if(u&&last&&u.v/last-1<0.03)add('바로 위 저항',`${nf(tk(u.v),0)}원(${u.n}번 꺾인 가격대)까지 ${nf((u.v/last-1)*100,1)}% — 여기서 막힌 적이 있습니다.`)}catch(_){}
 const fo=o['외국인순매수20일(억)'],ins=o['기관순매수20일(억)'];if(fin(fo)&&fin(ins)&&fo+ins<0&&fin(o['시가총액(억)'])&&-(fo+ins)/o['시가총액(억)']>=0.002)add('큰손 순매도',`외국인·기관 20일 ${nf(fo+ins,0)}억 — 시가총액의 ${nf(-(fo+ins)/o['시가총액(억)']*100,2)}%.`);
 if(fin(o['잔고변화20일(%)'])&&o['잔고변화20일(%)']>=30&&fin(o['공매도잔고비율(%)'])&&o['공매도잔고비율(%)']>=0.3)add('공매도 잔고 증가',`20일 동안 +${nf(o['잔고변화20일(%)'],0)}%(상장주식의 ${nf(o['공매도잔고비율(%)'],2)}%) — 하락에 거는 쪽이 늘었습니다.`);
 if(fin(o['이익성장률'])&&o['이익성장률']<0)add('이익 감소',`최근 4개 분기 이익이 1년 전보다 ${nf(o['이익성장률'],0)}%.`);
 if(!fin(o['PER'])&&o['우선주']!==1)add('적자',`PER을 계산할 수 없습니다(최근 4개 분기 순이익 적자).`);
 if(fin(o['거래대금20일(억)'])&&o['거래대금20일(억)']<10)add('거래가 적음',`20일 평균 거래대금 ${nf(o['거래대금20일(억)'],1)}억 — 사고팔 때 가격이 밀리기 쉽습니다.`);
 const vv=D.map(x=>x['변동성60일']).filter(fin).sort((a,b)=>a-b);if(fin(o['변동성60일'])&&vv.length&&o['변동성60일']>=vv[Math.floor(vv.length*0.8)])add('변동성 큼',`60일 변동성 ${nf(o['변동성60일'],0)}% — 전 종목 상위 20%. 맞을 때만큼 틀릴 때 손실도 큽니다.`);
 if(fin(o['52주고가대비'])&&o['52주고가대비']<=60)add('추세 약함',`52주 고점보다 ${nf(100-o['52주고가대비'],0)}% 낮음 — 떨어지는 칼일 수 있습니다.`);
 try{const mk=sigMarket(),I=indOf(sr.close),ev=sigEvents(sr.close,sr.vol,I.rsi,I.bbL,I.mh),N=ev.length;for(let k=0;k<10;k++){const a=ev[N-1-k];if(!a)continue;for(const s of a){const x=mk&&mk[s]&&mk[s][0];if(x&&x.n>=30&&x.x/x.n<=-0.3)add(`'${MK[s][2]}' 신호`,`${k?k+'거래일 전':'오늘'} 나왔지만, 5년 시장 전체로는 이 신호 뒤 20일이 같은 날 평균보다 ${nf(x.x/x.n,2)}%p 나빴습니다.`)}}}catch(_){}
 try{const all=stratCheck(o).filter(x=>x.p.main);if(all.length&&!all.some(x=>!x.fail))add('추천 전략 미충족',`백테스트로 고른 기본 전략 ${all.length}개 중 조건을 모두 채우는 전략이 없습니다.`)}catch(_){}
 return`<div class="acard"><h3>반대 근거 점검</h3><p class="hint">좋게 보고 있는 종목일수록 듣기 싫은 근거를 먼저 확인하자는 칸입니다(ICAIF 2026에서 소개된 '비판적 반론 주입'). 정해진 규칙으로 찾은 것이라 빠진 위험이 있을 수 있습니다.</p>
 ${L.length?`<ul class="tlist">${L.join('')}</ul>`:'<p>규칙으로 찾은 뚜렷한 반대 근거는 없습니다. 그래도 실적 일정·업황 같은 규칙 밖 위험은 따로 확인하세요.</p>'}</div>`}
/* ---------- 공매도 ---------- */
/* 공매도 신호(수급과 같은 날짜 순서, 마지막 확정일까지):
   h 공매도 비중 급증: 그날 비중이 직전 20일 평균의 2배 이상이고 5% 이상
   s 공매도 잔고 급감: 10일 전 잔고가 상장주식의 0.5% 이상이었는데 그 60% 이하로 줄어듦(숏커버링 가능성) */
function shortEvents(sr,sb){const n=sr?sr.length:0,out=Array(n).fill(null),last={};
 for(let j=1;j<n;j++){const s=[];const pr=sr.slice(Math.max(0,j-20),j).filter(v=>v!==null);
  if(sr[j]!==null&&pr.length>=10){const av=pr.reduce((a,b)=>a+b,0)/pr.length;if(sr[j]>=5&&sr[j]>=2*av)s.push('h')}
  if(sb&&j>=10&&sb[j]!==null&&sb[j-10]!==null&&sb[j-10]>=0.5&&sb[j]<=0.6*sb[j-10])s.push('s');
  const f=s.filter(k=>!(last[k]!==undefined&&j-last[k]<=5));s.forEach(k=>last[k]=j);out[j]=f.length?f:null}
 return out}
/* 잔고는 이틀쯤 늦게 공개되므로, 잔고 신호는 그날이 아니라 이틀 뒤에 알았다고 보고 계산한다 */
const SH_LAG={h:0,s:2};
function shortOwn(sr0){const F=DAILY.fdays,base=(DAILY.T0||DAILY.dates.length)-F,c=sr0.close,k=DAILY.kospi,st={h:{n:0,s:0,w:0,x:0,xn:0,ago:null},s:{n:0,s:0,w:0,x:0,xn:0,ago:null}};
 if(!sr0.sr)return null;const ev=shortEvents(sr0.sr,sr0.sb),last=F-1;
 for(let j=0;j<F;j++){const a=ev[j];if(!a)continue;for(const key of a){const o=st[key];o.ago=last-j;const i=base+j+SH_LAG[key],e=i+20;if(e<c.length&&c[i]&&c[e]!==null){const r=(c[e]/c[i]-1)*100;o.n++;o.s+=r;o.w+=r>0;if(k[i]&&k[e]){o.x+=r-(k[e]/k[i]-1)*100;o.xn++}}}}
 return st}
let SHM=null;
function shortMarket(){if(SHM)return SHM;if(!SHQ||!DAILY.sh||!DQ)return null;const T=DAILY.T0||DAILY.dates.length,F=DAILY.fdays,base=T-F,M=DAILY.codes.length,n=DAILY.sh.days;
 const capOf=new Map(D.map(o=>[o['종목코드'],o['시가총액(억)']])),C=[];
 for(let m=0;m<M;m++){const cl=new Float64Array(T);for(let i=0;i<T;i++){const v=DQ[m*T+i];cl[i]=v===-32768?NaN:Math.pow(10,v/5000)}C.push(cl)}
 const avg=new Float64Array(T).fill(NaN);for(let i=0;i+20<T;i++){let s=0,c=0;for(let m=0;m<M;m++){const a=C[m][i],b=C[m][i+20];if(a>0&&b>0){s+=(b/a-1)*100;c++}}if(c>=50)avg[i]=s/c}
 const mk=()=>({n:0,s:0,w:0,x:0}),out={h:[mk(),mk(),mk(),mk()],s:[mk(),mk(),mk(),mk()]};
 for(let m=0;m<M;m++){const dc=off=>Array.from(SHQ.subarray(off,off+n),v=>v===-32768?null:v/100),sr=dc(m*n),sb=dc(M*n+m*n),ev=shortEvents(sr,sb),cp=capOf.get(DAILY.codes[m]),bk=cp>=50000?1:cp>=10000?2:3;
  for(let j=0;j<n;j++){const a=ev[j];if(!a)continue;for(const key of a){const i=base+j+SH_LAG[key];if(i+20>=T||isNaN(avg[i]))continue;const x0=C[m][i],x1=C[m][i+20];if(!(x0>0&&x1>0))continue;const r=(x1/x0-1)*100;
   for(const b of[0,bk]){const o=out[key][b];o.n++;o.s+=r;o.w+=r>0;o.x+=r-avg[i]}}}}
 return SHM=out}
function shortCard(sr0,o){if(!sr0.sr||!sr0.sr.some(v=>v!==null))return'';const fd=DAILY.fdates,n=fd.length,sr=sr0.sr,sb=sr0.sb||[];
 const lastOf=a=>{for(let i=a.length-1;i>=0;i--)if(a[i]!==null)return i;return-1},ir=lastOf(sr),ib=lastOf(sb),d=x=>String(x||'').replace(/\d{4}(\d{2})(\d{2})/,'$1.$2');
 const av=a=>{const b=a.filter(v=>v!==null);return b.length?b.reduce((x,y)=>x+y,0)/b.length:null},a20=av(sr.slice(Math.max(0,ir-19),ir+1));
 const chg=ib>=20&&sb[ib-20]?((sb[ib]/sb[ib-20]-1)*100):null,f2=v=>v===null||v===undefined?'–':nf(v,2)+'%';
 return`<div class="acard"><h3>공매도</h3>
 <div class="mgrid">${[['공매도 비중',ir>=0?f2(sr[ir]):'–',ir>=0?`<em class="tag">${d(fd[ir])} · 거래대금 대비</em>`:''],['20일 평균',f2(a20),''],['공매도 잔고',ib>=0?f2(sb[ib]):'–',ib>=0?`<em class="tag">${d(fd[ib])} · 상장주식 대비</em>`:''],
  ['잔고 금액',fin(o['공매도잔고(억)'])?eok(o['공매도잔고(억)']):'–',''],['잔고 20일 변화',chg===null?'–':`<span class="${chg>0?'dn':chg<0?'up':''}">${chg>0?'+':''}${nf(chg,1)}%</span>`,chg===null?'':`<em class="tag ${chg>=20?'dn':chg<=-20?'up':''}">${chg>=20?'하락 베팅 증가':chg<=-20?'숏커버링 가능성':'큰 변화 없음'}</em>`]]
  .map(([l,v,t])=>`<div class="mt"><span>${l}</span><b>${v}</b>${t}</div>`).join('')}</div>
 <div class="acols"><div><div class="lg"><i style="--c:var(--dn);opacity:.6"></i>일별 공매도 비중(%, 최근 120일)<i style="--c:var(--ink)"></i>20일 평균</div><div class="ch" id="chShR" style="height:200px"></div></div>
  <div><div class="lg"><i style="--c:var(--dn)"></i>공매도 잔고(상장주식 대비 %, 최근 ${n}일)</div><div class="ch" id="chShB" style="height:200px"></div></div></div>
 <p class="hint">공매도 비중은 그날 거래대금 중 공매도 금액의 비율입니다. 잔고는 보고 의무가 있는 투자자(상장주식의 0.01% 이상 등)의 공매도 순보유잔고를 합한 것으로, 실제보다 적게 잡히고 이틀쯤 늦게 공개됩니다. 잔고가 빠르게 줄면 빌린 주식을 되사는 숏커버링이 일어나고 있다는 뜻일 수 있고, 늘면 하락에 거는 쪽이 늘었다는 뜻입니다. 한국은 2023년 11월부터 2025년 3월 말까지 공매도가 전면 금지됐습니다.</p></div>`}
function drawShort(sr0){if(!$('chShR')||!sr0.sr)return;const fd=DAILY.fdates,k=Math.min(120,fd.length),sr=sr0.sr.slice(-k),m20=ma(sr0.sr.map(v=>v===null?0:v),20).slice(-k);
 svgChart($('chShR'),(W,Hh)=>lineSvg(W,Hh,fd.slice(-k),[{v:m20,c:'var(--ink)',w:1.6,end:1}],{bars:sr,barc:'var(--dn)',zero:1}));
 if(sr0.sb)svgChart($('chShB'),(W,Hh)=>lineSvg(W,Hh,fd,[{v:sr0.sb,c:'var(--dn)',w:1.8,end:1}],{zero:1}))}
/* ---------- 종목 분석: 신호 성적표 ---------- */
function ownSigStats(sr){const c=sr.close,N=c.length,k=DAILY.kospi,I=indOf(c),ev=sigEvents(c,sr.vol,I.rsi,I.bbL,I.mh),st={};
 for(const key of SIGK)st[key]={n:0,s:0,w:0,x:0,xn:0,ago:null};
 for(let i=0;i<N;i++){const a=ev[i];if(!a)continue;for(const key of a){const o=st[key];o.ago=N-1-i;const j=i+20;if(j<N&&c[j]!==null&&c[i]){const r=(c[j]/c[i]-1)*100;o.n++;o.s+=r;o.w+=r>0;if(k[i]&&k[j]){o.x+=r-(k[j]/k[i]-1)*100;o.xn++}}}}
 return st}
let SIGM=null;
function sigMarket(){if(SIGM)return SIGM;if(!H||!H.f._r20)return null;const{N,M,f,bits,pref,spac}=H,bi=k=>HIST.bits.indexOf(k),r20=f._r20,cap=f['시가총액(억)'],chg=f['등락률'],vr=f['거래량배율'],rsi=f.RSI14;
 const bb=bi('20일선돌파'),bg=bi('골든크로스5일'),bn=bi('52주신고가'),avg=new Float64Array(N);
 for(let n=0;n<N;n++){let s=0,c=0;for(let m=0;m<M;m++){if(pref[m]||spac[m])continue;const i=m*N+n,r=r20[i];if(isNaN(chg[i])||isNaN(r))continue;s+=r;c++}avg[n]=c>=50?s/c:NaN}
 const mk=()=>({n:0,s:0,w:0,x:0}),out={};for(const k of SIGK)out[k]=[mk(),mk(),mk(),mk()];  // 0 전체, 1 시총 5조 이상, 2 1~5조, 3 1조 미만
 for(let n=0;n<N;n++){if(isNaN(avg[n]))continue;for(let m=0;m<M;m++){if(pref[m]||spac[m])continue;const i=m*N+n,r=r20[i];if(isNaN(r)||isNaN(chg[i]))continue;const bt=bits[i],ks=[];
   if(bb>=0&&(bt>>bb)&1)ks.push('b');if(bg>=0&&(bt>>bg)&1)ks.push('g');if(bn>=0&&(bt>>bn)&1)ks.push('n');if(vr&&vr[i]>=2&&chg[i]>=3)ks.push('v');if(rsi&&rsi[i]<=30)ks.push('r');
   if(!ks.length)continue;const cp=cap?cap[i]:NaN,bk=cp>=50000?1:cp>=10000?2:3;
   for(const k of ks)for(const b of[0,bk]){const o=out[k][b];o.n++;o.s+=r;o.w+=r>0;o.x+=r-avg[n]}}}
 return SIGM=out}
function sigCard(sr,o){const own=ownSigStats(sr),so=shortOwn(sr),sm=shortMarket(),mk=sigMarket(),cp=o['시가총액(억)'],bk=cp>=50000?1:cp>=10000?2:3,bn=['','시총 5조 이상','시총 1조~5조','시총 1조 미만'][bk];
 const sg=v=>`<span class="${v>0?'up':v<0?'dn':''}">${v>0?'+':''}${nf(v,2)}%p</span>`;
 const mcS=(x,lab)=>{const h=`<em>${lab}</em>`;if(!x||x.n<30)return`<div>${h}<span class="pempty">–</span><small>${x?x.n:0}건(적음)</small></div>`;return`<div>${h}${pfmt(x.s/x.n)}<small>오른 비율 ${nf(x.w/x.n*100,0)}% · ${nf(x.n,0)}건</small><small>같은 날 평균 대비 ${sg(x.x/x.n)}</small></div>`};
 const mc=(x,key,lab)=>{const h=`<em>${lab}</em>`;if(!mk)return`<div>${h}<small>과거 데이터를 푸는 중…</small></div>`;if('lm'.includes(key))return`<div>${h}<span class="pempty">–</span><small>과거 표본에 지표가 없음</small></div>`;
  if(!x||x.n<30)return`<div>${h}<span class="pempty">–</span><small>${x?x.n:0}건(적음)</small></div>`;return`<div>${h}${pfmt(x.s/x.n)}<small>오른 비율 ${nf(x.w/x.n*100,0)}% · ${nf(x.n,0)}건</small><small>같은 날 평균 대비 ${sg(x.x/x.n)}</small></div>`};
 const keys=[...SIGK,...(so?['h','s']:[])],isSh=k=>'hs'.includes(k);
 const rows=keys.map(k=>{const st=isSh(k)?so[k]:own[k],[sym,col,lab]=MK[k],ago=st.ago,hot=ago!==null&&ago<=10,MS=isSh(k)?sm:mk,m0=MS&&!'lm'.includes(k)&&MS[k][0].n>=30?MS[k][0].x/MS[k][0].n:null;
  const verdict=m0===null?'':m0>=0.3?'<em class="tag up">시장에서 대체로 좋았던 신호</em>':m0<=-0.3?'<em class="tag dn">시장에서 대체로 나빴던 신호</em>':'<em class="tag">시장 평균과 비슷</em>';
  const rc=ago===null?'<span class="pempty">최근 1년 반 동안 없음</span>':ago===0?'<b>오늘 발생</b>':`${hot?'<b>':''}${ago}거래일 전${hot?'</b>':''}`;
  const yl=isSh(k)?'1년':'5년';
  const oc=`<div><em>이 종목 1년</em>${st.n?`${pfmt(st.s/st.n)}<small>${st.n}번 · 오른 비율 ${nf(st.w/st.n*100,0)}%</small>${st.xn?`<small>같은 기간 코스피 대비 ${sg(st.x/st.xn)}</small>`:''}`:'<span class="pempty">–</span><small>20일 지난 신호 없음</small>'}</div>`;
  return`<div class="sgr${hot?' hot':''}"><div class="sgh"><b><span style="color:${col}">${sym}</span> ${lab}</b>${verdict}<span class="sga">${rc}</span></div><div class="sgc">${oc}${isSh(k)?mcS(sm&&sm[k][0],'전 종목 1년')+mcS(sm&&sm[k][bk],bn+' 1년'):mc(mk&&mk[k][0],k,'전 종목 5년')+mc(mk&&mk[k][bk],k,bn+' 5년')}</div></div>`}).join('');
 return`<div class="acard"><h3>신호 성적표</h3><p class="hint">차트에 나오는 신호가 과거에 실제로 어땠는지, 신호가 난 뒤 20거래일 동안의 수익률로 봅니다. 최근 10거래일 안에 나온 신호는 회색 바탕입니다.</p>
 <div class="sgl">${rows}</div>
 <p class="hint">이 종목 1년: 최근 약 1년 반 일별 데이터에서 신호가 난 날 종가에 사서 20거래일 뒤 종가에 팔았다고 본 평균입니다(같은 신호가 5일 안에 이어지면 한 번만 셉니다). 건수가 적어 참고만 하세요. 전 종목 5년: 2주마다 하루씩, 그날 신호가 있던 종목을 다음 날 시가에 사서 20거래일 뒤 종가에 판 평균입니다. '같은 날 평균 대비'는 같은 날 모든 종목을 샀을 때와의 차이로, +면 그 신호가 시장 평균보다 나았다는 뜻입니다(±0.3%p 이상이면 좋았던·나빴던 신호로 표시). 전 종목 쪽의 20일선 돌파·골든크로스는 최근 3·5일 안에 생긴 경우, 신고가는 고가 기준, RSI는 30 이하인 상태로 셉니다. 볼린저·MACD 신호는 과거 표본에 지표가 없어 이 종목만 계산합니다. 공매도 신호 두 가지는 2025년 4월 공매도 재개 이후 자료라 최근 약 1년(매일, 전 종목)으로 계산하며, 잔고는 이틀 늦게 공개되므로 이틀 뒤에 샀다고 보고 셉니다. 매매 비용을 빼기 전이고, 과거 결과가 앞으로를 보장하지 않습니다.</p></div>`}
function shortLine(sr){if(!sr.sr||!sr.sr.some(v=>v!==null))return'';const a=sr.sr,b=sr.sb||[],li=(a,b)=>`<li><b>${a}</b><span>${b}</span></li>`;
 let ir=a.length-1;while(ir>=0&&a[ir]===null)ir--;let ib=b.length-1;while(ib>=0&&b[ib]===null)ib--;
 const pr=a.slice(Math.max(0,ir-20),ir).filter(v=>v!==null),av=pr.length?pr.reduce((x,y)=>x+y,0)/pr.length:null,ch=ib>=20&&b[ib-20]?(b[ib]/b[ib-20]-1)*100:null;
 const t=[];if(ir>=0)t.push(`공매도 비중 ${nf(a[ir],1)}%${av!==null?`(20일 평균 ${nf(av,1)}%${av>0&&a[ir]>=2*av&&a[ir]>=5?', 급증':''})`:''}`);
 if(ib>=0)t.push(`잔고 상장주식의 ${nf(b[ib],2)}%${ch!==null?` · 20일 전보다 ${ch>0?'+':''}${nf(ch,0)}%${ch<=-30?'(숏커버링 가능성)':ch>=30?'(하락 베팅 증가)':''}`:''}`);
 return li('공매도',t.join(' · '))}
function techView(sr){
 const c=sr.close,n=c.length,L=n-1,last=c[L];if(last===null||n<60)return'';
 const at=(a,k=0)=>a[L-k]===undefined?null:a[L-k],m5=ma(c,5),m20=ma(c,20),m60=ma(c,60),m120=ma(c,120),pct=(a,b)=>a&&b?(a/b-1)*100:null,f1=v=>(v>0?'+':'')+nf(v,1)+'%';
 const A=at(m5),B=at(m20),C=at(m60),Dd=at(m120),sl20=pct(at(m20),at(m20,5)),sl60=pct(at(m60),at(m60,10));
 const aligned=A&&B&&C&&(Dd?A>B&&B>C&&C>Dd:A>B&&B>C),inverse=A&&B&&C&&(Dd?A<B&&B<C&&C<Dd:A<B&&B<C);
 const trend=aligned?'up':inverse?'dn':(C&&last>C&&sl60>0?'up':C&&last<C&&sl60<0?'dn':'flat');
 const pos=[['20일',B],['60일',C],['120일',Dd]].filter(x=>x[1]).map(([l,v])=>`${l}선 ${last>=v?'위':'아래'}(${f1(pct(last,v))})`).join(' · ');
 const R=rsiOf(c),r0=at(R),r5=at(R,5),e12=ema(c,12),e26=ema(c,26),mac=e12.map((v,i)=>v===null||e26[i]===null?null:v-e26[i]),sig=ema(mac,9),h=mac.map((v,i)=>v===null||sig[i]===null?null:v-sig[i]);
 let cross=null;for(let k=0;k<5;k++){const a=at(h,k),b=at(h,k+1);if(a!==null&&b!==null&&(a>0)!==(b>0)){cross=a>0?'골든':'데드';break}}
 const hUp=at(h)!==null&&at(h,1)!==null&&at(h)>at(h,1);
 const bb=bollOf(c),u=at(bb.u),mid=at(bb.m),lo=mid!==null&&u!==null?2*mid-u:null,pb=u!==null&&lo!==null&&u>lo?(last-lo)/(u-lo)*100:null;
 const wid=bb.u.map((x,i)=>x===null||bb.m[i]===null?null:(x-bb.m[i])*2/bb.m[i]),wNow=at(wid),wHist=wid.slice(-120).filter(x=>x!==null),squeeze=wNow!==null&&wHist.length>40&&wHist.filter(x=>x<wNow).length/wHist.length<0.15;
 const v=sr.vol,vNow=at(v),vAvg=(()=>{const a=v.slice(-21,-1).filter(x=>x!==null);return a.length?a.reduce((s,x)=>s+x,0)/a.length:null})(),vr=vNow!==null&&vAvg?vNow/vAvg:null;
 const yr=c.slice(-250).filter(x=>x!==null),hi=Math.max(...yr),lw=Math.min(...yr),h20=Math.max(...c.slice(-21,-1).filter(x=>x!==null)),l20=Math.min(...c.slice(-21,-1).filter(x=>x!==null));
 const HL=hlOf(sr),SR=srLevels(HL.h,HL.l,c,Math.max(0,n-250),n,5),A14=at(atrOf(HL.h,HL.l,c));
 const lv=[['20일선',B],['60일선',C],['120일선',Dd],['최근 20일 고점',h20],['최근 20일 저점',l20],['1년 최고',hi],['1년 최저',lw],...SR.up.concat(SR.dn).map(x=>[`${x.n}번 꺾인 가격대`,x.v])].filter(x=>x[1]&&isFinite(x[1]));
 const res=lv.filter(x=>x[1]>last*1.002).sort((a,b)=>a[1]-b[1])[0],sup=lv.filter(x=>x[1]<last*0.998).sort((a,b)=>b[1]-a[1])[0];
 const sg=sigEvents(c,sr.vol,R,bb.m.map((x,i)=>x===null||bb.u[i]===null?null:2*x-bb.u[i]),h),recent=[];for(let k=0;k<10;k++){const s=sg[L-k];if(s)s.forEach(x=>recent.push(`${MK[x][2]}(${k?k+'일 전':'오늘'})`))}
 const tr={up:'상승 추세',dn:'하락 추세',flat:'방향성 약함(횡보)'}[trend],tc={up:'up',dn:'dn',flat:''}[trend];
 let shortTerm='';if(trend==='dn'&&((B&&last>B)||cross==='골든'||(r0!==null&&r5!==null&&r5<35&&r0>r5+5)))shortTerm='단기 반등 시도';
 else if(trend==='up'&&((B&&last<B)||cross==='데드'||(r0!==null&&r0>70)))shortTerm=r0>70?'단기 과열':'단기 조정';
 else if(squeeze)shortTerm='변동성 축소(큰 움직임 전 단계일 수 있음)';
 const sum=`<span class="${tc}">${tr}</span>${shortTerm?' 속 '+shortTerm:''}`;
 const li=(k,x)=>`<li><b>${k}</b><span>${x}</span></li>`;
 return`<div class="acard"><h3>기술적 분석 요약</h3><p class="tsum">${sum}</p><ul class="tlist">
 ${li('추세',`${aligned?'정배열(5>20>60>120일선)':inverse?'역배열(5<20<60<120일선)':'이평선 혼조'} · 60일선 ${sl60===null?'–':(sl60>0?'상승':'하락')+'('+f1(sl60)+', 10일)'} · ${pos}`)}
 ${li('모멘텀',`RSI ${r0===null?'–':nf(r0,0)}${r0>=70?' 과열권':r0<=30?' 과매도권':r0>=50?' (50 위, 매수세 우위)':' (50 아래, 매도세 우위)'}${r5!==null&&r0!==null?` · 5일 전 ${nf(r5,0)}에서 ${r0>r5?'상승':'하락'}`:''} · MACD ${at(mac)!==null&&at(sig)!==null?(at(mac)>at(sig)?'시그널 위':'시그널 아래'):'–'}${cross?`, 최근 5일 안에 ${cross}크로스`:''}${at(mac)!==null?`, 0선 ${at(mac)>0?'위':'아래'}`:''}, 차이 막대 ${hUp?'커지는 중':'줄어드는 중'}`)}
 ${li('변동성',`볼린저밴드 안 위치 ${pb===null?'–':nf(pb,0)+'%'}${pb>=100?'(상단 돌파)':pb<=0?'(하단 이탈)':pb>=80?'(상단 부근)':pb<=20?'(하단 부근)':''}${squeeze?' · 밴드 폭이 최근 6개월 중 가장 좁은 편':''}`)}
 ${li('거래량',vr===null?'–':`평소(20일 평균)의 ${nf(vr,1)}배${vr>=2?' · 거래 급증':vr<=0.5?' · 거래 한산':''}`)}
 ${li('지지·저항',`위 저항 ${res?`${res[0]} ${nf(tk(res[1]),0)}(${f1(pct(res[1],last))})`:'1년 최고가 위'} · 아래 지지 ${sup?`${sup[0]} ${nf(tk(sup[1]),0)}(${f1(pct(sup[1],last))})`:'1년 최저가 아래'}`)}
 ${li('변동폭',A14?`ATR(14일) ${nf(A14,0)}원 · 하루 평균 ${nf(A14/last*100,1)}% 움직임 · 종가−2×ATR ${nf(tk(last-2*A14),0)}원(손절 참고선, ${f1(-2*A14/last*100)})`:'–')}
 ${shortLine(sr)}
 ${li('최근 신호',recent.length?recent.join(', '):'최근 10일 신호 없음')}</ul>
 <p class="hint">이동평균·RSI·MACD·볼린저밴드·ATR과 과거에 주가가 꺾인 가격대를 정해진 규칙으로 자동 해석한 것입니다. 앞으로의 주가를 맞히는 것이 아니고, 매수·매도 권유가 아닙니다.</p></div>`}
function renderAna0(){
 anaObs.forEach(o=>o.disconnect());anaObs=[];
 const body=$('anaBody'),has=c=>!!c&&D.some(r=>r['종목코드']===c);
 if(!has(S.watch))S.watch=S.wl.find(has)||(S.rv||[]).find(has)||'';
 renderWatchChips();
 if(!DAILY){body.innerHTML=`<p class="hint">종목 분석은 PC에 설치한 검색기에서 볼 수 있습니다. 바탕화면의 '오늘의 추천 종목'을 여세요.</p>`;return}
 if(!S.watch){body.innerHTML=`<div class="empty2"><h2>분석할 종목을 고르세요</h2><p>위 입력칸에 종목명이나 코드를 넣고 [추가]를 누르면 관심종목에 넣고 바로 분석합니다. 월간 추천·조건 검색·수급에서 종목을 누르면 관심종목에 넣지 않고 분석만 봅니다(분석 화면의 ☆로 넣을 수 있습니다). 목록은 이 기기의 브라우저에 저장됩니다.</p></div>`;return}
 if(!DQ){body.innerHTML='<p class="hint">일별 데이터를 푸는 중입니다…</p>';return}
 const code=S.watch,o=D.find(r=>r['종목코드']===code)||{},sr=series(code);
 if(!sr){body.innerHTML=`<p class="hint">${esc(nameOf(code))}의 일별 데이터가 없습니다(새로 상장했거나 거래가 정지된 종목일 수 있습니다).</p>`;return}
 const T=DAILY.dates.length,aPer=+S.anaPer||(innerWidth<600?120:250),show=Math.min(aPer,T),sl=a=>a.slice(T-show),dates=sl(DAILY.dates),k=DAILY.kospi;
 const ind=pgInd(),tfNow=S.anaTf==='w'?'w':'d',tb=(k,l)=>`<button type="button" data-ai="${k}" aria-pressed="${!!ind[k]}">${l}</button>`;
 const ch=o['등락률'],cl=ch>0?'up':ch<0?'dn':'',rsi=o['RSI14'],gap=o['이격도20'],hi52=o['52주고가대비'];
 const tag=(t,c='')=>`<em class="tag ${c}">${t}</em>`,metric=(lab,val,note='')=>`<div class="mt"><span>${lab}</span><b>${val}</b>${note}</div>`;
 const kret=d=>{const a=k[T-1],b=k[T-1-d];return a&&b?(a/b-1)*100:null};
 const sum=(a,d)=>a.slice(-d).reduce((x,y)=>x+(y||0),0),f20=sum(sr.fo,20),i20=sum(sr.ins,20);
 let per=[],pbr=[];if(H){const m=HIST.codes.indexOf(code),N=HIST.dates.length,L=HIST.dates[N-1],cut=String(+L.slice(0,4)-1)+L.slice(4);if(m>=0)for(let n=0;n<N;n++){if(HIST.dates[n]<cut)continue;per.push(H.f.PER[m*N+n]);pbr.push(H.f.PBR[m*N+n])}}
 body.innerHTML=`
 <div class="ahead"><div><h2>${candle(o,30)}${esc(o['종목명']||code)}</h2><p class="hint">${esc(code)} · ${esc(o['시장']||'')} · 기준일 ${esc(String(baseDay).replace(/(\d{4})(\d{2})(\d{2})/,'$1.$2.$3'))}</p></div>
  <div class="aprice"><b>${nf(o['종가'],0)}원</b><span class="${cl}">${fin(ch)?(ch>0?'▲':ch<0?'▼':'')+nf(Math.abs(ch),2)+'%':''}</span></div>
  <div class="alinks"><a href="https://finance.naver.com/item/main.naver?code=${esc(code)}" target="_blank" rel="noopener">네이버 증권</a><a href="https://finance.naver.com/item/coinfo.naver?code=${esc(code)}" target="_blank" rel="noopener">기업 실적·재무</a><button type="button" class="star" data-star="${esc(code)}" aria-pressed="${S.wl.includes(code)}">${S.wl.includes(code)?'★ 관심종목':'☆ 관심종목<span class="nomob">에 추가</span>'}</button></div></div>
 <div class="mgrid">
  ${metric('시가총액',eok(o['시가총액(억)']))}
  ${metric('PER',fv('PER',o['PER']),fin(o['PER'])?(o['재무기준']?tag(o['재무기준']==='DART'?'최근 4분기':'작년 연간'):''):tag('적자 또는 없음'))}
  ${metric('PBR',fv('PBR',o['PBR']))}
  ${metric('ROE',fv('ROE',o['ROE']))}
  ${metric('배당수익률',fv('배당수익률',o['배당수익률']))}
  ${metric('RSI(14)',fv('RSI14',rsi),fin(rsi)?tag(rsi>=70?'과열권':rsi<=30?'과매도권':'중립',rsi>=70?'up':rsi<=30?'dn':''):'')}
  ${metric('52주 고가 대비',fv('52주고가대비',hi52),fin(hi52)&&hi52>=95?tag('신고가 근처','up'):'')}
  ${metric('20일 이격도',fv('이격도20',gap),fin(gap)?tag(gap>110?'단기 과열':gap<95?'20일선 아래':'20일선 근처',gap>110?'up':gap<95?'dn':''):'')}
  ${metric('이동평균',o['정배열']===1?'정배열':'정배열 아님',o['정배열']===1?tag('상승 추세','up'):'')}
  ${metric('60일 변동성',fv('변동성60일',o['변동성60일']))}
  ${metric('외국인 20일',eok(f20),tag(f20>=0?'순매수':'순매도',f20>=0?'up':'dn'))}
  ${metric('기관 20일',eok(i20),tag(i20>=0?'순매수':'순매도',i20>=0?'up':'dn'))}
 </div>
 ${techView(sr)}${counterCard(code,o,sr)}<div class="acard"><h3 id="chTitle">주가 차트</h3>
  <div class="fctl cfc"><span class="grp">${[['d','일봉'],['w','주봉']].map(([k,l])=>`<button type="button" data-atf="${k}" aria-pressed="${tfNow===k}">${l}</button>`).join('')}</span><span class="grp">${tfNow==='w'?[[26,'6개월'],[52,'1년'],[0,'전체']].map(([v,l])=>`<button type="button" data-apw="${v}" aria-pressed="${(+S.anaPerW||0)===v}">${l}</button>`).join(''):[[60,'3개월'],[120,'6개월'],[250,'1년']].map(([v,l])=>`<button type="button" data-ap="${v}" aria-pressed="${show===Math.min(v,T)}">${l}</button>`).join('')}</span>${zoomBtns('ana')}</div>
  <div class="fctl cfc"><span class="grp">${tb('bb','볼린저')}${tb('ichi','일목')}${tb('vp','매물대')}${tb('sr','지지·저항')}${tfNow==='d'?tb('sig','신호'):''}</span><span class="grp">${tb('rsi','RSI')}${tb('sto','스토캐스틱')}${tb('macd','MACD')}</span></div>
  <div class="lg" id="chLeg"></div><div class="hv" id="chHv"></div>
  <div class="cgw" id="chWrap"><div class="ch" id="chPrice" style="height:340px"></div>${subCharts('ch',ind)}</div>
  <p class="hint">${CG_HINT} 지지·저항선은 보이는 기간 안에서 주가가 여러 번 꺾인 가격대를 자동으로 찾은 것이고, 매물대는 그 기간 거래량을 가격대별로 쌓은 왼쪽 막대로, 진한 칸이 가장 많이 거래된 가격대입니다(×3은 그 가격대에서 3번 꺾였다는 뜻). 일목균형표의 구름은 26칸 앞까지 그려집니다.</p></div>
 ${sigCard(sr,o)}
 <div class="acols">
  <div class="acard"><h3>코스피와 비교 (${show>=250?'1년':Math.round(show/20)+'개월'} 전 = 100)</h3><div class="lg"><i style="--c:var(--ink)"></i>${esc(o['종목명']||code)}<i style="--c:var(--mark)"></i>코스피</div><div class="ch" id="chRel" style="height:220px"></div>
   <table class="rt"><thead><tr><th>기간</th><th>종목</th><th>코스피</th><th>차이</th></tr></thead><tbody>${[['1개월','수익률1M',20],['3개월','수익률3M',60],['6개월','수익률6M',120],['12개월','수익률12M',245]].map(([lb,key,d])=>{const a=o[key],b=kret(d);return`<tr><td>${lb}</td><td>${pfmt(a)}</td><td>${pfmt(b)}</td><td>${fin(a)&&b!==null?pfmt(a-b):pfmt(null)}</td></tr>`}).join('')}</tbody></table></div>
  <div class="acard"><h3>밸류에이션 위치 (최근 1년, ${H?stepTxt():'매주'})</h3>${H?rangeBar('PER',per,o['PER'],'배')+rangeBar('PBR',pbr,o['PBR'],'배'):'<p class="hint">과거 데이터를 푸는 중입니다…</p>'}<p class="hint">${o['재무기준']==='DART'?'PER·ROE는 최근 4개 분기 지배주주 순이익, PBR은 최근 분기 지배주주 자본 기준입니다(금융감독원 OpenDART, 공시 다음 날부터 반영).':'PER·PBR은 직전 사업연도 실적 기준(KRX)이라, 실적이 빠르게 바뀌는 회사는 실제보다 늦게 반영됩니다.'}</p></div>
 </div>
 <div class="acols">
  <div class="acard"><h3>외국인·기관 일별 순매수 (최근 60일, 억원)</h3><div class="lg"><i style="--c:var(--fo)"></i>외국인<i style="--c:var(--in)"></i>기관</div><div class="ch" id="chFlow" style="height:220px"></div></div>
  <div class="acard"><h3>누적 순매수 (최근 ${DAILY.fdays}영업일, 억원)</h3><div class="lg"><i style="--c:var(--fo)"></i>외국인<i style="--c:var(--in)"></i>기관</div><div class="ch" id="chCum" style="height:220px"></div></div>
 </div>
 ${shortCard(sr,o)}
 <div class="acard"><h3>전략 점검</h3>${recSummary(o)}<p class="hint">오늘 데이터로 각 전략의 조건을 하나씩 대 본 결과입니다. 'Claude 추천'은 지난 5년 백테스트(한 달마다 바꾸며 같은 금액씩 산 포트폴리오 방식)에서 대형주보다 꾸준했던 가치 계열 3개입니다. 월간 추천도 이 셋이 함께 고른 종목으로 만듭니다(태그에 마우스를 올리면 근거 숫자가 보입니다). 줄을 누르면 그 전략으로 검색합니다.${H?' 오른쪽은 '+spanTxt()+' 하루씩 본 결과로, 이 종목이 그 전략의 상위 20종목에 든 횟수, 그 뒤 20일 평균 수익률, 같은 20일 동안 코스피의 평균 등락률입니다.':''}</p>
  <div class="scroll"><table class="ptbl st"><thead><tr><th>전략</th><th>조건별 결과</th><th>판정</th><th>선정 횟수</th><th>선정 후 20일</th><th>같은 기간 코스피</th></tr></thead><tbody>${stratRows(code,o)}</tbody></table></div></div>`;
 {const tf=tfNow,G=pgSeries(sr,tf),per=tf==='w'?(+S.anaPerW||0):(+S.anaPer||(innerWidth<600?120:250));
  cgBind(cgMake('ana',code,G,{tf,MAW:tf==='w'?[5,10,20]:[20,60,120],per,ind:pgInd,pre:'ch',idx:0,volL:'거래량',ttl:'주가 차트',sig:1}))}
 const close=sl(sr.close);
 const ks=sl(k),b0=close.find(v=>v!==null),k0=ks.find(v=>v!==null);
 svgChart($('chRel'),(W,Hh)=>lineSvg(W,Hh,dates,[{v:ks.map(v=>v===null||!k0?null:v/k0*100),c:'var(--mark)',end:1},{v:close.map(v=>v===null?null:v/b0*100),c:'var(--ink)',w:1.8,end:1}],{}));
 const fd=DAILY.fdates||DAILY.dates.slice(-DAILY.fdays);
 drawShort(sr);
 svgChart($('chFlow'),(W,Hh)=>barSvg(W,Hh,fd.slice(-60),[{v:sr.fo.slice(-60),c:'var(--fo)'},{v:sr.ins.slice(-60),c:'var(--in)'}]));
 const cum=a=>{let s=0;return a.map(v=>(s+=(v||0)))};
 svgChart($('chCum'),(W,Hh)=>lineSvg(W,Hh,fd,[{v:cum(sr.fo),c:'var(--fo)',w:1.8,end:1},{v:cum(sr.ins),c:'var(--in)',w:1.8,end:1}],{zero:1}));
}
/* Claude 추천 전략: 2026년 12월 포트폴리오 방식 백테스트(지난 5년, 한 달마다 교체)에서 대형주보다 꾸준했던 가치 계열 3개(main). 강한 추세는 이 방식에서 대형주에 뒤져 뺐다 */
function recTag(pi){const r=PP&&PP[pi],f=v=>v===null||v===undefined?'–':(v>0?'+':'')+nf(v,2)+'%';
 const t=`지난 5년 백테스트에서 성과가 꾸준해 Claude가 기본 전략으로 추천한 것입니다.${r&&r.n60?` 고른 뒤 60일 평균 ${f(r.r60)}, 같은 기간 대형주 동일 비중 ${f(r.e60)}, 코스피 ${f(r.k60)}.`:''} 앞으로의 수익을 보장하지 않습니다.`;
 return`<em class="tag rec" title="${esc(t)}">Claude 추천</em>`}
function stratCheck(o){return P.map((p,pi)=>{const cs=toConds(EP(p).c).filter(c=>FM[c.k].u==='b'||fin(c.min)||fin(c.max)),res=cs.map(c=>({c,ok:pass(o,c)}));return{p,pi,res,fail:res.filter(r=>!r.ok).length}})}
function recSummary(o){const all=stratCheck(o).filter(x=>x.p.main);if(!all.length)return'';const ok=all.filter(x=>!x.fail),near=all.slice().sort((a,b)=>a.fail-b.fail)[0];
 return`<p class="recsum"><em class="tag rec">Claude 추천</em> ${ok.length?`이 종목은 추천 전략 중 <b>${ok.map(x=>esc(x.p.n)).join('·')}</b>의 조건을 모두 충족합니다.`:`추천 전략(${all.map(x=>esc(x.p.n)).join('·')}) 가운데 조건을 모두 충족하는 전략은 없습니다. 가장 가까운 것은 ${esc(near.p.n)}(${near.fail}개 미달)입니다.`}</p>`}
function stratRows(code,o){
 const m=H?HIST.codes.indexOf(code):-1;
 return P.map((p,pi)=>{
  const cs=toConds(EP(p).c).filter(c=>FM[c.k].u==='b'||fin(c.min)||fin(c.max));
  const res=cs.map(c=>({c,ok:pass(o,c)})),fail=res.filter(r=>!r.ok).length;
  const chips=res.map(({c,ok})=>`<span class="cc ${ok?'ok':'no'}">${ok?'✓':'✗'} ${esc(FM[c.k].l.replace(/\(.*\)/,''))} ${esc(fv(c.k,o[c.k]))}</span>`).join('');
  let cnt='–',r20=null,x20=null;
  if(m>=0&&PPICK){const N=HIST.dates.length,R=[],X=[];let c=0;for(let n=0;n<N;n++){if((PPICK[pi][n]||[]).includes(m)){c++;const r=H.f._r20[m*N+n]-COST,kr=HIST.kospi[20][n];if(!isNaN(r)){R.push(r);if(kr!==null)X.push(kr)}}}
   cnt=`${c}회 / ${N}회`;r20=R.length?R.reduce((a,b)=>a+b,0)/R.length:null;x20=X.length?X.reduce((a,b)=>a+b,0)/X.length:null}
  return`<tr class="pr${p.main?' rec':''}" data-sp="${p.id}"><td class="nm"><b>${esc(p.n)}</b>${p.main?recTag(pi):''}${guardTag(pi)}${p.main&&PP&&PP[pi]&&PP[pi].n60?`<small class="recw">5년 백테스트: 고른 뒤 60일 평균 ${pfmt(PP[pi].r60)} · 대형주 동일 비중 ${pfmt(PP[pi].e60)}</small>`:''}</td><td class="ccs">${chips}</td><td>${fail?`<span class="dn">${fail}개 미달</span>`:'<span class="up">충족</span>'}</td><td>${cnt}</td><td>${pfmt(r20)}</td><td>${pfmt(x20)}</td></tr>`}).join('');
}
$('tabOne').addEventListener('click',()=>setView('one'));
$('tabScr').addEventListener('click',()=>setView('scr'));
$('tabAna').addEventListener('click',()=>setView('ana'));
$('tabFlow').addEventListener('click',()=>setView('flow'));
$('tabMkt').addEventListener('click',()=>setView('mac'));
$('tabWatch').addEventListener('click',()=>setView('watch'));
const XKEYS=['wl','custom','flow','reg','sugDone','mkt','exPref','exSpac','exLoss','topN','sort','autoReload','anaPer','anaInd','anaTf','anaPerW','guard','todayN','ph','pv','mk','themes','wgrp','wgo','wsort','wcols'];
$('xferOut').addEventListener('click',async()=>{const o={v:1};for(const k of XKEYS)if(S[k]!==undefined)o[k]=S[k];
 const code='KS1:'+btoa(unescape(encodeURIComponent(JSON.stringify(o))));$('xferBox').value=code;$('xferBox').select();
 let ok=false;try{await navigator.clipboard.writeText(code);ok=true}catch(e){try{ok=document.execCommand('copy')}catch(e2){}}
 $('xferMsg').textContent=ok?'복사했습니다. 다른 기기에 붙여 넣으세요.':'코드를 길게 눌러 복사하세요.'});
$('xferIn').addEventListener('click',()=>{const v=$('xferBox').value.trim();
 try{if(!v.startsWith('KS1:'))throw 0;const o=JSON.parse(decodeURIComponent(escape(atob(v.slice(4)))));
  const n=(o.wl||[]).length;for(const k of XKEYS)if(o[k]!==undefined)S[k]=o[k];save();$('xferMsg').textContent=`가져왔습니다(관심종목 ${n}개). 화면을 새로 고칩니다…`;setTimeout(()=>location.reload(),800)}
 catch(e){$('xferMsg').textContent='올바른 설정 코드가 아닙니다. 코드 전체를 붙여 넣었는지 확인하세요.'}});
/* PC 검색기가 클라우드 서버 페이지로 넘어올 때 붙여 준 관심종목·설정(# 뒤는 서버로 전송되지 않음)을 한 번 받아들인다 */
if(location.hash.startsWith('#ks=')){try{const v=decodeURIComponent(location.hash.slice(4));if(v.startsWith('KS1:')){const o=JSON.parse(decodeURIComponent(escape(atob(v.slice(4)))));for(const k of XKEYS)if(o[k]!==undefined)S[k]=o[k];save()}}catch(e){}
 try{history.replaceState(null,'',location.pathname+location.search)}catch(e){}}
$('flowBody').addEventListener('click',e=>{const b=e.target.closest('[data-fk]');if(b){const v=b.dataset.fv;S.flow[b.dataset.fk]=v===''||isNaN(+v)?v:+v;save();renderFlow();return}
 const r=e.target.closest('[data-fc]');if(r){openAna(r.dataset.fc)}});
$('watchChips').addEventListener('click',e=>{const x=e.target.closest('[data-wx]');if(x){S.wl=S.wl.filter(c=>c!==x.dataset.wx);save();renderAna();return}const b=e.target.closest('[data-w]');if(b){S.watch=b.dataset.w;save();renderAna()}});
$('watchChips').addEventListener('submit',e=>{e.preventDefault();if(addWatch($('wlAdd').value))renderAna()});
$('anaBody').addEventListener('click',e=>{const st=e.target.closest('[data-star]');if(st){const c=st.dataset.star;if(S.wl.includes(c))S.wl=S.wl.filter(x=>x!==c);else S.wl.push(c);save();
  const on=S.wl.includes(c);st.setAttribute('aria-pressed',on);st.textContent=on?'★ 관심종목':'☆ 관심종목에 추가';renderWatchChips();renderWl();return}
 const ap=e.target.closest('[data-ap]');if(ap){S.anaPer=+ap.dataset.ap;save();renderAna();return}
 const atf=e.target.closest('[data-atf]');if(atf){S.anaTf=atf.dataset.atf;save();renderAna();return}
 const apw=e.target.closest('[data-apw]');if(apw){S.anaPerW=+apw.dataset.apw;save();renderAna();return}
 const ai=e.target.closest('[data-ai]');if(ai){const k=ai.dataset.ai;S.anaInd=pgInd();S.anaInd[k]=S.anaInd[k]?0:1;save();renderAna();return}const r=e.target.closest('[data-sp]');if(!r)return;applyPreset(r.dataset.sp);setView('scr');full()});
$('list').addEventListener('click',e=>{const b=e.target.closest('[data-ana]');if(!b)return;e.stopPropagation();openAna(b.dataset.ana)});
$('list').addEventListener('click',e=>{const b=e.target.closest('[data-addw]');if(!b)return;e.stopPropagation();addWatch(b.dataset.addw);b.textContent='관심종목에 추가됨';});
async function initDaily(){if(!DAILY)return;try{await loadDaily()}catch(e){DQ=null}if(S.view==='ana')renderAna();if(S.view==='flow')renderFlow();if(S.view==='mac')renderMac();if(S.view==='watch')renderWatch()}
/* ---------- 공통: 종목명 목록(주식+ETF) ---------- */
function ensureNames(etf){if(!$('stockNames')){const dl=document.createElement('datalist');dl.id='stockNames';document.body.appendChild(dl)}
 const E=etf&&MKT&&MKT.etf?MKT.etf:null,key=E?'etf':'stk';if($('stockNames').dataset.k===key&&$('stockNames').children.length)return;$('stockNames').dataset.k=key;
 $('stockNames').innerHTML=D.filter(r=>r['우선주']!==1&&r['스팩']!==1).map(r=>`<option value="${esc(r['종목명'])}">${esc(r['종목코드'])}</option>`).join('')+(E?E.n.map((n,i)=>`<option value="${esc(n)}">ETF ${esc(E.codes[i])}</option>`).join(''):'')}
/* ---------- 관심종목 ---------- */
function etfRow(code){const E=MKT&&MKT.etf;if(!E)return null;const i=E.codes.indexOf(code);if(i<0)return null;
 return{'종목코드':code,'종목명':E.n[i],'종가':E.c[i],'시가':E.o[i],'고가':E.h[i],'저가':E.l[i],'등락률':E.r[i],'거래대금(억)':E.a?E.a[i]:null,etf:1}}
function itemOf(code){return D.find(r=>r['종목코드']===code)||etfRow(code)}
function findItem(q){q=String(q||'').trim();if(!q)return null;for(const a of renamedOf(q)){const c=findItem0(a);if(c)return c}return findItem0(q)}
function findItem0(q){q=String(q||'').trim();if(!q)return null;const nz=x=>String(x).replace(/\s/g,'').toUpperCase(),Q=nz(q),E=MKT&&MKT.etf;
 const o=D.find(r=>r['종목코드']===q.padStart(6,'0'))||D.find(r=>nz(r['종목명'])===Q);if(o)return o['종목코드'];
 if(E){const i=E.codes.indexOf(q.padStart(6,'0'));if(i>=0)return E.codes[i];const j=E.n.findIndex(n=>nz(n)===Q);if(j>=0)return E.codes[j]}
 const p=D.find(r=>nz(r['종목명']).includes(Q));return p?p['종목코드']:null}
function wGroups(){const g=S.wgrp||{},order=Array.isArray(S.wgo)?S.wgo:[],map=new Map();
 for(const c of S.wl){const n=g[c]||'관심종목';if(!map.has(n))map.set(n,[]);map.get(n).push(c)}
 return[...order.filter(n=>map.has(n)),...[...map.keys()].filter(n=>!order.includes(n))].map(n=>[n,map.get(n)])}
function renderWatch(){
 const body=$('watchBody');if(!body)return;ensureNames(1);if(!Array.isArray(S.wl))S.wl=[];
 const sg=(v,d=2,u='%')=>v===null||v===undefined||!isFinite(v)?'–':`<span class="${v>0?'up':v<0?'dn':''}">${v>0?'+':''}${nf(v,d)}${u}</span>`;
 const eok=v=>v===null||v===undefined||!isFinite(v)?'–':`<span class="${v>0?'up':v<0?'dn':''}">${v>0?'+':''}${nf(v,0)}억</span>`;
 // 시장 줄
 let mk='';const nmK=m=>m==='KOSPI'?'코스피':'코스닥';
 if(MKT&&MKT.inv)for(const m of ['KOSPI','KOSDAQ']){const V=MKT.inv[m];if(!V)continue;const i=V.d.length-1;
  mk+=`<div class="mrow"><span class="mchip">${nmK(m)}</span><span>외인 ${eok(V.fo[i])}</span><span>기관 ${eok(V.ins[i])}</span>${V.ind?`<span>개인 ${eok(V.ind[i])}</span>`:''}<span class="hint">${dd(V.d[i])} 순매수</span></div>`}
 const idxRows=[];if(MKT&&MKT.idx)for(const m of ['KOSPI','KOSDAQ']){const I=MKT.idx[m];if(!I)continue;const n=I.c.length,c=I.c[n-1],p=I.c[n-2];idxRows.push(`<tr><td class="wn"><div><b>${nmK(m)}</b><small>${dd(I.d[n-1])}</small></div></td><td>${nf(c,2)}</td><td>${sg(p?(c/p-1)*100:null)}</td><td>${I.a?nf(I.a[n-1]/10000,1)+'조':'–'}</td><td colspan="6"></td></tr>`)}
 const NT=ASOF&&ASOF.mkt&&ASOF.mkt.night;if(NT)idxRows.push(`<tr><td class="wn"><div><b>K200 야간선물</b><small>${esc(NT.night||'')} 밤</small></div></td><td>${nf(NT.v,2)}</td><td>${sg(NT.c)}</td><td>–</td><td colspan="6"></td></tr>`);
 // 종목 줄
 const so=S.wsort||'',key={chg:o=>o['등락률'],amt:o=>o['거래대금(억)'],name:o=>o['종목명']}[so];
 const row=code=>{const o=itemOf(code);if(!o)return`<tr><td class="wn"><div><b>${esc(code)}</b><small>찾을 수 없음</small></div></td><td colspan="8"></td><td class="wx"><button type="button" data-wdel="${esc(code)}" aria-label="빼기">×</button></td></tr>`;
  const tags=[];if(!o.etf){if(o['20일선돌파']===1)tags.push(['up','20일선 돌파']);if(o['60일선돌파']===1)tags.push(['up','60일선 돌파']);if(o['골든크로스5일']===1)tags.push(['up','골든크로스']);if(o['52주신고가']===1)tags.push(['up','신고가']);
   if(fin(o['거래량배율'])&&o['거래량배율']>=2)tags.push(['','거래량 '+nf(o['거래량배율'],1)+'배']);for(const x of wlChanges(o))tags.push([x.on?'up':'dn',`'${x.n}' ${x.on?'편입':'이탈'}`])}
  return`<tr class="wr${o.etf?' etfr':''}" data-wgo="${o.etf?'':esc(code)}"><td class="wn"><div>${fin(o['시가'])?candle(o,16):''}<b>${esc(o['종목명'])}</b>${o.etf?'<span class="etf">ETF</span>':''}</div></td>
   <td>${fin(o['종가'])?nf(o['종가'],0):'–'}</td><td>${sg(o['등락률'])}</td><td>${fin(o['거래대금(억)'])?nf(o['거래대금(억)'],o['거래대금(억)']<10?1:0)+'억':'–'}</td>
   <td>${o.etf||!fin(o['거래량배율'])?'–':nf(o['거래량배율'],1)+'배'}</td><td>${o.etf?'–':eok(o['외국인순매수5일(억)'])}</td><td>${o.etf?'–':eok(o['기관순매수5일(억)'])}</td><td>${o.etf?'–':sg(o['52주고가대비'],1)}</td>
   <td class="wb">${tags.map(([c,l])=>`<span class="tg ${c}">${esc(l)}</span>`).join('')}</td><td class="wx"><button type="button" data-wdel="${esc(code)}" aria-label="${esc(o['종목명'])} 빼기">×</button></td></tr>`};
 const grp=wGroups(),sortCodes=a=>!key?a:a.slice().sort((x,y)=>{const A=itemOf(x),B=itemOf(y);if(!A||!B)return!A-!B;const u=key(A),v=key(B);return so==='name'?String(u).localeCompare(String(v),'ko'):(v??-1e18)-(u??-1e18)});
 const th=(k,l)=>`<th><button type="button" class="lnk" data-wsort="${k}">${l}${so===k?' ▼':''}</button></th>`;
 const gnames=grp.map(g=>g[0]);
 body.innerHTML=`${mk}${watchDiv()}<div class="scroll"><table class="wtbl"><thead><tr>${th('name','종목')}<th>현재가</th>${th('chg','일간')}${th('amt','거래대금')}<th>평소 대비</th><th>외인 5일</th><th>기관 5일</th><th>52주 고점 대비</th><th>신호·전략</th><th></th></tr></thead>
 <tbody>${idxRows.join('')}${grp.map(([g,cs])=>`<tr class="gh"><td colspan="10">${esc(g)} <span class="hint">${cs.length}</span></td></tr>`+sortCodes(cs).map(row).join('')).join('')}</tbody></table></div>
 ${S.wl.length?'':'<div class="wempty"><b>아직 관심종목이 없습니다</b><span>아래 칸에 종목이나 ETF 이름을 넣고 [추가]를 누르세요. 종목 분석 화면의 ☆로도 넣을 수 있습니다.</span></div>'}
 <form class="wform" id="wtAdd"><input id="wtName" list="stockNames" placeholder="종목·ETF 이름 또는 코드" autocomplete="off"><input id="wtGrp" list="wtGroups" placeholder="그룹(비우면 관심종목)" value="${esc(S.wlastG||'')}"><datalist id="wtGroups">${gnames.map(n=>`<option value="${esc(n)}">`).join('')}</datalist><button class="btn dark" type="submit">추가</button><span class="hint" id="wtMsg"></span></form>
 <details class="thed" id="wtEdit"><summary>그룹 고치기</summary><p class="hint">한 줄에 그룹 하나씩 '그룹명: 종목, 종목, …' 형식입니다. 종목코드(6자리)와 ETF 이름도 됩니다. 순서대로 보이고, 여기 없는 종목은 관심종목에서 빠집니다.</p>
 <textarea id="wtBox" rows="8" spellcheck="false">${esc(grp.map(([g,cs])=>`${g}: ${cs.map(c=>(itemOf(c)||{})['종목명']||c).join(', ')}`).join('\n'))}</textarea><div class="fctl"><button class="btn dark" type="button" data-wsave="1">저장</button><span class="hint" id="wtEmsg"></span></div></details>`;
}
$('watchBody').addEventListener('submit',e=>{e.preventDefault();const q=$('wtName').value,g=$('wtGrp').value.trim(),c=findItem(q);
 if(!c){$('wtMsg').textContent=`'${q}'에 맞는 종목이나 ETF를 찾지 못했습니다.`;return}
 if(!S.wl.includes(c))S.wl.push(c);S.wgrp=S.wgrp||{};if(g){S.wgrp[c]=g;S.wlastG=g;S.wgo=Array.isArray(S.wgo)?S.wgo:[];if(!S.wgo.includes(g))S.wgo.push(g)}save();renderWatch()});
$('watchBody').addEventListener('click',e=>{
 const d=e.target.closest('[data-wdel]');if(d){const c=d.dataset.wdel;S.wl=S.wl.filter(x=>x!==c);if(S.wgrp)delete S.wgrp[c];save();renderWatch();return}
 const so=e.target.closest('[data-wsort]');if(so){S.wsort=S.wsort===so.dataset.wsort?'':so.dataset.wsort;save();renderWatch();return}
 if(e.target.closest('[data-wsave]')){const lines=$('wtBox').value.split('\n').map(x=>x.trim()).filter(Boolean),wl=[],gr={},go=[],miss=[];
  for(const ln of lines){const i=ln.indexOf(':');const g=i>0?ln.slice(0,i).trim():'관심종목',items=(i>0?ln.slice(i+1):ln).split(',').map(x=>x.trim()).filter(Boolean);if(!go.includes(g))go.push(g);
   for(const it of items){const c=findItem(it);if(!c){miss.push(it);continue}if(!wl.includes(c))wl.push(c);if(g!=='관심종목')gr[c]=g}}
  S.wl=wl;S.wgrp=gr;S.wgo=go;save();renderWatch();if(miss.length)setTimeout(()=>{const m=$('wtMsg');if(m)m.textContent='찾지 못해 뺀 것: '+miss.join(', ')},0);return}
 const r=e.target.closest('tr.wr');if(r&&r.dataset.wgo&&!e.target.closest('button')){S.watch=r.dataset.wgo;setView('ana')}});
/* ---------- 시장 ---------- */
const THEMES0=[['방산','한화에어로스페이스,현대로템,LIG넥스원|LIG디펜스앤에어로스페이스,한국항공우주,한화시스템,풍산,쎄트렉아이,아이쓰리시스템,빅텍'],
 ['조선','HD한국조선해양,HD현대중공업,삼성중공업,한화오션,한화엔진,HD현대마린솔루션,세진중공업'],
 ['원전','두산에너빌리티,한전기술,한전KPS,한국전력,비에이치아이,우리기술,보성파워텍,우진'],
 ['전력기기','HD현대일렉트릭,LS ELECTRIC,효성중공업,LS,일진전기,제룡전기,대한전선,가온전선'],
 ['반도체','삼성전자,SK하이닉스,한미반도체,리노공업,이오테크닉스,주성엔지니어링,ISC,원익IPS,HPSP,테크윙'],
 ['2차전지','LG에너지솔루션,삼성SDI,SK이노베이션,에코프로비엠,에코프로,포스코퓨처엠,엘앤에프,LG화학,코스모신소재'],
 ['바이오','삼성바이오로직스,셀트리온,알테오젠,유한양행,SK바이오팜,한미약품,리가켐바이오,HLB,에이비엘바이오,펩트론'],
 ['자동차','현대차,기아,현대모비스,HL만도,현대위아,한온시스템,에스엘,화신'],
 ['은행','KB금융,신한지주,하나금융지주,우리금융지주,기업은행,BNK금융지주,iM금융지주|DGB금융지주,JB금융지주,카카오뱅크'],
 ['증권','미래에셋증권,한국금융지주,NH투자증권,삼성증권,키움증권,대신증권,한화투자증권'],
 ['인터넷·게임','NAVER,카카오,크래프톤,엔씨|036570,넷마블,펄어비스,시프트업,카카오게임즈'],
 ['화장품','아모레퍼시픽,LG생활건강,에이피알,코스맥스,한국콜마,실리콘투,브이티,달바글로벌'],
 ['건설','현대건설,삼성물산,대우건설,GS건설,DL이앤씨,IPARK현대산업개발|294870,금호건설'],
 ['철강·소재','POSCO홀딩스,현대제철,고려아연,풍산,세아베스틸지주,동국제강,KG스틸'],
 ['화학·정유','LG화학,롯데케미칼,금호석유화학,한화솔루션,S-Oil,SK이노베이션,OCI홀딩스,효성티앤씨'],
 ['유통·음식료','이마트,롯데쇼핑,BGF리테일,GS리테일,CJ제일제당,오리온,농심,삼양식품'],
 ['통신','SK텔레콤,KT,LG유플러스,SK스퀘어'],
 ['항공·해운','대한항공,제주항공,진에어,HMM,팬오션,대한해운,현대글로비스'],
 ['엔터·미디어','하이브,JYP Ent.,에스엠,와이지엔터테인먼트,CJ ENM,스튜디오드래곤,디어유'],
 ['로봇','레인보우로보틱스,두산로보틱스,로보티즈,유진로봇,에스피지,티로보틱스,뉴로메카']];
/* 이름이 바뀌었거나 합병된 종목: 예전 이름 → 지금 찾을 이름·코드(직접 고친 테마·관심종목 목록도 그대로 찾게) */
const RENAMED={'엔씨소프트':['036570','엔씨','NC'],'NCSOFT':['036570','엔씨','NC'],'HDC현대산업개발':['294870','IPARK현대산업개발','아이파크현대산업개발'],'HDC현산':['294870','IPARK현대산업개발'],'HD현대미포':['329180','HD현대중공업'],'현대미포조선':['329180','HD현대중공업']};
const renamedOf=x=>RENAMED[String(x).replace(/\s/g,'').toUpperCase()]||RENAMED[String(x).replace(/\s/g,'')]||[];
const themeList=()=>Array.isArray(S.themes)&&S.themes.length?S.themes:THEMES0;
const themeText=l=>l.map(([n,s])=>`${n}: ${s.split(',').map(x=>x.trim()).join(', ')}`).join('\n');
function themeMembers(spec){const norm=x=>String(x).replace(/\s/g,'').toUpperCase(),byName=new Map(D.map(r=>[norm(r['종목명']),r])),byCode=new Map(D.map(r=>[r['종목코드'],r])),out=[],miss=[];
 for(const it of spec.split(',').map(x=>x.trim()).filter(Boolean)){const alts=it.split('|').map(x=>x.trim()).flatMap(a=>[a,...renamedOf(a)]);const o=alts.map(a=>byCode.get(a.padStart(6,'0'))||byName.get(norm(a))).find(Boolean);if(o){if(!out.includes(o))out.push(o)}else miss.push(it)}
 return{out,miss}}
function themeRows(){const L=[5,20,60],res=[];
 for(const[name,spec]of themeList()){const{out,miss}=themeMembers(spec),mem=[];
  for(const o of out){const sr=series(o['종목코드']);if(!sr)continue;const c=sr.close,n=c.length,last=c[n-1],r=L.map(k=>n>k&&c[n-1-k]&&last?(last/c[n-1-k]-1)*100:null);mem.push({o,r,w:fin(o['시가총액(억)'])?o['시가총액(억)']:0})}
  const agg=L.map((_,j)=>{let s=0,w=0;for(const m of mem)if(m.r[j]!==null&&m.w>0){s+=m.r[j]*m.w;w+=m.w}return w?s/w:null});
  res.push({name,mem,agg,miss})}
 return res}

const MKT=/*MX*//*__MKT__*/null/*MX*/;
function themeHtml(){
 if(!DAILY)return'<p class="hint">테마 흐름은 PC에 설치한 검색기에서 볼 수 있습니다.</p>';if(!DQ)return'<p class="hint">일별 데이터를 푸는 중입니다…</p>';
 const F=S.mk,tp=F.tp||'m1',j={w1:0,m1:1,m3:2}[tp],rows=themeRows().sort((a,b)=>(b.agg[j]??-1e9)-(a.agg[j]??-1e9)),mx=Math.max(1,...rows.map(r=>Math.abs(r.agg[j]||0)));
 const pc=v=>v===null||v===undefined?'–':`<span class="${v>0?'up':v<0?'dn':''}">${v>0?'+':''}${nf(v,2)}%</span>`,bar=v=>`<span class="secbar" style="width:${Math.min(60,Math.round(Math.abs(v||0)/mx*60))}px;background:${(v||0)>=0?'var(--up)':'var(--dn)'}"></span>`;
 const miss=rows.flatMap(r=>r.miss.map(x=>r.name+'·'+x));
 return`<div class="scroll"><table class="ftbl thm"><thead><tr><th>테마</th><th></th>${[['w1','1주'],['m1','1개월'],['m3','3개월']].map(([k,l])=>`<th><button type="button" class="lnk" data-tp="${k}">${l}${tp===k?' ▼':''}</button></th>`).join('')}<th>종목</th></tr></thead><tbody>${rows.map(r=>{const op=F.open===r.name;
  return`<tr data-to="${esc(r.name)}" class="tr${op?' on':''}"><td><b>${op?'▾':'▸'} ${esc(r.name)}</b></td><td>${bar(r.agg[j])}</td>${r.agg.map(pc).map(x=>`<td>${x}</td>`).join('')}<td>${r.mem.length}</td></tr>`+(op?r.mem.slice().sort((a,b)=>(b.r[j]??-1e9)-(a.r[j]??-1e9)).map(m=>`<tr class="tm" data-fc="${m.o['종목코드']}"><td>&nbsp;&nbsp;&nbsp;${esc(m.o['종목명'])} <small class="hint">${eokS(m.w)}</small></td><td>${bar(m.r[j])}</td>${m.r.map(pc).map(x=>`<td>${x}</td>`).join('')}<td></td></tr>`).join(''):'')}).join('')}</tbody></table></div>
 ${miss.length?`<p class="hint">찾지 못한 종목(이름이 바뀌었거나 상장폐지): ${esc(miss.join(', '))}</p>`:''}
 <details class="thed"${F.edit?' open':''}><summary>테마 고치기</summary><p class="hint">한 줄에 테마 하나씩 '테마명: 종목명, 종목명, …' 형식으로 적습니다. 종목코드(6자리)도 됩니다. 이 기기의 브라우저에 저장됩니다.</p>
 <textarea id="thBox" rows="10" spellcheck="false">${esc(themeText(themeList()))}</textarea><div class="fctl"><button class="btn dark" type="button" data-th="save">저장</button><button class="btn" type="button" data-th="reset">기본값으로</button><span class="hint" id="thMsg"></span></div></details>`;
}
const eokS=v=>!v?'':v>=10000?nf(v/10000,1)+'조':nf(v,0)+'억';
function renderMac(){
 anaObs.forEach(o=>o.disconnect());anaObs=[];
 const body=$('macBody');if(!body)return;
 if(!MKT||!MKT.idx||!Object.keys(MKT.idx).length){body.innerHTML='<p class="hint">시장 데이터가 아직 없습니다. 다음 수집 뒤에 나옵니다.</p>';return}
 S.mk=Object.assign({m:'KOSPI',per:innerWidth<600?120:250,ind:{bb:0,rsi:1,macd:0},sp:'m1'},S.mk||{});const F=S.mk,m=MKT.idx[F.m]?F.m:Object.keys(MKT.idx)[0],I=MKT.idx[m],nmK=m==='KOSPI'?'코스피':'코스닥';
 const T=I.d.length,show=Math.min(+F.per,T),sl=a=>a?a.slice(T-show):null,dates=sl(I.d),dd=x=>String(x).replace(/\d{4}(\d{2})(\d{2})/,'$1.$2'),d8=x=>String(x).replace(/(\d{4})(\d{2})(\d{2})/,'$1.$2.$3');
 const c=I.c,last=c[T-1],prev=c[T-2],chg=prev?(last/prev-1)*100:null,m20=ma(c,20),m60=ma(c,60),m120=ma(c,120),yr=c.slice(-250),hi=Math.max(...yr),lo=Math.min(...yr);
 const bb=bollOf(c),ind=mxInd(),btn=(k,v,l,on)=>`<button type="button" data-${k}="${v}" aria-pressed="${on}">${l}</button>`;
 const rsiA=sl(rsiOf(c)),e12=ema(c,12),e26=ema(c,26),mac=e12.map((v,i)=>v===null||e26[i]===null?null:v-e26[i]),msig=ema(mac,9),mh=mac.map((v,i)=>v===null||msig[i]===null?null:v-msig[i]);
 // 투자자
 const V=MKT.inv&&MKT.inv[m],vs=(a,n)=>a?a.slice(-n).reduce((x,y)=>x+(y||0),0):null,eok=v=>v===null?'–':`<span class="${v>0?'up':v<0?'dn':''}">${v>0?'+':''}${nf(v,0)}억</span>`;
 // 체력
 let B=null;const BR=DAILY&&DAILY.br&&DAILY.br[m]?{d:DAILY.br.d.slice(),...Object.fromEntries(Object.entries(DAILY.br[m]).map(([k,a])=>[k,a.slice()]))}:null,bt=MKT.brt&&MKT.brt[m];
 if(BR){if(bt&&MKT.brt.d>BR.d[BR.d.length-1]){BR.d.push(MKT.brt.d);['up','dn','nh','nl','a20'].forEach(k=>BR[k].push(bt[k]))}B=BR}
 const bN=B?Math.min(show,B.d.length):0,bs=a=>a.slice(-bN),adl=B?(()=>{let s=0;return B.up.map((u,i)=>(s+=u-B.dn[i]))})():null;
 // 업종
 const SEC=(MKT.sec&&MKT.sec[m]||[]).slice().sort((a,b)=>({w1:1,m1:2,m3:3}[F.sp],(b[{w1:1,m1:2,m3:3}[F.sp]]??-1e9)-(a[{w1:1,m1:2,m3:3}[F.sp]]??-1e9)));
 const smax=Math.max(1,...SEC.map(r=>Math.abs(r[{w1:1,m1:2,m3:3}[F.sp]]||0))),pc=v=>v===null||v===undefined?'–':`<span class="${v>0?'up':v<0?'dn':''}">${v>0?'+':''}${nf(v,2)}%</span>`;
 const k60=m60[T-1],reg=k60?(last>=k60?'<span class="up">60일선 위(상승 국면)</span>':'<span class="dn">60일선 아래(하락 국면)</span>'):'';
 body.innerHTML=`<div class="fctl"><span class="grp">${Object.keys(MKT.idx).map(k=>btn('mk',k,k==='KOSPI'?'코스피':'코스닥',k===m)).join('')}</span><span class="grp">${[[60,'3개월'],[120,'6개월'],[250,'1년']].map(([v,l])=>btn('mp',v,l,show===Math.min(v,T))).join('')}</span></div>
 <div class="fsec"><h3>${nmK} 지수</h3>
  <div class="mhead"><b>${nf(last,2)}</b>${chg===null?'':`<span class="${chg>0?'up':chg<0?'dn':''}">${chg>0?'▲':chg<0?'▼':''}${nf(Math.abs(chg),2)}%</span>`}<span class="hint">${d8(I.d[T-1])} · ${reg} · 1년 고점 대비 ${nf((last/hi-1)*100,1)}%</span></div>
  <div class="fctl cfc"><span class="grp">${[['bb','볼린저'],['ichi','일목'],['vp','매물대'],['sr','지지·저항']].map(([k,l])=>btn('mi',k,l,!!ind[k])).join('')}</span><span class="grp">${[['rsi','RSI'],['sto','스토캐스틱'],['macd','MACD']].map(([k,l])=>btn('mi',k,l,!!ind[k])).join('')}</span>${zoomBtns('mac')}</div>
  <p class="hint" id="mxTitle" style="margin:0 0 2px"></p><div class="lg" id="mxLeg"></div><div class="hv" id="mxHv"></div>
  <div class="cgw" id="mxWrap"><div class="ch" id="mxPrice" style="height:340px"></div>${subCharts('mx',ind)}</div>
  <p class="hint">${CG_HINT}</p></div>
 <div class="fsec"><h3>시장 전체 수급</h3><p>${nmK} 전체에서 투자자별로 사고판 금액의 차이(순매수, 억원)입니다.</p>
  ${V?`<div class="scroll"><table class="ftbl"><thead><tr><th>투자자</th><th></th><th>오늘</th><th>5일</th><th>20일</th><th>60일</th></tr></thead><tbody>${[['외국인','fo'],['기관','ins'],['개인','ind']].filter(([,k])=>V[k]).map(([l,k])=>`<tr><td>${l}</td><td></td><td>${eok(vs(V[k],1))}</td><td>${eok(vs(V[k],5))}</td><td>${eok(vs(V[k],20))}</td><td>${eok(vs(V[k],60))}</td></tr>`).join('')}</tbody></table></div>
  <div class="lg sub"><i style="--c:var(--fo)"></i>외국인<i style="--c:var(--in)"></i>기관${V.ind?'<i style="--c:var(--mute)"></i>개인':''} · 최근 60일 일별</div><div class="ch" id="mxInv" style="height:200px"></div>
  <div class="lg sub">누적 순매수 (${show>=250?'1년':Math.round(show/20)+'개월'}, 억원)</div><div class="ch" id="mxCum" style="height:200px"></div>`:'<p class="hint">투자자별 데이터를 받지 못했습니다.</p>'}</div>
 <div class="fsec"><h3>시장 체력</h3><p>지수는 몇몇 대형주만으로도 움직입니다. 실제로 얼마나 많은 종목이 함께 오르는지 보면 장세의 질을 알 수 있습니다.</p>
  ${bt?`<div class="mstat"><span>오늘 상승 <b class="up">${nf(bt.up,0)}</b></span><span>하락 <b class="dn">${nf(bt.dn,0)}</b></span><span>52주 신고가 <b>${nf(bt.nh,0)}</b></span><span>52주 신저가 <b>${nf(bt.nl,0)}</b></span><span>20일선 위 <b>${bt.a20===null?'–':nf(bt.a20,1)+'%'}</b></span></div>`:''}
  ${B?`<div class="lg sub">20일선 위 종목 비율(%) · 80% 이상 과열, 20% 이하 침체</div><div class="ch" id="mxA20" style="height:170px"></div>
  <div class="lg sub">상승−하락 누적선(ADL) · 지수는 오르는데 이 선이 내려가면 일부 종목만 오르는 쏠림 장세</div><div class="ch" id="mxAdl" style="height:170px"></div>
  <div class="lg sub"><i style="--c:var(--up)"></i>52주 신고가 종목 수<i style="--c:var(--dn)"></i>신저가 종목 수 · 최근 60일</div><div class="ch" id="mxHl" style="height:170px"></div>`:'<p class="hint">시장 체력 이력은 과거 데이터를 만든 뒤에 나옵니다.</p>'}</div>
 <div class="fsec"><h3>테마 흐름</h3><p>테마별 대표 종목을 시가총액 가중으로 묶은 수익률입니다(코스피·코스닥 구분 없음). 줄을 누르면 구성 종목이 보이고, 종목을 누르면 종목 분석으로 갑니다. 테마 구성은 직접 고칠 수 있습니다.</p>${themeHtml()}</div>
 <details class="fsec secd"${F.secOpen?' open':''}><summary><h3>KRX 업종 지수</h3><span class="hint">공식 업종 분류(시장 전 종목) · 눌러서 펼치기</span></summary><p class="hint">${nmK} 업종 지수의 기간 등락률입니다. 열 제목을 누르면 그 기간으로 정렬합니다.</p>
  ${SEC.length?`<div class="scroll"><table class="ftbl"><thead><tr><th>업종</th><th></th>${[['w1','1주'],['m1','1개월'],['m3','3개월']].map(([k,l])=>`<th><button type="button" class="lnk" data-ms="${k}">${l}${F.sp===k?' ▼':''}</button></th>`).join('')}</tr></thead><tbody>${SEC.map(r=>{const v=r[{w1:1,m1:2,m3:3}[F.sp]]||0;return`<tr><td>${esc(r[0])}</td><td><span class="secbar" style="width:${Math.round(Math.abs(v)/smax*60)}px;background:${v>=0?'var(--up)':'var(--dn)'}"></span></td><td>${pc(r[1])}</td><td>${pc(r[2])}</td><td>${pc(r[3])}</td></tr>`}).join('')}</tbody></table></div>`:'<p class="hint">업종 지수 데이터를 받지 못했습니다.</p>'}</details>`;
 cgBind(cgMake('mac',m,{dates:I.d.slice(),o:I.o?I.o.slice():c.map(()=>null),h:(I.h||c).slice(),l:(I.l||c).slice(),c:c.slice(),v:I.a?I.a.slice():c.map(()=>null)},{tf:'d',MAW:[20,60,120],per:show,ind:mxInd,pre:'mx',idx:1,volL:'거래대금',ttl:nmK+' 지수',sig:0}));
 if(V){const n=V.d.length,k60=Math.min(60,n),ser=[{v:V.fo.slice(-k60),c:'var(--fo)'},{v:V.ins.slice(-k60),c:'var(--in)'}];if(V.ind)ser.push({v:V.ind.slice(-k60),c:'var(--mute)'});
  svgChart($('mxInv'),(W,Hh)=>barSvg(W,Hh,V.d.slice(-k60),ser));
  const kN=Math.min(show,n),cum=a=>{let s=0;return a.slice(-kN).map(v=>(s+=(v||0)))},cs=[{v:cum(V.fo),c:'var(--fo)',w:1.8,end:1},{v:cum(V.ins),c:'var(--in)',w:1.8,end:1}];if(V.ind)cs.push({v:cum(V.ind),c:'var(--mute)',w:1.6,end:1});
  svgChart($('mxCum'),(W,Hh)=>lineSvg(W,Hh,V.d.slice(-kN),cs,{zero:1}))}
 if(B){svgChart($('mxA20'),(W,Hh)=>lineSvg(W,Hh,bs(B.d),[{v:bs(B.a20),c:'var(--ink)',w:1.6,end:1}],{lo:0,hi:100,hl:[{v:80,t:'80',c:'var(--up)'},{v:20,t:'20',c:'var(--dn)'}]}));
  svgChart($('mxAdl'),(W,Hh)=>lineSvg(W,Hh,bs(B.d),[{v:bs(adl),c:'var(--ink)',w:1.6,end:1}],{}));
  const h60=Math.min(60,B.d.length);svgChart($('mxHl'),(W,Hh)=>barSvg(W,Hh,B.d.slice(-h60),[{v:B.nh.slice(-h60),c:'var(--up)'},{v:B.nl.slice(-h60).map(x=>x===null?null:-x),c:'var(--dn)'}]))}
}
$('macBody').addEventListener('click',e=>{
 const th=e.target.closest('[data-th]');if(th){if(th.dataset.th==='reset'){S.themes=null;S.mk.edit=1;save();renderMac();return}
  const lines=$('thBox').value.split('\n').map(x=>x.trim()).filter(Boolean),out=[];for(const ln of lines){const i=ln.indexOf(':');if(i<1)continue;const n=ln.slice(0,i).trim(),s=ln.slice(i+1).split(',').map(x=>x.trim()).filter(Boolean).join(',');if(n&&s)out.push([n,s])}
  if(!out.length){$('thMsg').textContent='저장할 테마가 없습니다. 형식을 확인해 주세요.';return}S.themes=out;S.mk.edit=0;save();renderMac();return}
 const fc=e.target.closest('tr[data-fc]');if(fc&&e.target.closest('#macBody .thm')){openAna(fc.dataset.fc);return}
 const to=e.target.closest('[data-to]');if(to){S.mk.open=S.mk.open===to.dataset.to?null:to.dataset.to;save();renderMac();return}
 const tpb=e.target.closest('[data-tp]');if(tpb){S.mk.tp=tpb.dataset.tp;save();renderMac();return}
 const sm=e.target.closest('details.thed summary');if(sm){S.mk.edit=S.mk.edit?0:1;save();return}
 const sd=e.target.closest('details.secd>summary');if(sd){S.mk.secOpen=S.mk.secOpen?0:1;save();return}
 const b=e.target.closest('[data-mk],[data-mp],[data-mi],[data-ms]');if(!b)return;S.mk=S.mk||{};
 if(b.dataset.mk)S.mk.m=b.dataset.mk;else if(b.dataset.mp)S.mk.per=+b.dataset.mp;else if(b.dataset.ms)S.mk.sp=b.dataset.ms;else{const k=b.dataset.mi;S.mk.ind=mxInd();S.mk.ind[k]=S.mk.ind[k]?0:1}
 save();renderMac()});
/* ---------- 수급 ---------- */
const FCAP=50000; // 시가총액 5조(억원) 이상만
let FD=null;
function flowData(){
 if(FD&&FD.key===baseDay+DAILY.T0)return FD;
 const rows=[];
 for(const o of D){const cap=o['시가총액(억)'];if(!(cap>=FCAP)||o['우선주']===1||o['스팩']===1)continue;
  const s=series(o['종목코드']);if(!s)continue;
  const fo=s.fo.map(v=>v||0),ins=s.ins.map(v=>v||0),tot=fo.map((v,i)=>v+ins[i]);rows.push({o,cap,fo,ins,tot,cl:s.close,sr:s.sr||null,sb:s.sb||null})}
 FD={key:baseDay+DAILY.T0,rows,last:DAILY.fdates[DAILY.fdates.length-1]};return FD;
}
const fsum=(a,n)=>a.slice(-n).reduce((x,y)=>x+y,0);
function streakOf(a,b){let n=0;for(let i=a.length-1;i>=0;i--){if(a[i]>0&&(!b||b[i]>0))n++;else break}return n}
const WHO={fo:'외국인',ins:'기관',tot:'외국인+기관'};
function fBtns(key,opts){const cur=S.flow[key];return`<span class="grp">${opts.map(([v,l])=>`<button type="button" data-fk="${key}" data-fv="${v}" aria-pressed="${String(cur)===String(v)}">${l}</button>`).join('')}</span>`}
function fName(o){return`<td class="fn"><div>${candle(o,22)}<span><b>${esc(o['종목명'])}</b><small>${esc(o['종목코드'])}</small></span></div></td>`}
const fEok=v=>`<span class="${v>0?'up':v<0?'dn':''}">${v>0?'+':''}${eok(v)}</span>`;
const fPct=v=>fin(v)?`${v>0?'+':''}${nf(v,2)}%`:'–';
function renderFlow(){
 const body=$('flowBody');if(!body)return;
 if(!DAILY){body.innerHTML=`<p class="hint">수급 탭은 PC에 설치한 검색기에서 볼 수 있습니다.</p>`;return}
 if(!DQ){body.innerHTML='<p class="hint">일별 데이터를 푸는 중입니다…</p>';return}
 S.flow=Object.assign({who:'tot',per:5,unit:'amt',dir:'buy',sw:'fo',tw:'tot',mkt:''},S.flow||{});const F=S.flow;if(![1,5,20,60,120].includes(+F.per))F.per=60;
 const fd=flowData(),last=fd.last,rows=fd.rows.filter(r=>!F.mkt||r.o['시장']===F.mkt),nK=fd.rows.filter(r=>r.o['시장']==='KOSPI').length,nQ=fd.rows.filter(r=>r.o['시장']==='KOSDAQ').length,d=x=>String(x).replace(/\d{4}(\d{2})(\d{2})/,'$1.$2');
 // 등락률은 수급과 같은 기간(확정된 마지막 날 기준 k영업일)으로 맞춘다
 const ch=(r,k)=>{const c=r.cl,i=DAILY.T0-1,x=c[i],y=c[i-Math.max(1,k)],v=x&&y?(x/y-1)*100:null;return`<span class="${v>0?'up':v<0?'dn':''}">${v!==null?(v>0?'+':'')+nf(v,2)+'%':'–'}</span>`};
 // 1. 순매수 상위
 const r1=rows.map(r=>{const v=fsum(r[F.who],F.per);return{...r,v,p:v/r.cap*100}}).filter(r=>F.dir==='buy'?r.v>0:r.v<0)
  .sort((a,b)=>{const k=F.unit==='amt'?'v':'p';return F.dir==='buy'?b[k]-a[k]:a[k]-b[k]}).slice(0,20);
 const t1=r1.length?`<div class="scroll"><table class="ftbl"><thead><tr><th>#</th><th>종목</th><th>${F.per}일 순${F.dir==='buy'?'매수':'매도'}</th><th>시총 대비</th><th>${F.per}일 등락</th></tr></thead><tbody>${r1.map((r,i)=>`<tr data-fc="${r.o['종목코드']}"><td class="rk">${i+1}</td>${fName(r.o)}<td>${fEok(r.v)}</td><td>${fPct(r.p)}</td><td>${ch(r,F.per)}</td></tr>`).join('')}</tbody></table></div>`:'<p class="hint">해당 종목이 없습니다.</p>';
 // 2. 연속 순매수
 const r2=rows.map(r=>{const a=r[F.sw],n=streakOf(a);return{...r,n,v:fsum(a,n)}}).filter(r=>r.n>=3).sort((a,b)=>b.n-a.n||b.v-a.v).slice(0,20);
 const t2=r2.length?`<div class="scroll"><table class="ftbl"><thead><tr><th>#</th><th>종목</th><th>연속 매수</th><th>그동안 누적</th><th>시총 대비</th><th>연속 기간 등락</th></tr></thead><tbody>${r2.map((r,i)=>`<tr data-fc="${r.o['종목코드']}"><td class="rk">${i+1}</td>${fName(r.o)}<td><b>${r.n}일</b></td><td>${fEok(r.v)}</td><td>${fPct(r.v/r.cap*100)}</td><td>${ch(r,r.n)}</td></tr>`).join('')}</tbody></table></div>`:'<p class="hint">3일 이상 연속으로 산 종목이 없습니다.</p>';
 // 3. 수급 전환: 직전 20일 순매도 → 최근 5일 중 3일 이상 매수, 5일 합계 순매수
 const r3=rows.map(r=>{const a=r[F.tw],pre=a.slice(-25,-5).reduce((x,y)=>x+y,0),rec=fsum(a,5),bd=a.slice(-5).filter(v=>v>0).length;return{...r,pre,rec,bd}})
  .filter(r=>r.pre<0&&r.rec>0&&r.bd>=3).sort((a,b)=>b.rec/b.cap-a.rec/a.cap).slice(0,20);
 const t3=r3.length?`<div class="scroll"><table class="ftbl"><thead><tr><th>#</th><th>종목</th><th>직전 20일</th><th>최근 5일</th><th>5일 중 매수일</th><th>5일 시총 대비</th><th>5일 등락</th></tr></thead><tbody>${r3.map((r,i)=>`<tr data-fc="${r.o['종목코드']}"><td class="rk">${i+1}</td>${fName(r.o)}<td>${fEok(r.pre)}</td><td>${fEok(r.rec)}</td><td>${r.bd}일</td><td>${fPct(r.rec/r.cap*100)}</td><td>${ch(r,5)}</td></tr>`).join('')}</tbody></table></div>`:'<p class="hint">조건에 맞는 전환 종목이 없습니다.</p>';
 // 4. 동시 매수
 const r4=rows.map(r=>{const n=streakOf(r.fo,r.ins);return{...r,n,f:fsum(r.fo,Math.max(n,1)),i:fsum(r.ins,Math.max(n,1))}}).filter(r=>r.n>=1).sort((a,b)=>b.n-a.n||(b.f+b.i)-(a.f+a.i)).slice(0,20);
 const t4=r4.length?`<div class="scroll"><table class="ftbl"><thead><tr><th>#</th><th>종목</th><th>함께 산 날</th><th>외국인</th><th>기관</th><th>시총 대비</th><th>함께 산 기간 등락</th></tr></thead><tbody>${r4.map((r,i)=>`<tr data-fc="${r.o['종목코드']}"><td class="rk">${i+1}</td>${fName(r.o)}<td><b>${r.n}일 연속</b></td><td>${fEok(r.f)}</td><td>${fEok(r.i)}</td><td>${fPct((r.f+r.i)/r.cap*100)}</td><td>${ch(r,r.n)}</td></tr>`).join('')}</tbody></table></div>`:'<p class="hint">마지막 날 외국인과 기관이 함께 산 종목이 없습니다.</p>';
 // 5. 공매도
 const lastI=a=>{if(!a)return-1;for(let i=a.length-1;i>=0;i--)if(a[i]!==null)return i;return-1};
 const sh=rows.filter(r=>r.sr&&r.sr.some(v=>v!==null)),r5=sh.map(r=>{const i=lastI(r.sr),pr=r.sr.slice(Math.max(0,i-20),i).filter(v=>v!==null),av=pr.length?pr.reduce((a,b)=>a+b,0)/pr.length:null;return{...r,i,now:r.sr[i],av,x:av?r.sr[i]/av:null}})
  .filter(r=>r.now>=5&&r.x>=1.5).sort((a,b)=>b.x-a.x).slice(0,20);
 const r6=sh.map(r=>{const i=lastI(r.sb),n0=i>=20?r.sb[i-20]:null,n1=i>=0?r.sb[i]:null;return{...r,i,n0,n1,c:n0>0&&n1!==null?(n1/n0-1)*100:null}}).filter(r=>r.c!==null&&r.n0>=0.3&&r.c<=-25).sort((a,b)=>a.c-b.c).slice(0,20);
 const r7=sh.map(r=>{const i=lastI(r.sb);return{...r,i,n1:i>=0?r.sb[i]:null,c:i>=20&&r.sb[i-20]>0?(r.sb[i]/r.sb[i-20]-1)*100:null}}).filter(r=>r.n1!==null).sort((a,b)=>b.n1-a.n1).slice(0,20);
 const pp=v=>v===null||v===undefined?'–':nf(v,2)+'%',cc=v=>v===null?'–':`<span class="${v>0?'dn':v<0?'up':''}">${v>0?'+':''}${nf(v,0)}%</span>`;
 const t5=r5.length?`<div class="scroll"><table class="ftbl"><thead><tr><th>#</th><th>종목</th><th>최근 비중</th><th>20일 평균</th><th>배수</th><th>5일 등락</th></tr></thead><tbody>${r5.map((r,i)=>`<tr data-fc="${r.o['종목코드']}"><td class="rk">${i+1}</td>${fName(r.o)}<td><b>${pp(r.now)}</b></td><td>${pp(r.av)}</td><td>${nf(r.x,1)}배</td><td>${ch(r,5)}</td></tr>`).join('')}</tbody></table></div>`:'<p class="hint">평소보다 공매도가 크게 늘어난 종목이 없습니다.</p>';
 const t6=r6.length?`<div class="scroll"><table class="ftbl"><thead><tr><th>#</th><th>종목</th><th>20일 전 잔고</th><th>최근 잔고</th><th>변화</th><th>20일 등락</th></tr></thead><tbody>${r6.map((r,i)=>`<tr data-fc="${r.o['종목코드']}"><td class="rk">${i+1}</td>${fName(r.o)}<td>${pp(r.n0)}</td><td>${pp(r.n1)}</td><td>${cc(r.c)}</td><td>${ch(r,20)}</td></tr>`).join('')}</tbody></table></div>`:'<p class="hint">공매도 잔고가 크게 줄어든 종목이 없습니다.</p>';
 const t7=r7.length?`<div class="scroll"><table class="ftbl"><thead><tr><th>#</th><th>종목</th><th>잔고(상장주식 대비)</th><th>잔고 금액</th><th>20일 변화</th><th>20일 등락</th></tr></thead><tbody>${r7.map((r,i)=>`<tr data-fc="${r.o['종목코드']}"><td class="rk">${i+1}</td>${fName(r.o)}<td><b>${pp(r.n1)}</b></td><td>${fin(r.o['공매도잔고(억)'])?fEok(r.o['공매도잔고(억)']):'–'}</td><td>${cc(r.c)}</td><td>${ch(r,20)}</td></tr>`).join('')}</tbody></table></div>`:'';
 const shDay=DAILY.sh?`공매도 거래 ${d(DAILY.sh.lt)} · 잔고 ${d(DAILY.sh.lb)}까지`:'';
 const shSec=sh.length?`<div class="fsec"><h3>공매도 비중 급증</h3><p>마지막 날 공매도 비중(거래대금 대비)이 5% 이상이면서 직전 20일 평균의 1.5배 이상인 종목입니다. 하락에 거는 매도가 갑자기 몰렸다는 뜻입니다. ${shDay}</p>${t5}</div>
 <div class="fsec"><h3>공매도 잔고 급감(숏커버링 가능성)</h3><p>20일 전 공매도 잔고가 상장주식의 0.3% 이상이었는데 25% 넘게 줄어든 종목입니다. 빌린 주식을 되사는 매수(숏커버링)가 주가를 밀어 올리기도 합니다. 잔고는 보고 의무분만 잡히고 이틀쯤 늦게 공개됩니다.</p>${t6}</div>
 <div class="fsec"><h3>공매도 잔고 상위</h3><p>상장주식 대비 공매도 잔고가 많은 종목입니다. 잔고가 많을수록 하락에 건 물량이 크고, 반대로 급반등 때 숏커버링 물량도 큽니다.</p>${t7}</div>`:'';
 body.innerHTML=`<div class="fctl">${fBtns('mkt',[['','전체 '+fd.rows.length],['KOSPI','코스피 '+nK],['KOSDAQ','코스닥 '+nQ]])}</div>
 <p class="hint">${d(last)}까지 확정된 수급 기준 · 시가총액 5조 이상 ${F.mkt==='KOSPI'?'코스피 ':F.mkt==='KOSDAQ'?'코스닥 ':''}${rows.length}종목(우선주·스팩 제외) · 금액 단위 억원. 장중 수급은 저녁 8시 30분 수집 뒤 반영됩니다.</p>
 <div class="fsec"><h3>순매수 상위</h3><p>정한 기간 동안 가장 많이 사들인(판) 종목입니다. '시총 대비'는 회사 크기에 비해 얼마나 샀는지입니다.</p>
  <div class="fctl">${fBtns('who',[['fo','외국인'],['ins','기관'],['tot','합계']])}${fBtns('per',[[1,'1일'],[5,'5일'],[20,'20일'],[60,'60일'],[120,'120일']])}${fBtns('dir',[['buy','순매수'],['sell','순매도']])}${fBtns('unit',[['amt','금액순'],['pct','시총 대비순']])}</div>${t1}</div>
 <div class="fsec"><h3>연속 순매수</h3><p>${d(last)}까지 하루도 빠지지 않고 연속으로 산 날 수(3일 이상)입니다.</p>
  <div class="fctl">${fBtns('sw',[['fo','외국인'],['ins','기관']])}</div>${t2}</div>
 <div class="fsec"><h3>수급 전환</h3><p>그전 20일 동안은 팔다가, 최근 5일 중 3일 이상 사서 5일 합계가 순매수로 돌아선 종목입니다.</p>
  <div class="fctl">${fBtns('tw',[['fo','외국인'],['ins','기관'],['tot','합계']])}</div>${t3}</div>
 <div class="fsec"><h3>외국인·기관 동시 매수</h3><p>${d(last)} 기준으로 외국인과 기관이 같은 날 함께 산 날이 며칠 연속인지입니다. 금액은 그 기간 합계입니다.</p>${t4}</div>${shSec}`;
}
function renderMkt(){
 const box=$('mkt'),M=ASOF&&typeof ASOF==='object'?ASOF.mkt:null;if(!box)return;
 if(!M||isSample){box.hidden=true;return}
 const ch=c=>c===null||c===undefined?'':`<i class="${c>0?'up':c<0?'dn':''}">${c>0?'▲':c<0?'▼':''}${nf(Math.abs(c),2)}%</i>`,parts=[];
 const rg=curRegime();
 if(M.kospi)parts.push(`<span title="코스피 지수 · ${esc(M.kospi.when)} 기준${rg?`\n코스피가 60일 이동평균 ${rg>0?'위':'아래'}에 있습니다.`:''}">코스피 <b>${nf(M.kospi.v,2)}</b>${ch(M.kospi.c)}${rg?`<i class="reg ${rg>0?'up':'dn'}">· ${rg>0?'상승 국면':'하락 국면'}</i>`:''}</span>`);
 if(M.night)parts.push(`<span title="코스피200 선물 야간(18:00~다음날 06:00) · ${esc(M.night.nm)}\n${esc(M.night.when)}\n등락은 그 야간장 직전 주간 종가 대비입니다.\nKRX는 야간 시세를 장이 끝난 뒤 올려서, 매일 아침 6시 10분에 지난밤 마감 값으로 바뀝니다."><span class="lbl-k">K200 </span>야간선물 <b>${nf(M.night.v,2)}</b>${ch(M.night.c)}${M.night.night?`<i class="reg">· ${esc(M.night.night)} 밤</i>`:''}</span>`);
 else parts.push(`<span><span class="lbl-k">K200 </span>야간선물 <a href="http://data.krx.co.kr/contents/MDC/MDI/mdiLoader/index.cmd?menuId=MDC0201050101" target="_blank" rel="noopener" title="KRX 정보데이터시스템 → 파생상품 전종목 시세에서 시장구분 '야간'을 고르면 보입니다(로그인 필요).">KRX에서 보기</a></span>`);
 box.innerHTML=parts.join('');box.hidden=false;
}
function renderStat(){
 const el=$('srcLine'),d=x=>String(x).replace(/(\d{4})(\d{2})(\d{2})/,'$1.$2.$3');
 const local=!!EMB&&!isSample;
 $('refreshBtn').hidden=!EMB||PUBLIC;$('csvBtn').hidden=!!EMB;if($('csvLink'))$('csvLink').hidden=!EMB;
 if($('verNote'))$('verNote').textContent=VER?`검색기 v${VER}.`:'';
 if($('pubNote')&&PUB&&!PUBLIC){const n=$('pubNote');const dl=PUB.exp?Math.ceil((new Date(PUB.exp.slice(0,10))-new Date())/864e5):null;
 n.innerHTML=PUB.ok?`휴대폰 주소: <a href="${esc(PUB.url)}" target="_blank" rel="noopener">${esc(PUB.url)}</a> (${esc(PUB.t)} 올림)`+(dl!==null&&dl<=14?` <b class="up">GitHub 토큰이 ${dl>0?dl+'일 뒤':'곧'} 만료됩니다. 새 토큰을 만들어 휴대폰 보기 설정을 다시 실행하세요.</b>`:''):`<b class="up">휴대폰용 업로드 실패(${esc(PUB.t)}): ${esc(PUB.m)}</b> 토큰이 만료됐다면 시작 메뉴 &gt; 주식검색기 &gt; 휴대폰 보기 설정을 다시 실행하세요.`}
 if(isSample){el.textContent='가상 종목으로 만든 샘플 데이터';el.title='';el.dataset.s='';return}
 const info=`${srcName} · 기준일 ${d(baseDay)} · ${nf(D.length,0)}종목${VER?' · v'+VER:''}`;
 if(!local||!ASOF||typeof ASOF!=='object'){el.textContent=`기준일 ${d(baseDay)}`;el.title=info;el.dataset.s='';return}
 const map={'장중':[`장중 · ${ASOF.t.slice(-5)} 기준`,'장중에 받은 값이라 거래량 배율과 외국인·기관 수급은 아직 덜 쌓였습니다.'],
  '마감후':[`장 마감 · ${ASOF.t.slice(-5)} 기준`,'시간외 거래와 그날 수급은 저녁 8시 30분 수집 때 확정됩니다.'],
  '확정':[`${d(baseDay).slice(5)} 확정`,'하루치 데이터가 모두 반영된 값입니다.']};
 const[txt,tip]=map[ASOF.s]||[ASOF.t,''];
 el.textContent=txt;el.dataset.s=ASOF.s;el.title=`${tip}\n${ASOF.t} 수집 · ${info}`;el.classList.remove('warn');
 const now=new Date(),yr=now.getFullYear(),key=x=>{const[m,dh]=x.split('.'),[dd2,hm]=dh.split(' ');return(+m)*1e6+(+dd2)*1e4+(+(hm||'0:0').replace(':',''))};
 if(FAIL&&FAIL.t&&key(FAIL.t)>key(ASOF.t)){el.textContent=`수집 실패 · ${FAIL.t}`;el.classList.add('warn');el.title=`${FAIL.t}에 데이터를 받지 못했습니다. 지금 화면은 ${ASOF.t}에 받은 데이터입니다.\n원인: ${FAIL.m}\n[새로 받기]를 눌러 다시 받아 보고, 계속 실패하면 설치 폴더의 자동수집_기록.txt를 확인하세요.`;return}
 const gh=ASOF.by==='gh',miss=missedRuns(ASOF.t,now,gh);
 if(miss>=3){el.textContent=`${txt} · 수집 ${miss}회 빠짐`;el.classList.add('warn');el.title=`${ASOF.t} 이후 예정된 자동 수집이 ${miss}번 빠졌습니다. ${gh?'GitHub 자동 실행이 늦어지거나 멈췄을 수 있습니다(GitHub은 실패하면 가입 메일로도 알려 줍니다). PC에서 자가 진단을 실행해 보세요':'수집하는 PC(또는 클라우드 서버)가 꺼져 있었을 수 있습니다. PC에서 [새로 받기]를 눌러 보거나 자가 진단을 실행해 보세요'}(휴일에도 자동 수집은 돌아가므로 휴장일 때문에 뜨지는 않습니다).\n`+el.title}
}
/* 마지막 수집 시각 이후 예정돼 있던 자동 수집이 몇 번 지나갔는지. PC: 평일 7:30, 9:10, 9:30~15:00 30분마다, 15:40, 20:30.
   GitHub 자동 실행(gh): 7:27, 9:07~15:07 30분마다, 15:43, 20:33이고 몇십 분 늦는 일이 흔해 50분까지는 기다린다. */
function missedRuns(t,now,gh){
 const m=/^(\d{2})\.(\d{2}) (\d{2}):(\d{2})$/.exec(String(t||''));if(!m)return 0;
 let c=new Date(now.getFullYear(),+m[1]-1,+m[2],+m[3],+m[4]);if(c>now)c.setFullYear(c.getFullYear()-1);
 const times=gh?[727]:[730,910];if(gh){for(let h=9;h<=15;h++)for(const mi of [7,37]){const x=h*100+mi;if(x<=1507)times.push(x)}times.push(1543,2033)}else{for(let h=9;h<=15;h++)for(let mi=0;mi<60;mi+=30){const x=h*100+mi;if(x>=930&&x<=1500)times.push(x)}times.push(1540,2030)}
 let n=0;const from=c.getTime()+15*60000,to=now.getTime()-(gh?50:20)*60000;if(to<=from)return 0;
 for(let d=new Date(c.getFullYear(),c.getMonth(),c.getDate());d.getTime()<=to;d.setDate(d.getDate()+1)){if(d.getDay()===0||d.getDay()===6)continue;
  for(const x of times){const tm=new Date(d.getFullYear(),d.getMonth(),d.getDate(),Math.floor(x/100),x%100).getTime();if(tm>from&&tm<to)n++}}
 return n;
}
let SUG=/*__SUGGEST__*/null,PERF=/*__PERF__*/null;
function rangeOf(c){const t=condTxt(c),l=FM[c.k].l;return t.startsWith(l)?t.slice(l.length).trim():t}
function renderSug(){
 const box=$('sugBox');if(!box)return;
 const items=SUG&&SUG.items?SUG.items.filter(it=>!(S.sugDone||{})[SUG.month+':'+it.id]):[];
 if(!items.length){box.innerHTML='';return}
 const d=x=>String(x).replace(/(\d{4})(\d{2})(\d{2})/,'$1.$2.$3'),pc=v=>v===null||v===undefined?'–':nf(v,1)+'%',px=v=>v===null||v===undefined?'–':(v>0?'+':'')+nf(v,2)+'%';
 box.innerHTML=`<div class="sug"><div class="sugh"><b>이번 달 추천값이 ${items.length}개 있습니다</b><span>${SUG.folds?`최근 2년(${d(SUG.train[0])}~${d(SUG.train[1])})에서 찾은 값입니다. 같은 방법을 ${d(SUG.test[0])}~${d(SUG.test[1])} 사이 6개월 구간 ${SUG.folds}번에 미리 시험해(앞 2년에서 찾고 다음 6개월에서 확인) 3분의 2 이상 나아졌고, 추천값도 6개월 구간 3분의 2 이상에서 기존보다 나았으며, 최악의 시점이 크게 나빠지지 않은 경우만 보여 드립니다.`:`${d(SUG.train[0])}~${d(SUG.train[1])}에서 찾고 ${d(SUG.test[0])}~${d(SUG.test[1])}에서 다시 확인해, 두 기간 모두 코스피를 이긴 비율이 나아진 값만 보여 드립니다.`}</span></div>`
  +items.map(it=>{const oc=toConds(it.old),nc=toConds(it.new);
   const ch=nc.map((c,i)=>{const o=oc.find(x=>x.k===c.k);return o&&rangeOf(o)!==rangeOf(c)?`<li>${esc(FM[c.k].l.replace(/\(.*\)/,''))}: ${esc(rangeOf(o))} → <b>${esc(rangeOf(c))}</b></li>`:''}).join('');
   return`<div class="sugi"><div class="sugt"><b>${esc(it.n)}</b><span>${it.folds?`미리 시험한 ${it.folds}번 중 ${it.wins}번 나아짐 · `:''}확인 기간 코스피를 이긴 비율 ${pc(it.old_test.beat)} → <b>${pc(it.new_test.beat)}</b> · ${it.new_test.r!==undefined?`20일 평균 수익률 ${px(it.old_test.r)} → <b>${px(it.new_test.r)}</b> (같은 기간 코스피 ${px(it.new_test.k)})`:`코스피 대비 ${px(it.old_test.ex)} → <b>${px(it.new_test.ex)}</b>`}</span></div><ul>${ch}</ul><div class="sugb"><button class="btn dark" type="button" data-sg="apply" data-id="${it.id}">적용</button><button class="btn" type="button" data-sg="skip" data-id="${it.id}">무시</button></div></div>`}).join('')+'</div>';
}
$('sugBox').addEventListener('click',e=>{const b=e.target.closest('[data-sg]');if(!b)return;const it=SUG.items.find(x=>x.id===b.dataset.id);if(!it)return;
 S.sugDone=S.sugDone||{};S.sugDone[SUG.month+':'+it.id]=b.dataset.sg==='apply'?'applied':'ignored';
 if(b.dataset.sg==='apply'){const p=P.find(x=>x.id===it.id);S.custom=S.custom||{};S.custom[it.id]={c:it.new,w:{...p.w}};if(typeof recalcPreset==='function')recalcPreset(it.id);applyPreset(it.id);full();if(typeof drawPerf==='function')drawPerf()}
 save();renderSug()});
function showWait(msg,poll){const w=$('waitBar');w.hidden=false;w.textContent=msg;if(poll)setTimeout(()=>location.reload(),poll)}
$('refreshBtn').addEventListener('click',()=>{try{sessionStorage.setItem('krxWait',JSON.stringify({t:ASOF&&ASOF.t,since:Date.now()}))}catch(e){}
 location.href='stockscreener://refresh';showWait('최신 데이터를 받는 중입니다(1~2분). 브라우저가 \'주식검색기\'를 열지 물으면 [열기]를 눌러 주세요. 끝나면 이 화면이 저절로 새로 고쳐집니다.',45000)});
{let w=null;try{w=JSON.parse(sessionStorage.getItem('krxWait')||'null')}catch(e){}
 if(w){if(ASOF&&ASOF.t!==w.t){sessionStorage.removeItem('krxWait');showWait('새 데이터로 바꿨습니다.');setTimeout(()=>{$('waitBar').hidden=true},5000)}
  else if(Date.now()-w.since<8*60000)showWait('최신 데이터를 받는 중입니다. 끝나면 저절로 새로 고쳐집니다.',20000);
  else{sessionStorage.removeItem('krxWait');showWait('새로 받기가 시작되지 않은 것 같습니다. 바탕화면의 \'추천 종목 새로 받기\'를 이용해 주세요.');setTimeout(()=>{$('waitBar').hidden=true},10000)}}}
/* ---------- 암호 잠금(인터넷용) ---------- */
let LKEY=null;
const b64buf=s=>{const b=atob(s),u=new Uint8Array(b.length);for(let i=0;i<b.length;i++)u[i]=b.charCodeAt(i);return u.buffer};
async function lkOpen(key,data){  // 잠긴 데이터(base64 글자 또는 ArrayBuffer) → 원문 글자. iv 12바이트 + AES-GCM 암호문(gzip)
 const buf=typeof data==='string'?b64buf(data):data,u=new Uint8Array(buf);
 const plain=await crypto.subtle.decrypt({name:'AES-GCM',iv:u.slice(0,12)},key,u.slice(12));
 return new Response(new Blob([plain]).stream().pipeThrough(new DecompressionStream('gzip'))).text()}
async function lkDerive(pw){const salt=Uint8Array.from(LK.salt.match(/../g),x=>parseInt(x,16));
 const base=await crypto.subtle.importKey('raw',new TextEncoder().encode(pw),'PBKDF2',false,['deriveKey']);
 return crypto.subtle.deriveKey({name:'PBKDF2',salt,iterations:LK.iter||300000,hash:'SHA-256'},base,{name:'AES-GCM',length:256},true,['decrypt'])}
async function lkSaved(){try{const s=JSON.parse(localStorage.getItem('krxKey')||'null');if(!s||s.salt!==LK.salt)return null;return await crypto.subtle.importKey('raw',b64buf(s.k),{name:'AES-GCM'},true,['decrypt'])}catch(e){return null}}
async function lkStore(key){try{const raw=await crypto.subtle.exportKey('raw',key);localStorage.setItem('krxKey',JSON.stringify({salt:LK.salt,k:btoa(String.fromCharCode(...new Uint8Array(raw)))}))}catch(e){}}
function lkAsk(){return new Promise(res=>{const d=document.createElement('div');d.className='lock';d.innerHTML=`<form class="lockbox"><h2>암호</h2><p>이 페이지의 데이터는 암호로 잠겨 있습니다. PC의 '휴대폰 암호 설정'에서 정한 암호를 넣으세요. 이 휴대폰에서는 한 번만 묻습니다.</p><input type="password" autocomplete="current-password" autofocus placeholder="암호"><button type="submit">열기</button><p class="err" hidden>암호가 틀렸습니다.</p></form>`;
 document.body.appendChild(d);const f=d.querySelector('form'),inp=f.querySelector('input'),err=f.querySelector('.err'),btn=f.querySelector('button');
 f.addEventListener('submit',async e=>{e.preventDefault();btn.disabled=true;btn.textContent='확인 중…';err.hidden=true;
  try{const key=await lkDerive(inp.value);await lkOpen(key,EMB);await lkStore(key);d.remove();res(key)}
  catch(x){err.hidden=false;btn.disabled=false;btn.textContent='열기';inp.select()}});setTimeout(()=>inp.focus(),50)})}
async function lkUnlock(){if(!LK||!EMB)return;if(!crypto.subtle){document.body.innerHTML='<p style="padding:20px">이 브라우저에서는 잠긴 페이지를 열 수 없습니다(https와 최신 브라우저 필요).</p>';throw new Error('no subtle')}
 let key=await lkSaved();if(key){try{EMB=await lkOpen(key,EMB)}catch(e){key=null}}
 if(!key){key=await lkAsk();EMB=await lkOpen(key,EMB)}
 LKEY=key;if(typeof PERF==='string')PERF=JSON.parse(await lkOpen(key,PERF));if(typeof SUG==='string')SUG=JSON.parse(await lkOpen(key,SUG))}
(async()=>{try{await lkUnlock()}catch(e){console.error(e);return}
const H0=location.hash.slice(1);let GO_ORDER=false;
if(H0==='order'){S.view='one';GO_ORDER=true}else if(['one','scr','ana','flow','mac','watch'].includes(H0))S.view=H0;
if(H0){try{history.replaceState(null,'',location.pathname+location.search)}catch(e){}}
document.body.classList.toggle('condOpen',!!S.condOpen);
renderStatic();if(EMB){try{loadText(EMB,EMB_NAME)}catch(e){useSample()}}else useSample();renderPicker();full();renderSug();document.body.dataset.view=S.view||'one';setTabs(S.view||'one');try{history.replaceState({v:S.view||'one'},'')}catch(e){}if(GO_ORDER)setTimeout(goOrder,300);if(S.view==='ana')renderAna();if(S.view==='flow')renderFlow();if(S.view==='mac')renderMac();if(S.view==='watch')renderWatch();if(!EXT){initDaily();initPerf();initRecent()}else needExt(S.view||'one');
})();
{const t=document.getElementById('autoRl');if(EMB){$('autoRlRow').hidden=false;t.checked=S.autoReload!==false;t.addEventListener('change',()=>{S.autoReload=t.checked;save()})}}
let lastAct=Date.now();['input','keydown','pointerdown','wheel','scroll','touchstart'].forEach(ev=>addEventListener(ev,()=>{lastAct=Date.now()},{passive:true}));
/* 알림 띠(예: 오라클 서버 확보). 닫으면 같은 알림은 이 기기에서 다시 뜨지 않는다 */
if(NOTICE&&NOTICE.m){let off='';try{off=localStorage.getItem('krxNoticeOff')||''}catch(e){}
 if(off!==String(NOTICE.id)){const d=document.createElement('div');d.className='notice';d.setAttribute('role','status');
  d.innerHTML=`<span>${esc(NOTICE.m)}</span><button type="button" aria-label="알림 닫기">×</button>`;
  d.querySelector('button').addEventListener('click',()=>{d.remove();try{localStorage.setItem('krxNoticeOff',String(NOTICE.id))}catch(e){}});
  document.body.prepend(d)}}
if(PUBLIC){document.body.classList.add('pub');
 /* 인터넷용: 1분마다 파일이 바뀌었는지만 가볍게 확인하고, 바뀌었을 때만 새로 받는다(휴대폰 데이터 절약) */
 const tag=async()=>{try{const r=await fetch(location.href,{method:'HEAD',cache:'no-store'});return r.headers.get('etag')||r.headers.get('last-modified')}catch(e){return null}};
 let first=null;tag().then(v=>{first=v});
 setInterval(async()=>{if(S.autoReload===false||document.hidden)return;const a=document.activeElement;if(a&&['INPUT','SELECT','TEXTAREA'].includes(a.tagName))return;if(Date.now()-lastAct<120000)return;
  const v=await tag();if(first&&v&&v!==first){try{sessionStorage.setItem('krxScroll',String(scrollY))}catch(e){}location.reload()}},60000)}
else if(EMB)setInterval(()=>{if(S.autoReload===false)return;const a=document.activeElement;if(a&&['INPUT','SELECT','TEXTAREA'].includes(a.tagName))return;if(Date.now()-lastAct<120000)return;try{sessionStorage.setItem('krxScroll',String(scrollY))}catch(e){}location.reload()},600000);
try{const y=+sessionStorage.getItem('krxScroll');if(y){sessionStorage.removeItem('krxScroll');setTimeout(()=>scrollTo(0,y),400)}}catch(e){}
}
</script>
</body>
</html>
'''


def pid_alive(pid):
    """그 번호의 프로그램이 아직 살아 있는지."""
    if pid <= 0:
        return False
    if sys.platform == "win32":
        import ctypes
        k = ctypes.windll.kernel32
        h = k.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
        if not h:
            return False
        code = ctypes.c_ulong()
        ok = k.GetExitCodeProcess(h, ctypes.byref(code))
        k.CloseHandle(h)
        return bool(ok) and code.value == 259  # STILL_ACTIVE
    try:
        os.kill(pid, 0)
        return True
    except OSError:
        return False


def lock_busy():
    """'수집 중' 표시가 있고, 그걸 남긴 프로그램이 실제로 살아 있으면 True. 강제 종료로 남은 표시는 지운다."""
    if not LOCK_FILE.exists():
        return False
    try:
        pid = int(LOCK_FILE.read_text(encoding="utf-8").strip() or 0)
    except (OSError, ValueError):
        pid = 0
    # Windows는 프로그램 번호가 금방 재사용돼 15분 안에 갱신된 표시만 믿는다. 서버(리눅스)는 첫 수집이 길 수 있어 3시간까지 본다
    fresh = time.time() - LOCK_FILE.stat().st_mtime < (900 if sys.platform == "win32" else 3 * 3600)
    if fresh and pid_alive(pid):
        return True
    try:
        LOCK_FILE.unlink()
        print("이전 수집이 중간에 끊기며 남긴 '수집 중' 표시를 정리했습니다.")
    except OSError:
        pass
    return False


def acquire_lock():
    """두 수집이 동시에 같은 파일을 쓰지 않도록 막는다. 자동 수집은 겹치면 건너뛰고, 직접 실행은 기다린다."""
    waited = False
    for i in range(1 if AUTO else 180):  # 직접 실행은 최대 15분 대기
        if lock_busy():
            if AUTO:
                return False
            if not waited:
                print("뒤에서 자동 수집이 진행 중입니다. 끝나면 바로 이어서 진행합니다(보통 1~5분)…")
                waited = True
            elif i % 12 == 0:
                print(f"  아직 기다리는 중입니다 ({i * 5 // 60}분 지남)")
            time.sleep(5)
            continue
        LOCK_FILE.write_text(str(os.getpid()), encoding="utf-8")
        return True
    return False


if __name__ == "__main__" and ACT:  # (GitHub 서버) 예약 실행
    _code = 1
    try:
        _code = actions_entry()
    except Exception as _e:
        import traceback
        traceback.print_exc()
        mark_failure(f"{type(_e).__name__}: {_e}")
    finally:
        actions_cleanup()
        try:
            LOCK_FILE.unlink()
        except OSError:
            pass
    sys.exit(_code)

if __name__ == "__main__" and LOGIN_NEW:
    try:
        login_setup_finish(*LOGIN_NEW)
    except Exception:
        import traceback
        traceback.print_exc()
        print("\n오류가 났습니다. 이 창을 캡처해 Claude에게 보내 주세요.")
    finally:
        _pause_win()
    sys.exit(0)

if __name__ == "__main__" and "--diagnose" in sys.argv:
    try:
        diagnose()
    finally:
        if sys.platform == "win32":
            input("\nEnter를 누르면 창이 닫힙니다.")
    sys.exit(0)

if __name__ == "__main__":
    if not acquire_lock():
        if AUTO:  # 겹친 자동 수집은 정상적인 건너뛰기라 오류(0x1)로 끝내지 않는다
            print("다른 수집이 진행 중이라 이번에는 건너뜁니다.")
            sys.exit(0)
        sys.exit("다른 수집이 15분 넘게 끝나지 않아 실행하지 못했습니다. 잠시 뒤 다시 실행하세요.")
    try:
        main()
        if AUTO:
            notify_result(True)
    except SystemExit as e:
        if AUTO and e.code not in (0, None):
            notify_result(False, e.code)
        raise
    except Exception as e:
        mark_failure(f"{type(e).__name__}: {e}")
        if AUTO:
            notify_result(False, f"{type(e).__name__}: {e}")
        raise
    except KeyboardInterrupt:
        sys.exit("\n중단했습니다. 받은 시세는 krx_cache 폴더에 남아 있어 다음 실행 때 이어집니다.")
    finally:
        try:
            LOCK_FILE.unlink()
        except OSError:
            pass
