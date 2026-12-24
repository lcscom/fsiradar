#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""fsiradar Windows 원클릭 설정: Gmail 정보 저장 + 평일 자동 발송 예약 (setup_windows.bat 이 호출)"""
import getpass
import json
import os
import re
import subprocess
import sys

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE_DIR, "fsi_config.json")
RUN_BAT = os.path.join(BASE_DIR, "run_daily.bat")
TASK_NAME = "FSIRadar Daily"
KEYRING_SERVICE = "fsiradar"
EMAIL_RE = re.compile(r"^[^@\s,]+@[^@\s,]+\.[^@\s,]+$")


# 예약 시각에 PC가 꺼져 있었으면 켜진 뒤 실행, 배터리에서도 실행, 2시간 넘으면 종료, 중복 실행 안 함.
# 값은 환경변수로 넘겨 경로의 공백·따옴표 문제를 피한다.
PS_REGISTER = r"""
$ErrorActionPreference = 'Stop'
$a = New-ScheduledTaskAction -Execute ('"' + $env:FSI_BAT + '"') -WorkingDirectory $env:FSI_DIR
$t = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At $env:FSI_TIME
$s = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Hours 2)
Register-ScheduledTask -TaskName $env:FSI_TASK -Action $a -Trigger $t -Settings $s -Force | Out-Null
"""


def register_task(when):
    """작업 스케줄러 등록. PowerShell이 막힌 PC에서는 schtasks로 대신한다. 반환: (성공, 안내문)"""
    env = dict(os.environ, FSI_BAT=RUN_BAT, FSI_DIR=BASE_DIR, FSI_TIME=when, FSI_TASK=TASK_NAME)
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-Command", PS_REGISTER], env=env, capture_output=True, timeout=60)
        if r.returncode == 0:
            return True, "PC가 꺼져 있었으면 켜고 로그인한 뒤 실행됩니다"
    except (OSError, subprocess.SubprocessError):
        pass
    r = subprocess.run(["schtasks", "/Create", "/F", "/SC", "WEEKLY", "/D", "MON,TUE,WED,THU,FRI", "/ST", when,
                        "/TN", TASK_NAME, "/TR", f'"{RUN_BAT}"'], capture_output=True, text=True, encoding="cp949", errors="replace")
    return r.returncode == 0, ("PC가 켜져 있고 로그인된 상태에서만 실행됩니다" if r.returncode == 0 else (r.stderr or r.stdout).strip())


def ask(prompt, default=""):
    v = input(f"{prompt}" + (f" [{default}]" if default else "") + ": ").strip()
    return v or default


def main():
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    try:
        import keyring
    except ImportError:
        print("[오류] keyring 패키지가 없습니다. setup_windows.bat 으로 실행하세요.")
        return 1

    cfg = {}
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, encoding="utf-8-sig") as f:
                cfg = json.load(f)
        except Exception:
            cfg = {}

    print("=" * 60)
    print(" 금융권 입찰공고 수집기 - 메일 발송 설정")
    print("=" * 60)
    print(" Gmail '앱 비밀번호'가 필요합니다 (일반 로그인 비밀번호 아님).")
    print("  1) Google 계정 > 보안 > 2단계 인증 사용")
    print("  2) https://myaccount.google.com/apppasswords 에서 16자리 발급")
    print()

    while True:
        sender = ask("보내는 Gmail 주소", cfg.get("sender", ""))
        if EMAIL_RE.match(sender):
            break
        print("  → 메일 주소 형식이 아닙니다.")
    while True:
        receiver = ask("숨은참조(BCC)로 받을 주소 (여러 명은 콤마로 구분, To는 lcscom@kakao.com 고정)", cfg.get("receiver", sender))
        parts = [r.strip() for r in receiver.split(",") if r.strip()]
        if parts and all(EMAIL_RE.match(r) for r in parts):
            receiver = ",".join(parts)
            break
        print("  → 메일 주소 형식을 확인하세요.")

    has_pw = bool(keyring.get_password(KEYRING_SERVICE, sender))
    while True:
        hint = " (엔터: 저장된 값 유지)" if has_pw else ""
        pw = getpass.getpass(f"Gmail 앱 비밀번호 16자리{hint} - 입력해도 화면에 표시되지 않습니다: ")
        pw = pw.replace(" ", "").strip()
        if not pw and has_pw:
            break
        if len(pw) == 16:
            keyring.set_password(KEYRING_SERVICE, sender, pw)   # Windows 자격 증명 관리자에 저장
            break
        print(f"  → 공백 제외 16자리여야 합니다 (입력 {len(pw)}자리).")

    days = ask("최근 며칠치 공고를 보낼까요", str(cfg.get("days", 7)))
    days = int(days) if days.isdigit() and int(days) > 0 else 7
    when = ask("평일 발송 시각 (HH:MM)", cfg.get("time", "07:00"))
    if not re.match(r"^([01]\d|2[0-3]):[0-5]\d$", when):
        when = "07:00"

    g2b = getpass.getpass("나라장터 API 인증키 (없으면 엔터 - 나라장터 수집만 생략): ").strip()
    if g2b:
        keyring.set_password(KEYRING_SERVICE, "g2b_service_key", g2b)

    cfg.update({"sender": sender, "receiver": receiver, "days": days, "time": when})
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    print(f"\n[완료] 설정 저장: {CONFIG_PATH} (비밀번호는 Windows 자격 증명 관리자에 저장)")

    if os.name == "nt":
        ok, note = register_task(when)
        if not ok:
            print(f"[오류] 작업 스케줄러 등록 실패: {note}")
            return 1
        print(f"[완료] 작업 스케줄러 등록: '{TASK_NAME}' - 평일 {when} (토·일·공휴일 제외)")
        print(f"       ({note})")
    else:
        print("[안내] Windows가 아니어서 작업 스케줄러 등록은 건너뜁니다.")

    if ask("\n지금 한 번 실행해서 메일을 보내볼까요? 수 분 걸립니다 (y/n)", "y").lower().startswith("y"):
        print("수집 중입니다. 창을 닫지 마세요...\n")
        rc = subprocess.call([sys.executable, os.path.join(BASE_DIR, "fsi_bid_collector.py"), "--send-email"])
        print("\n[완료] 메일을 확인하세요." if rc == 0 else f"\n[오류] 실행 실패(종료코드 {rc}). 위 로그를 확인하세요.")
        return rc
    return 0


if __name__ == "__main__":
    sys.exit(main())
