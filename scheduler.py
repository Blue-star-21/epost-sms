"""Docker(NAS)용: 컨테이너 안에서 월~금 18:00(서울)에 run_once 실행."""
import subprocess
import time
from datetime import datetime, timedelta, timezone

KST = timezone(timedelta(hours=9))
RUN_AT = (18, 0)


def run_once():
    import glob
    day = datetime.now(KST).strftime("%Y%m%d")
    subprocess.run(["python", "download_excel.py", "--outdir", f"data/{day}", "--date", day], check=True)
    files = sorted(glob.glob(f"data/{day}/*.xls"))
    if files:
        subprocess.run(["python", "send_sms.py", *files, "--date", day], check=True)


def main():
    last = None
    print("스케줄러 시작: 월~금 18:00 실행", flush=True)
    while True:
        now = datetime.now(KST)
        if now.weekday() < 5 and (now.hour, now.minute) == RUN_AT and last != now.date():
            last = now.date()
            try:
                run_once()
            except Exception as e:  # 다음 날 다시 시도
                print(f"실패: {e}", flush=True)
        time.sleep(20)


if __name__ == "__main__":
    main()
