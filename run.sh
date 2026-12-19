#!/usr/bin/env bash
# 매일 18시에 cron 이 실행: 엑셀 받기 -> 문자 발송
set -euo pipefail
cd "$(dirname "$0")"
set -a; source ./.env; set +a
mkdir -p logs
LOG="logs/$(date +%Y%m%d).log"
{
  echo "=== $(date '+%F %T') 시작 ==="
  git pull -q --ff-only || echo "(코드 업데이트 실패, 기존 코드로 진행)"
  .venv/bin/python download_excel.py --out "data/$(date +%Y%m%d).xlsx"
  .venv/bin/python send_sms.py "data/$(date +%Y%m%d).xlsx"
  echo "=== 끝 ==="
} >> "$LOG" 2>&1
