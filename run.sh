#!/usr/bin/env bash
# 평일 18시에 cron 이 실행: 오늘 사전접수 엑셀 받기 -> 문자 발송
set -euo pipefail
cd "$(dirname "$0")"
set -a; source ./.env; set +a
mkdir -p logs data
TODAY=$(date +%Y%m%d)
DIR="data/$TODAY"
LOG="logs/$TODAY.log"
{
  echo "=== $(date '+%F %T') start ==="
  git pull -q --ff-only || echo "(git pull failed, using current code)"
  .venv/bin/python download_excel.py --outdir "$DIR" --date "$TODAY"
  shopt -s nullglob
  files=("$DIR"/*.xls)
  if [ ${#files[@]} -eq 0 ]; then
    echo "no bookings today"
  else
    .venv/bin/python send_sms.py "${files[@]}" --date "$TODAY"
  fi
  echo "=== end ==="
} >> "$LOG" 2>&1
