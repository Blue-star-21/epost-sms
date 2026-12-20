#!/usr/bin/env bash
# 평일 18시에 cron 이 실행: NAS 가 inbox/ 로 보낸 엑셀 중 오늘 사전접수 건에 문자 발송
set -euo pipefail
cd "$(dirname "$0")"
set -a; source ./.env; set +a
mkdir -p logs inbox
TODAY=$(date +%Y%m%d)
LOG="logs/$TODAY.log"
{
  echo "=== $(date '+%F %T') start ==="
  git pull -q --ff-only || echo "(git pull failed, using current code)"
  find inbox -type f -mtime +30 -delete || true   # 30일 지난 파일 정리
  mapfile -d '' files < <(find inbox -type f \( -iname '*.xls' -o -iname '*.xlsx' \) ! -name '~$*' -print0)
  if [ ${#files[@]} -eq 0 ]; then
    echo "no excel files in inbox"
  else
    .venv/bin/python send_sms.py "${files[@]}" --date "$TODAY"
  fi
  echo "=== end ==="
} >> "$LOG" 2>&1
