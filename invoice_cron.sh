#!/usr/bin/env bash
# cron 이 1분마다 실행: 엑셀 [계산서 만들기] 요청과 구글 시트 체크리스트를 처리하고, 한 일이 있을 때만 기록을 남김
set -uo pipefail
cd "$(dirname "$0")"
mkdir -p logs
exec 9>/tmp/ecount_invoice.lock
flock -n 9 || exit 0            # 이전 실행이 아직 돌고 있으면 건너뜀
out=$( { .venv/bin/python ecount_invoice.py; a=$?; .venv/bin/python ecount_sheet.py; b=$?; [ $a -eq 0 ] && [ $b -eq 0 ]; } 2>&1)
rc=$?
if [ -n "$out" ] || [ $rc -ne 0 ]; then
  { echo "=== $(date '+%F %T') rc=$rc ==="; echo "$out"; } >> logs/invoice_cron.log
fi
