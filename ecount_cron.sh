#!/usr/bin/env bash
# cron 이 10분마다 실행: 새 거래처가 있을 때만 이카운트에 등록하고 기록을 남김
set -uo pipefail
cd "$(dirname "$0")"
mkdir -p logs
exec 9>/tmp/ecount_register.lock
flock -n 9 || exit 0            # 이전 실행이 아직 돌고 있으면 건너뜀
out=$( { .venv/bin/python cert_ingest.py --commit --quiet; .venv/bin/python ecount_register.py --commit --quiet; } 2>&1)
rc=$?
if [ -n "$out" ] || [ $rc -ne 0 ]; then
  { echo "=== $(date '+%F %T') rc=$rc ==="; echo "$out"; } >> logs/ecount_cron.log
fi
find logs -name 'ecount_2*.csv' -mtime +90 -delete 2>/dev/null || true
git pull -q --ff-only >/dev/null 2>&1 || true   # 다음 실행부터 최신 코드 반영
