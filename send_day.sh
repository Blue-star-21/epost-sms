#!/usr/bin/env bash
# 빠진 날짜 건 다시 보내기 (이미 보낸 등기번호는 자동으로 건너뜀, 문구의 '오늘'은 빠짐)
#   bash send_day.sh 20261222        -> 미리보기만 (발송 안 함)
#   bash send_day.sh 20261222 send   -> 실제 발송
set -euo pipefail
cd "$(dirname "$0")"
set -a; source ./.env; set +a
D="${1:?usage: bash send_day.sh YYYYMMDD [send]}"
mapfile -d '' f < <(find inbox -type f \( -iname '*.xls' -o -iname '*.xlsx' \) ! -name '~$*' -print0)
[ ${#f[@]} -eq 0 ] && { echo "no files in inbox"; exit 0; }
if [ "${2:-}" = "send" ]; then DRY=0; else DRY=1; fi
TEST_TO="" DRY_RUN=$DRY .venv/bin/python send_sms.py "${f[@]}" --date "$D" 2>&1 | tee -a "logs/manual_$D.log"
