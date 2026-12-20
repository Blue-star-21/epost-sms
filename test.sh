#!/usr/bin/env bash
# bash test.sh                 -> 가짜 1건 미리보기 (발송 안 함)
# bash test.sh send            -> TEST_TO 번호로 가짜 1건 실제 발송
# bash test.sh inbox 20261218  -> inbox 의 엑셀로 그날 건 미리보기 (발송 안 함)
set -euo pipefail
cd "$(dirname "$0")"
set -a; source ./.env; set +a
case "${1:-}" in
  send) DRY_RUN=0 .venv/bin/python send_sms.py sample ;;
  inbox)
    D="${2:-$(date +%Y%m%d)}"; ls -l inbox
    mapfile -d '' f < <(find inbox -type f \( -iname '*.xls' -o -iname '*.xlsx' \) -print0)
    if [ ${#f[@]} -eq 0 ]; then echo "no files in inbox"; else DRY_RUN=1 .venv/bin/python send_sms.py "${f[@]}" --date "$D"; fi ;;
  *) DRY_RUN=1 .venv/bin/python send_sms.py sample ;;
esac
