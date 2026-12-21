#!/usr/bin/env bash
# bash test.sh                 -> 가짜 1건 미리보기 (발송 안 함)
# bash test.sh send            -> TEST_TO 번호로 가짜 1건 실제 발송
# bash test.sh mine 01012345678 20261218  -> inbox 실제 엑셀 첫 1건을 내 번호로만 실제 발송
# bash test.sh inbox 20261218  -> inbox 의 엑셀로 그날 건 미리보기 (발송 안 함)
set -euo pipefail
cd "$(dirname "$0")"
set -a; source ./.env; set +a
case "${1:-}" in
  send) DRY_RUN=0 .venv/bin/python send_sms.py sample ;;
  mine)
    N="${2:?phone}"; D="${3:-$(date +%Y%m%d)}"
    mapfile -d '' f < <(find inbox -type f \( -iname '*.xls' -o -iname '*.xlsx' \) -print0)
    TEST_TO="$N" DRY_RUN=0 .venv/bin/python send_sms.py "${f[@]}" --date "$D" --limit 1 ;;
  inbox)
    D="${2:-$(date +%Y%m%d)}"; ls -l inbox
    mapfile -d '' f < <(find inbox -type f \( -iname '*.xls' -o -iname '*.xlsx' \) -print0)
    if [ ${#f[@]} -eq 0 ]; then echo "no files in inbox"; else DRY_RUN=1 .venv/bin/python send_sms.py "${f[@]}" --date "$D"; fi ;;
  *) DRY_RUN=1 .venv/bin/python send_sms.py sample ;;
esac
