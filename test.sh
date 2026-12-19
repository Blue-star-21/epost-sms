#!/usr/bin/env bash
# bash test.sh                 -> 가짜 1건 미리보기 (발송 안 함)
# bash test.sh send            -> TEST_TO 번호로 가짜 1건 실제 발송
# bash test.sh epost 20261218  -> 우체국에서 그날 엑셀 받아 미리보기 (발송 안 함)
set -euo pipefail
cd "$(dirname "$0")"
set -a; source ./.env; set +a
case "${1:-}" in
  send) DRY_RUN=0 .venv/bin/python send_sms.py sample ;;
  epost)
    D="${2:-$(date +%Y%m%d)}"; rm -rf data/test; mkdir -p data/test
    .venv/bin/python download_excel.py --outdir data/test --date "$D"
    shopt -s nullglob; f=(data/test/*.xls)
    if [ ${#f[@]} -eq 0 ]; then echo "no bookings on $D"; else DRY_RUN=1 .venv/bin/python send_sms.py "${f[@]}" --date "$D"; fi ;;
  *) DRY_RUN=1 .venv/bin/python send_sms.py sample ;;
esac
