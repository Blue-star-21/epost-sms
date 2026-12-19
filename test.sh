#!/usr/bin/env bash
# 시험 실행: bash test.sh        -> 미리보기만 (발송 안 함)
#           bash test.sh send   -> TEST_TO 번호로 1건 실제 발송
set -euo pipefail
cd "$(dirname "$0")"
set -a; source ./.env; set +a
if [ "${1:-}" = "send" ]; then export DRY_RUN=0; else export DRY_RUN=1; fi
.venv/bin/python send_sms.py sample
