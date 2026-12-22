#!/usr/bin/env bash
# 평일 17:40: 오늘 들어온 엑셀이 서버에 없으면 담당자(.env 의 ALERT_TO)에게 알림 문자
set -euo pipefail
cd "$(dirname "$0")"
set -a; source ./.env; set +a
[ -z "${ALERT_TO:-}" ] && exit 0
if [ -z "$(find inbox -type f \( -iname '*.xls' -o -iname '*.xlsx' \) -newermt "$(date +%F) 00:00" -print -quit)" ]; then
  .venv/bin/python - <<'PY'
import os, re
from solapi import SolapiMessageService
from solapi.model import RequestMessage
svc = SolapiMessageService(os.environ["SOLAPI_API_KEY"], os.environ["SOLAPI_API_SECRET"])
svc.send(RequestMessage(from_=re.sub(r"\D", "", os.environ["SENDER_NUMBER"]),
                        to=re.sub(r"\D", "", os.environ["ALERT_TO"]),
                        text="[발송 알림] 오늘 우체국 엑셀이 서버에 아직 없습니다. NAS 폴더와 전송 작업을 확인해 주세요."))
PY
  echo "$(date '+%F %T') alert sent" >> logs/alert.log
fi
