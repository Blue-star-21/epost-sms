#!/usr/bin/env bash
# 계산서 요청 확인을 1분마다 실행하도록 cron 에 등록: bash install_invoice_cron.sh
set -euo pipefail
cd "$(dirname "$0")"
chmod +x invoice_cron.sh
{ crontab -l 2>/dev/null | grep -v invoice_cron.sh || true; echo "* * * * * $PWD/invoice_cron.sh"; } | crontab -
echo ">> INVOICE BUTTON INSTALLED (every 1 min)"
.venv/bin/python - <<'PY'
import json, pathlib
c = json.loads((pathlib.Path.home() / ".ecount" / "ecount.json").read_text())
print(">> INVOICE_MODE =", c.get("INVOICE_MODE", "preview"), "| MODE =", c.get("MODE", "test"))
PY
