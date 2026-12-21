#!/usr/bin/env bash
# 이카운트 자동 등록을 10분마다 실행하도록 cron 에 등록: bash install_ecount_cron.sh
set -euo pipefail
cd "$(dirname "$0")"
chmod +x ecount_cron.sh
{ crontab -l 2>/dev/null | grep -v ecount_cron.sh || true; echo "*/10 * * * * $PWD/ecount_cron.sh"; } | crontab -
echo ">> ECOUNT AUTO-REGISTER INSTALLED (every 10 min)"; crontab -l
