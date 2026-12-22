#!/usr/bin/env bash
# AWS Lightsail(Ubuntu 24.04, 서울) 서버에서 한 번 실행: bash setup.sh
set -euo pipefail
cd "$(dirname "$0")"
sudo timedatectl set-timezone Asia/Seoul && sudo systemctl restart cron
sudo apt-get update -y && sudo apt-get install -y python3-venv fonts-nanum
# 1GB 서버에서 Chromium 이 메모리 부족으로 죽지 않도록 스왑 1GB
if ! swapon --show | grep -q swapfile; then
  sudo fallocate -l 1G /swapfile && sudo chmod 600 /swapfile && sudo mkswap /swapfile && sudo swapon /swapfile
  echo '/swapfile none swap sw 0 0' | sudo tee -a /etc/fstab
fi
python3 -m venv .venv
.venv/bin/pip install -q -r requirements.txt
sudo .venv/bin/python -m playwright install-deps chromium
.venv/bin/python -m playwright install chromium
mkdir -p data logs
git config core.fileMode false
if [ ! -f .env ]; then
  cp .env.example .env && chmod 600 .env
  echo ">> .env created. Fill it in with: nano .env"
fi
# 월~금 18:00 (서버 시간대 = 서울)
{ crontab -l 2>/dev/null | grep -v -e epost-sms/run.sh -e epost-sms/check_inbox.sh || true; echo "0 18 * * 1-5 $PWD/run.sh"; echo "40 17 * * 1-5 $PWD/check_inbox.sh"; } | crontab -
echo ">> SETUP DONE. Runs Mon-Fri 18:00 KST."; date; crontab -l
