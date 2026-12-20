#!/usr/bin/env bash
# NAS 공개키 등록: bash add_nas_key.sh 'ssh-ed25519 AAAA... nas'
# 이 키로는 inbox 폴더에 파일 올리기만 가능합니다(다른 명령 불가).
set -euo pipefail
cd "$(dirname "$0")"
KEY="${1:?usage: bash add_nas_key.sh 'ssh-ed25519 ...'}"
case "$KEY" in ssh-ed25519\ *|ssh-rsa\ *) ;; *) echo "not a public key"; exit 1;; esac
command -v rrsync >/dev/null || { echo "rrsync not found"; exit 1; }
mkdir -p inbox ~/.ssh && chmod 700 ~/.ssh
grep -v 'epost-nas$' ~/.ssh/authorized_keys 2>/dev/null > /tmp/ak || true
echo "command=\"rrsync -wo -no-del $PWD/inbox\",restrict ${KEY%% *} $(echo "$KEY" | awk '{print $2}') epost-nas" >> /tmp/ak
install -m 600 /tmp/ak ~/.ssh/authorized_keys && rm /tmp/ak
echo ">> NAS key added (upload-only to $PWD/inbox)"
