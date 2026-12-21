#!/usr/bin/env bash
# 키를 화면에 보이지 않게 입력해 ~/.ecount/ecount.json 에 저장: bash set_key.sh GEMINI_API_KEY
set -euo pipefail
NAME="${1:?usage: bash set_key.sh KEY_NAME}"
read -r -s -p "Paste $NAME and press Enter: " VAL; echo
python3 - "$NAME" "$VAL" <<'PY'
import json, sys, pathlib
p = pathlib.Path.home() / ".ecount" / "ecount.json"
d = json.loads(p.read_text()) if p.exists() else {}
d[sys.argv[1]] = sys.argv[2].strip()
p.write_text(json.dumps(d, ensure_ascii=False, indent=1)); p.chmod(0o600)
print(">> SAVED", sys.argv[1])
PY
