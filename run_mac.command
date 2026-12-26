#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"

if [ ! -x ".venv/bin/python" ]; then
  echo "[거래추적기] 처음 실행입니다. 필요한 패키지를 설치합니다..."
  python3 -m venv .venv
  .venv/bin/pip install --upgrade pip >/dev/null
  .venv/bin/pip install -r requirements.txt
fi

export PYTHONPATH="$(pwd)/src"
exec .venv/bin/python -m tx_tracker
