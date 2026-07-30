#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"

if [[ -x ".venv/bin/python" ]]; then
  python_bin=".venv/bin/python"
else
  if command -v python3 >/dev/null 2>&1; then
    system_python="python3"
  elif command -v python >/dev/null 2>&1; then
    system_python="python"
  else
    echo "未找到 Python，请先安装 Python 3.10 或更高版本。"
    exit 1
  fi
  "$system_python" -m venv .venv
  python_bin=".venv/bin/python"
fi

if ! "$python_bin" -c "import PyQt6, pandas, openpyxl, requests, xlrd" >/dev/null 2>&1; then
  "$python_bin" -m pip install -r requirements.txt
fi

if [[ ! -f ".env" ]]; then
  cp .env.example .env
  chmod 600 .env
  echo "已创建 .env，请先填写 API 地址和密钥，然后再次运行 ./run.sh。"
  exit 1
fi

exec "$python_bin" 和金整合.py
