#!/usr/bin/env bash
# setup.sh — однократная установка окружения для convert.sh
set -euo pipefail
HERE="$(cd "$(dirname "$0")" && pwd)"

echo "== 1/4: venv =="
if [ ! -d "$HERE/.venv" ]; then
  uv venv "$HERE/.venv" --python 3.12
fi

echo "== 2/4: Python-инструменты =="
# tydo (OMML-формулы) + python-docx/lxml/rich — см. requirements.txt
uv pip install --python "$HERE/.venv/bin/python" -r "$HERE/requirements.txt"

echo "== 3/4: pandoc >= 3.14 =="
if ! command -v pandoc >/dev/null || [ "$(pandoc --version | head -1 | grep -oE '3\.[0-9]+' | head -1 | tr -d '\n' | awk -F. '{print $2}')" -lt 14 ]; then
  echo "Установка pandoc 3.14 из GitHub Releases..."
  curl -sL https://github.com/jgm/pandoc/releases/download/3.14/pandoc-3.14-linux-amd64.tar.gz -o /tmp/pandoc.tar.gz
  tar xzf /tmp/pandoc.tar.gz -C /tmp
  mkdir -p ~/.local/bin
  cp /tmp/pandoc-3.14/bin/pandoc ~/.local/bin/pandoc
  chmod +x ~/.local/bin/pandoc
fi
echo "pandoc: $(pandoc --version | head -1)"

echo "== 4/4: готово =="
echo "Использование: ./convert.sh input.typ output.docx [--root DIR] [--render]"
