#!/bin/sh
# Запуск на Mac або Linux. Перший раз сам встановлює залежності.
#   ./run.sh            зібрати контакти до цілі з config.json
#   ./run.sh --add 10   знайти ще 10 нових
#   ./run.sh --recheck  заново перевірити всі відомі сайти
set -e
cd "$(dirname "$0")"
command -v claude >/dev/null || { echo "Спершу встановіть Claude Code: https://claude.com/claude-code"; exit 1; }
if ! .venv/bin/python -c 'import requests, bs4, openpyxl, phonenumbers' 2>/dev/null; then
  python3 -m venv --clear .venv
  .venv/bin/python -m ensurepip -q 2>/dev/null || true
  .venv/bin/python -m pip install -q -r requirements.txt
fi
exec .venv/bin/python agent.py "$@"
