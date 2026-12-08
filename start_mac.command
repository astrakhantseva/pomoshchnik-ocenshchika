#!/bin/bash
# Запуск программы «Помощник оценщика» на macOS.
set -u

SOURCE="${BASH_SOURCE[0]}"
while [ -L "$SOURCE" ]; do
  DIR="$(cd -P "$(dirname "$SOURCE")" >/dev/null 2>&1 && pwd)"
  SOURCE="$(readlink "$SOURCE")"
  case "$SOURCE" in
    /*) ;;
    *) SOURCE="$DIR/$SOURCE" ;;
  esac
done

PROJECT_DIR="$(cd -P "$(dirname "$SOURCE")" >/dev/null 2>&1 && pwd)"
cd "$PROJECT_DIR" || exit 1

if [ -x "$PROJECT_DIR/.venv/bin/python" ]; then
  PYTHON="$PROJECT_DIR/.venv/bin/python"
elif command -v python3 >/dev/null 2>&1; then
  PYTHON="$(command -v python3)"
elif command -v python >/dev/null 2>&1; then
  PYTHON="$(command -v python)"
else
  PYTHON=""
fi

if [ -z "$PYTHON" ] || ! "$PYTHON" -c 'import sys; raise SystemExit(0 if sys.version_info >= (3, 11) else 1)' >/dev/null 2>&1; then
  echo "Python не найден. Установите Python 3.11 или новее"
  echo "https://www.python.org/downloads/"
  open "https://www.python.org/downloads/" >/dev/null 2>&1 || true
  read -n 1 -s -r -p "Нажмите любую клавишу для выхода..."
  echo
  exit 1
fi

"$PYTHON" "$PROJECT_DIR/launcher.py"
STATUS=$?
if [ "$STATUS" -ne 0 ]; then
  read -n 1 -s -r -p "Нажмите любую клавишу для выхода..."
  echo
fi
exit "$STATUS"
