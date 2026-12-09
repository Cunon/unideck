#!/usr/bin/env bash
# Launch the unideck Template Designer.
#
#   ./designer.sh                     # start (or reuse) the designer and open a browser
#   ./designer.sh --no-browser        # extra options are passed to `unideck-designer`
#   PORT=9000 ./designer.sh           # use another port
#
# On first run it creates this repo's .venv and installs unideck into it (editable).
set -euo pipefail

REPO="$(cd "$(dirname "$(readlink -f "${BASH_SOURCE[0]}")")" && pwd)"
VENV="$REPO/.venv"
PY="$VENV/bin/python"
PORT="${PORT:-8765}"
URL="http://127.0.0.1:$PORT/"

open_browser() {
  for arg in "$@"; do [[ "$arg" == "--no-browser" ]] && return 0; done
  if command -v xdg-open >/dev/null 2>&1; then
    xdg-open "$URL" >/dev/null 2>&1 &
  elif command -v open >/dev/null 2>&1; then
    open "$URL"
  else
    echo "Open $URL in your browser."
  fi
}

# -- already running? just open it --
if command -v curl >/dev/null 2>&1 && curl -fsS --max-time 2 "$URL" 2>/dev/null | grep -q "Template Designer"; then
  echo "Template Designer is already running at $URL"
  open_browser "$@"
  exit 0
fi

# -- Python environment --
if [[ ! -x "$PY" ]]; then
  echo "Creating virtual environment in $VENV ..."
  python3 -m venv "$VENV"
fi
if ! "$PY" -c "import unideck.designer" >/dev/null 2>&1; then
  echo "Installing unideck into $VENV ..."
  "$PY" -m pip install --quiet --upgrade pip
  "$PY" -m pip install --quiet -e "$REPO"
fi

exec "$PY" -m unideck.designer --port "$PORT" "$@"
