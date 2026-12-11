#!/bin/zsh
set -e
cd "${0:A:h}"
inventory_python="$PWD/.venv/bin/python"
if [[ ! -x "$inventory_python" ]]; then
    python3 -m venv .venv
fi
if ! "$inventory_python" -c "import flask, bcrypt, openpyxl, PIL, cryptography, qrcode" 2>/dev/null; then
    "$inventory_python" -m pip install -r requirements.txt
fi
exec "$inventory_python" - <<'PY'
import webbrowser
from werkzeug.serving import make_server
from app import app

with make_server("127.0.0.1", 5050, app, threaded=True) as server:
    print("Инвентарь+   http://127.0.0.1:5050   Для остановки нажмите Ctrl+C.")
    webbrowser.open("http://127.0.0.1:5050")
    server.serve_forever()
PY
