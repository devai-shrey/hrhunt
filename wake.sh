#!/bin/zsh
# wake up   -> start HR Hunter in background (survives lock screen, dies on shutdown)
# wake down -> stop it
DIR="${0:A:h}"
PORT=${PORT:-7777}
URL="http://localhost:$PORT"
case "$1" in
  up)
    if curl -fs "$URL/api/ping" >/dev/null 2>&1; then echo "already awake -> $URL"; open "$URL"; exit 0; fi
    if [ ! -d "$DIR/.venv" ]; then
      echo "first boot: installing deps..."
      python3 -m venv "$DIR/.venv" && "$DIR/.venv/bin/pip" -q install -r "$DIR/requirements.txt" || exit 1
    fi
    mkdir -p "$DIR/data"
    # caffeinate -i: no idle sleep while server runs, so jobs keep going when screen is locked
    nohup caffeinate -i "$DIR/.venv/bin/python" "$DIR/app.py" >> "$DIR/data/server.log" 2>&1 &!
    for i in {1..20}; do curl -fs "$URL/api/ping" >/dev/null 2>&1 && break; sleep 0.5; done
    echo "awake ⚡ -> $URL"
    TS=$(command -v tailscale || echo /Applications/Tailscale.app/Contents/MacOS/Tailscale)
    TSIP=$([ -x "$TS" ] && "$TS" ip -4 2>/dev/null | head -1)
    if [ -n "$TSIP" ]; then echo "phone 📱 -> http://$TSIP:$PORT   PIN: $(cat "$DIR/data/pin")"
    else echo "phone 📱 -> install + log in to Tailscale on Mac and phone, then wake down && wake up"; fi
    open "$URL" ;;
  down)
    pkill -f "$DIR/app.py" && echo "asleep 💤" || echo "not running" ;;
  *) echo "usage: wake up | wake down" ;;
esac
