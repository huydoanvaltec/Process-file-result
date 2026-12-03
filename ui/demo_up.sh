#!/bin/bash
# Start the demo screen (ui.demo_server) with its access key, and a Cloudflare quick tunnel to it; print the link.
# The key is kept in out/demo/key.txt (made once). A quick tunnel gets a new trycloudflare.com link each start.
#   bash ui/demo_up.sh        start (or restart) both
#   bash ui/demo_up.sh stop   stop both
cd "$(dirname "$0")/.."
RUN=out/demo/run
mkdir -p "$RUN"
for p in server tunnel; do
  [ -f "$RUN/$p.pid" ] && kill "$(cat "$RUN/$p.pid")" 2>/dev/null
  rm -f "$RUN/$p.pid"
done
[ "$1" = stop ] && exit 0
if [ ! -s out/demo/key.txt ]; then
  (umask 077; python3 -c "import secrets; print(secrets.token_hex(4))" > out/demo/key.txt)
fi
DEMO_KEY="$(cat out/demo/key.txt)" nohup .venv/bin/python -m ui.demo_server --port 8790 > "$RUN/server.log" 2>&1 &
echo $! > "$RUN/server.pid"
nohup "$HOME/bin/cloudflared" tunnel --no-autoupdate --url http://127.0.0.1:8790 > "$RUN/tunnel.log" 2>&1 &
echo $! > "$RUN/tunnel.pid"
for _ in $(seq 1 60); do
  url=$(grep -o 'https://[a-z0-9-]*\.trycloudflare\.com' "$RUN/tunnel.log" | head -1)
  [ -n "$url" ] && break
  sleep 1
done
echo "link: ${url:-(no link yet, see $RUN/tunnel.log)}"
echo "key:  $(cat out/demo/key.txt)"
