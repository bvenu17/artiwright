#!/usr/bin/env sh
# Smoke-tests the images built from container/Dockerfile: the MCP server, locked down as the Docker
# guide shows (read-only, no capabilities), answers over HTTP with a token and builds a deck; the
# Python image runs a deck through the stdio server with no network.
set -eu
TOKEN=smoke-token
docker run -d --rm --name aw-mcp -e ARTIWRIGHT_MCP_TOKEN=$TOKEN -p 18765:8765 \
  --read-only --tmpfs /tmp --cap-drop ALL --security-opt no-new-privileges \
  artiwright-mcp:dev >/dev/null
trap 'docker stop aw-mcp >/dev/null 2>&1 || true' EXIT
for i in $(seq 1 30); do
  if curl -s -o /dev/null -w '%{http_code}' -X POST http://127.0.0.1:18765/mcp | grep -q 401; then break; fi
  sleep 1
done
call() {
  curl -s -X POST http://127.0.0.1:18765/mcp \
    -H "authorization: Bearer $TOKEN" -H 'content-type: application/json' \
    -H 'accept: application/json, text/event-stream' -d "$1"
}
call '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2025-06-18","capabilities":{},"clientInfo":{"name":"smoke","version":"1"}}}' >/dev/null
OUT=$(call '{"jsonrpc":"2.0","id":2,"method":"tools/call","params":{"name":"artiwright_run","arguments":{"session":"smoke","code":"deck.slides.add({ layout: \"title\", title: \"From the container\" }); return deck.slides.items.length;"}}}')
echo "$OUT" | grep -q '\\"value\\": 1' || { echo "MCP run failed: $OUT"; exit 1; }
echo "mcp image: ok"

docker run --rm -i --network none artiwright-python:dev python - <<'PY'
import asyncio, json, tempfile
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from artiwright import server_command

async def main():
    cmd = server_command(tempfile.mkdtemp())
    async with stdio_client(StdioServerParameters(command=cmd.command, args=cmd.args, env=cmd.env)) as (r, w), ClientSession(r, w) as s:
        await s.initialize()
        out = await s.call_tool("artiwright_run", {"code": 'deck.slides.add({ layout: "title", title: "Offline" }); return 1;'})
        assert json.loads(out.content[0].text)["ok"], out
        fin = await s.call_tool("artiwright_finalize", {"file": "offline.pptx"})
        assert json.loads(fin.content[0].text)["ok"], fin
    print("python image (no network): ok")

asyncio.run(main())
PY
