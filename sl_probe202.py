import json
import os

p = os.path.join(os.environ["APPDATA"], "com.beyond", "plurality", "mcp.json")
raw = open(p, encoding="utf-8-sig").read()
print(f"V bytes={len(raw)} head={raw[:40]!r}")
try:
    d = json.loads(raw)
    servers = d.get("mcpServers") or d.get("servers") or {}
    print(f"K keys={list(d)[:6]} servers={list(servers)[:8]}")
except Exception as exc:
    print(f"K invalid_json {type(exc).__name__} at {getattr(exc, 'pos', '?')}")
