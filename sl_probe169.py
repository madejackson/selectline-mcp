import json
import os

d = json.load(open(os.path.expanduser("api_postman.json"), encoding="utf-8"))
items = []


def walk(node):
    if isinstance(node, dict):
        if node.get("request") and node["request"].get("url"):
            url = node["request"]["url"]
            path = url.get("raw", "") if isinstance(url, dict) else str(url)
            items.append((node["request"].get("method", "GET"), path.split("?")[0], node.get("name", "")))
        for v in node.values():
            walk(v)
    elif isinstance(node, list):
        for v in node:
            walk(v)


walk(d)
methods = {}
for m, p, n in items:
    methods[m] = methods.get(m, 0) + 1
print("total=" + str(len(items)) + " methods=" + json.dumps(methods))
hits = sorted({f"{m} {p}" for m, p, n in items if any(k in p.lower() for k in ("adress", "journal", "kontakt", "email"))})
print("write_hits=" + str(len(hits)) + " " + "; ".join(hits[:6])[:200])
