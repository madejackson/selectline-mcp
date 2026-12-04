import json
import os

d = json.load(open(os.path.expanduser("api_postman.json"), encoding="utf-8"))
items = []


def walk(node):
    if isinstance(node, dict):
        req = node.get("request")
        if req and req.get("url"):
            url = req["url"]
            path = url.get("raw", "") if isinstance(url, dict) else str(url)
            items.append((req.get("method", "GET"), path.split("?")[0].split("slmobileApi")[-1]))
        for v in node.values():
            walk(v)
    elif isinstance(node, list):
        for v in node:
            walk(v)


walk(d)
W = sorted({f"{m} {p}" for m, p in items if m in ("POST", "PUT", "DELETE")})
AD = [w for w in W if any(k in w.lower() for k in ("adress", "journal", "kontakt", "email"))]
open("write_paths.txt", "w", encoding="utf-8").write("\n".join(AD))
print(f"writes={len(W)} address_related={len(AD)}")
