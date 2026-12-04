import json

d = json.load(open("swagger_v1.json", encoding="utf-8"))
lines = []
for p, item in sorted(d["paths"].items()):
    if "Journal" not in p:
        continue
    for m, op in item.items():
        rb = (op.get("requestBody") or {}).get("content", {}).get("application/json", {})
        ref = ((rb.get("schema") or {}).get("$ref", "")).split("/")[-1]
        params = [q.get("name", "") for q in (op.get("parameters") or [])]
        lines.append(f"{m.upper()} {p} body={ref or 'none'} params={','.join(params)[:40]}")
open("jfull.txt", "w", encoding="utf-8").write("\n".join(lines))
print(f"n={len(lines)}")
