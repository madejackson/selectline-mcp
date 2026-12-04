import json

d = json.load(open("swagger_v1.json", encoding="utf-8"))
paths = list(d["paths"])
ap = [p for p in paths if "adress" in p.lower()]
jp = [p for p in paths if "journal" in p.lower()]
print(f"L1 adress_paths={len(ap)} sample={ap[0] if ap else ''} | {ap[1] if len(ap) > 1 else ''}")
post = d["paths"].get("/Documents/{documentKey}/Journals", {}).get("post", {})
rb = (post.get("requestBody") or {}).get("content", {}).get("application/json", {})
ref = ((rb.get("schema") or {}).get("$ref", "")).split("/")[-1]
print(f"L2 schema={ref[:40]} journal_paths={len(jp)}")
s = (d.get("components", {}).get("schemas", {}) or {}).get(ref, {})
req = s.get("required", [])
props = {k: (v.get("type") or "?") for k, v in list(s.get("properties", {}).items())[:14]}
open("jsch.txt", "w", encoding="utf-8").write(f"REQ={req}\nPROPS={json.dumps(props)}")
print(f"L3 req={req}")
