import json

d = json.load(open("swagger_v1.json", encoding="utf-8"))
paths = {p: v for p, v in d["paths"].items() if "Journal" in p}
out = []
for p, item in sorted(paths.items()):
    for m, op in item.items():
        out.append(f"{m.upper()} {p} req={bool(op.get('requestBody') or op.get('parameters'))}")
open("jpaths.txt", "w", encoding="utf-8").write("\n".join(out))

doc = paths.get("/Documents/{documentKey}/Journals") or {}
post = doc.get("post") or doc.get("POST") or {}
rb = post.get("requestBody") or {}
sch = ((rb.get("content") or {}).get("application/json") or {}).get("schema") or {}
ref = sch.get("$ref", "")
name = ref.split("/")[-1] if ref else json.dumps(sch)[:60]
print(f"L1 npaths={len(out)} schema={name[:60]}")
if ref:
    defs = d.get("components", {}).get("schemas", {}) or d.get("definitions", {})
    s = defs.get(name, {})
    props = list(s.get("properties", {}))
    req = s.get("required", [])
    open("jschema.txt", "w", encoding="utf-8").write(
        "\n".join(f"{k}:{(v.get('type') or '?')}{',REQ' if k in req else ''}" for k, v in s.get("properties", {}).items()))
    print(f"L2 props={len(props)} required={req}")
