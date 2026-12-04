import json

d = json.load(open("swagger_v1.json", encoding="utf-8"))
paths = d["paths"]
entry = paths.get("/Documents/{documentKey}/Journals", {})
op = None
for k, v in entry.items():
    if k.lower() == "post":
        op = v
if op is None:
    print("L1 no_post keys=" + ",".join(entry))
else:
    q = next((x for x in op.get("parameters", []) if x.get("name") == "journalMod"), None)
    sch = (q or {}).get("schema", {})
    name = sch.get("$ref", "").split("/")[-1]
    s = d.get("components", {}).get("schemas", {}).get(name, sch)
    props = s.get("properties", {})
    req = s.get("required", [])
    open("modfields.txt", "w", encoding="utf-8").write(
        "\n".join(f"{k}:{(v.get('type') or v.get('$ref','').split('/')[-1] or '?')}"
                  f"{',REQ' if k in req else ''}" for k, v in props.items()))
    print(f"L1 in={(q or {}).get('in')} model={name[:24]} fields={len(props)} req={req}")
    print(f"L2 f={','.join(list(props)[:8])[:110]}")
