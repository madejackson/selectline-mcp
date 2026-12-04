import json

d = json.load(open("swagger_v1.json", encoding="utf-8"))
op = d["paths"]["/Documents/{documentKey}/Journals"]["post"]
q = next(x for x in op["parameters"] if x["name"] == "journalMod")
sch = q.get("schema", {})
ref = sch.get("$ref", "")
name = ref.split("/")[-1]
schemas = d.get("components", {}).get("schemas", {})
s = schemas.get(name, sch)
props = s.get("properties", {})
req = s.get("required", [])
lines = []
for k, v in props.items():
    t = v.get("type") or (v.get("$ref", "").split("/")[-1] or "?")
    lines.append(f"{k}:{t}{',REQ' if k in req else ''}")
open("modfields.txt", "w", encoding="utf-8").write("\n".join(lines))
print(f"L1 param_in={q.get('in')} ref={name[:26]} fields={len(props)} req={req}")
print(f"L2 f={','.join(lines[:6])[:110]}")
