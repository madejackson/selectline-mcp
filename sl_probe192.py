import json

d = json.load(open("swagger_v1.json", encoding="utf-8"))
entry = d["paths"]["/Documents/{documentKey}/Journals"]
op = entry[list(entry)[0]]
qs = [q for q in op.get("parameters", [])]
raw = json.dumps(qs)
open("jparams.txt", "w", encoding="utf-8").write(raw)
print(f"L1 verb={list(entry)[0]} nparams={len(qs)} bytes={len(raw)}")
for q in qs:
    print(f"L2q {q.get('name')} in={q.get('in')} type={q.get('type')} req={q.get('required')} keys={','.join(sorted(q))[:50]}")
