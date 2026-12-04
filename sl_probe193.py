import json
import os

d = json.load(open("swagger_v1.json", encoding="utf-8"))
paths = d["paths"]
addr = [p for p in paths if "adress" in p.lower()]
journal = sorted(p for p in paths if "journal" in p.lower())
doc = paths.get("/Documents/{documentKey}/Journals", {})
verb = list(doc)[0] if doc else ""
op = doc.get(verb, {}) if doc else {}
params = [q.get("name", "") for q in (op.get("parameters") or [])]
rb = (op.get("requestBody") or {}).get("content", {}).get("application/json", {})
ref = ((rb.get("schema") or {}).get("$ref", "")).split("/")[-1]
print(f"L1 addr={len(addr)} jpaths={len(journal)} verb={verb} params={params} body={ref}")
if addr:
    s = paths[addr[0]]
    print(f"L2 addr0={addr[0][:36]} verbs={list(s)}")
schemas = d.get("components", {}).get("schemas", {})
jm = [s for s in schemas if "journal" in s.lower()]
open("jmodels.txt", "w", encoding="utf-8").write("\n".join(sorted(jm)))
print(f"L3 journal_models={len(jm)}")
