import json

d = json.load(open("swagger_v1.json", encoding="utf-8"))
paths = d["paths"]
op = paths["/Documents/{documentKey}/Journals"]["post"]
for q in op.get("parameters", []):
    if q.get("name") == "journalMod":
        sch = q.get("schema", {})
        print(f"L1 journalMod type={sch.get('type')} enum={sch.get('enum')} req={q.get('required')}")
jp = [p for p in paths if "Journal" in p]
print(f"L2 journal_paths={len(jp)} {','.join(sorted(jp))[:150]}")
crm = [p for p in paths if "CRM" in p]
print(f"L3 crm_paths={len(crm)} {','.join(sorted(crm)[:3])[:120]}")
