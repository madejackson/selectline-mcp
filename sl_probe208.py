import json

d = json.load(open("swagger_v1.json", encoding="utf-8"))
paths = list(d["paths"])


def seg(p):
    parts = [x for x in p.split("/") if x]
    return parts[-1] if parts else p


def verb(p):
    return ",".join(sorted(k.upper() for k in d["paths"][p]))


kontakt = [p for p in paths if "kontakt" in p.lower()]
crm = [p for p in paths if "crm" in p.lower()]
adress = [p for p in paths if "adress" in p.lower()]
journal = sorted(p for p in paths if "journal" in p.lower())
print(f"A n={len(paths)} kontakt={len(kontakt)} crm={len(crm)} adress={len(adress)} journal={len(journal)}")
print("B jr=" + "; ".join(f"{verb(p)}:{seg(p)}" for p in journal)[:150])
print("C crm=" + "; ".join(f"{verb(p)}:{seg(p)}" for p in crm)[:140])
print("D kon=" + "; ".join(f"{verb(p)}:{seg(p)}" for p in kontakt)[:140])
