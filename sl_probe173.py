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
            items.append((req.get("method", "GET"), path.split("?")[0], req.get("body", {})))
        for v in node.values():
            walk(v)
    elif isinstance(node, list):
        for v in node:
            walk(v)


walk(d)
J = [(m, p, b) for m, p, b in items if "journal" in p.lower()]
print("jpaths=" + str(len(J)) + " " + "; ".join(sorted({f"{m} {p.split('slmobileApi')[-1]}" for m, p, b in J})[:4])[:150])

cand = [x for x in J if x[0] == "POST" and "link" not in x[1].lower() and "attach" not in x[1].lower()]
if cand:
    m, p, b = cand[0]
    raw = json.dumps(b, ensure_ascii=False)
    open("jbody.txt", "w", encoding="utf-8").write(raw)
    print("body_path=" + p.split("slmobileApi")[-1] + " bytes=" + str(len(raw)))
else:
    print("body_path=NONE")
