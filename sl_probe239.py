import os

base = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Python", "Python312", "Lib",
                    "site-packages", "win32com", "gen_py")
init = None
for root, dirs, files in os.walk(base):
    for f in files:
        p = os.path.join(root, f)
        try:
            txt = open(p, encoding="utf-8", errors="replace").read()
        except Exception:
            continue
        if "FeldListe" in txt and "CLSIDToClassMap" in txt:
            init = p
            break
    if init:
        break
if not init:
    print("A noinit")
else:
    txt = open(init, encoding="utf-8", errors="replace").read()
    lines = [ln.strip() for ln in txt.splitlines() if "FeldListe" in ln]
    print(f"A init={os.path.basename(init)} n={len(lines)}")
    print("B " + (lines[0][:110] if lines else ""))
