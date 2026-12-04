import os

path = None
for root, dirs, files in os.walk(os.path.join(os.environ.get("LOCALAPPDATA", ""), "Python", "Python312",
                                              "Lib", "site-packages", "win32com", "gen_py")):
    if "IApp.py" in files:
        path = os.path.join(root, "IApp.py")
        break
if not path:
    print("A nofile")
else:
    lines = [ln.strip() for ln in open(path, encoding="utf-8", errors="replace")
             if ln.strip().startswith("def ") and any(k in ln for k in ("Liste", "Create", "Feld"))]
    open("factories.txt", "w", encoding="utf-8").write(
        "\n".join(l.replace("defaultNamedNotOptArg", "REQ").replace("defaultNamedOptArg", "OPT") for l in lines))
    print(f"A n={len(lines)}")
    print("B " + (lines[0][:100] if lines else ""))
