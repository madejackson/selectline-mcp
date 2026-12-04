import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

app = wc.Dispatch("XFakt.App")
names = sorted(n for n in dir(app) if not n.startswith("_"))
print("IAPP_COUNT=" + str(len(names)))
for i in range(0, len(names), 40):
    print("B" + str(i // 40) + " " + ",".join(names[i:i + 40]))
