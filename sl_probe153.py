import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

app = wc.Dispatch("XFakt.App")
names = sorted(n for n in dir(app) if not n.startswith("_"))
hits = [n for n in names if n.lower() in ("login", "signout", "mandant", "dbserver", "database", "server",
                                         "adressliste", "adresslist", "journal", "kontakt", "beleg",
                                         "positive", "id", "init", "start", "connect", "username", "user")]
print("N=" + str(len(names)) + " HITS=" + ",".join(hits))
