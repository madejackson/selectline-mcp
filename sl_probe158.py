import os
import re
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import win32com.client as wc

g = wc.gencache.EnsureDispatch("XFakt.App")
mod = type(g).__module__
m = sys.modules[mod]
src = m.__file__
lines = [ln.rstrip() for ln in open(src, encoding="utf-8") if re.search(r"def (SucheAdresse|WaehleAdresse|KontaktStatusListe|EMailKontaktAnlegen|KontaktadresseAnlegen|CreateOleAdress)\(", ln)]
open("xfakt_sigs.txt", "w", encoding="utf-8").write("\n".join(lines))
print(f"src={os.path.basename(src)} n={len(lines)}")
