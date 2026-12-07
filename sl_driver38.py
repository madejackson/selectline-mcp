r"""Read the COM record for the sender e-mail: EMailKontaktSuchen(EMail, Richtung).

Earlier probe: EMailKontaktSuchen('arnaud.frossard@sauter-bc.ch', 1) returned a list with
n=1 in mandant SL_MTK - so the person EXISTS in the e-mail journal index even though
ADRESS.EMail is NULL. Enumerate that record's properties (id, address link, subject,
date, direction) read-only. Short output.

Run: venv/Scripts/python.exe sl_driver38.py
"""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

EMAIL = "arnaud.frossard@sauter-bc.ch"
SUBJ = "Offre OF314302"
out = []


def add(s):
    out.append(str(s)[:140])


import win32com.client as wc

app = wc.Dispatch("XFakt.App")
for mandant in ("SL_MTK", "SL_MASERA"):
    try:
        app.MandantWechseln(mandant)
    except Exception as exc:
        add(f"{mandant} MW err {str(exc)[:24]}")
    for richtung in (1, 0, -1):
        try:
            res = app.EMailKontaktSuchen(EMAIL, richtung)
            n = len(res) if res is not None else -1
            add(f"{mandant} R{richtung} n={n}")
            if res:
                r = res[0]
                props = {}
                for nm in dir(r):
                    if nm.startswith("_"):
                        continue
                    try:
                        v = getattr(r, nm)
                    except Exception:
                        continue
                    if callable(v):
                        continue
                    props[nm] = str(v)[:24]
                add(f"{mandant} R{richtung} keys={','.join(list(props)[:12])}")
                add(f"{mandant} R{richtung} vals=" +
                    "; ".join(f"{k}={v}" for k, v in list(props.items())[:8])[:110])
        except Exception as exc:
            add(f"{mandant} R{richtung} err {str(exc)[:34]}")
    try:
        res = app.EMailKontaktSuchenSubjekt(SUBJ, 1)
        add(f"{mandant} subj n={len(res) if res is not None else -1}")
        if res:
            r = res[0]
            add(f"{mandant} subj vals=" + "; ".join(
                f"{nm}={str(getattr(r, nm))[:22]}" for nm in dir(r)
                if not nm.startswith("_") and not callable(getattr(r, nm, None)))[:120])
    except Exception as exc:
        add(f"{mandant} subj err {str(exc)[:30]}")
print(" | ".join(out)[:1400], flush=True)
