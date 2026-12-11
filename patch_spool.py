"""Add tenant spool to sl_outlook_addin.py (v3) - built with NL joins so no
line-ending backslashes appear inside string literals.

Evidence nb03 2026-12-11: two AuftragChSQL processes, and EVERY
Dispatch('XFakt.App') binds to the first registered client (both report
Mandant=TK). COM cannot select an instance, so one Outlook session reaches
exactly one tenant. Mails of the inactive tenant are spooled (JSONL + .msg)
and flushed via --flush when that tenant is the active client.
"""
import sys

PATH = r"C:\Code\Selectline\sl_outlook_addin.py"
NL = chr(10)
BS = chr(92)  # backslash, for the \\n escapes inside target-source literals

src = open(PATH, encoding="utf-8").read()
if "spool_path" in src:
    print("already patched")
    sys.exit(0)


def L(*lines):
    return NL.join(lines)


OLD_INSTANCE = L(
    "def _instance_for(want: str, cfg: dict):",
    '    """Live instance whose Mandant() == want, spawning one if needed."""',
)

BN = BS + "n"  # literal two-char \n as it must appear in the target source

NEW_HELPERS = L(
    "def spool_path(cfg: dict, tenant: str) -> str:",
    '    d = cfg["msg_dir"]',
    "    os.makedirs(d, exist_ok=True)",
    '    return os.path.join(d, "journal_spool_%s.jsonl" % tenant.upper())',
    "",
    "",
    "def spool_append(cfg: dict, tenant: str, row: dict) -> None:",
    "    import json as _json",
    '    with open(spool_path(cfg, tenant), "a", encoding="utf-8") as fh:',
    '        fh.write(_json.dumps(row, ensure_ascii=False) + "' + BN + '")',
    "",
    "",
    "def spool_read(cfg: dict, tenant: str) -> list:",
    "    import json as _json",
    "    p = spool_path(cfg, tenant)",
    "    if not os.path.exists(p):",
    "        return []",
    "    rows = []",
    '    with open(p, encoding="utf-8") as fh:',
    "        for line in fh:",
    "            line = line.strip()",
    "            if line:",
    "                try:",
    "                    rows.append(_json.loads(line))",
    "                except Exception:",
    "                    pass",
    "    return rows",
    "",
    "",
    "def spool_clear(cfg: dict, tenant: str, remaining: list) -> None:",
    "    import json as _json",
    "    p = spool_path(cfg, tenant)",
    "    if not remaining:",
    "        try:",
    "            os.remove(p)",
    "        except Exception:",
    "            pass",
    "        return",
    '    with open(p, "w", encoding="utf-8") as fh:',
    "        for row in remaining:",
    '            fh.write(_json.dumps(row, ensure_ascii=False) + "' + BN + '")',
    "",
    "",
    "def flush_spool(cfg: dict, tenant: str) -> list:",
    '    """Journal every spooled mail of a tenant that now has a live instance."""',
    "    rows = spool_read(cfg, tenant)",
    "    if not rows:",
    "        return []",
    "    app, err = _instance_for(tenant, cfg)",
    "    if app is None:",
    '        return [("%s: %s" % (r.get("subject", "?")[:40], err), False) for r in rows]',
    "    done, kept = [], []",
    "    for r in rows:",
    '        adress_id, matched = _find_address(app, r.get("email", ""), r.get("sender_name", ""))',
    "        if adress_id is None:",
    "            kept.append(r)",
    '            done.append("%s: keine CRM-Adresse fuer %s" % ('
    + NL +
    '                str(r.get("subject", ""))[:40], r.get("email", "")))',
    "            continue",
    "        try:",
    '            datum = dt.datetime.fromisoformat(r["datum"])',
    "        except Exception:",
    "            datum = _utc_naive(dt.datetime.now())",
    "        try:",
    "            guid = app.EMailKontaktAnlegen(int(adress_id), r.get(\"email\", \"\"),",
    '                                           str(r.get("subject", ""))[:160],',
    '                                           r.get("richtung", cfg["richtung_in"]),',
    '                                           r.get("body", "")[:8000], int(cfg["id_status"]),',
    '                                           int(cfg["privat_kontakt"]), r.get("pfad", ""),',
    "                                           datum, False)",
    "        except Exception as e:",
    "            kept.append(r)",
    '            done.append("%s: COM-Fehler %s" % (str(r.get("subject", ""))[:40], str(e)[:120]))',
    "            continue",
    "        if not guid:",
    "            kept.append(r)",
    '            done.append("%s: EMailKontaktAnlegen ohne GUID" % str(r.get("subject", ""))[:40])',
    "            continue",
    '        done.append("%s -> Adresse %s, Mandant %s, %s (gespoolt)" % ('
    + NL +
    '            str(r.get("subject", ""))[:40], adress_id, tenant, guid))',
    "    spool_clear(cfg, tenant, kept)",
    "    return [(line, True) for line in done]",
    "",
    "",
    "def _instance_for(want: str, cfg: dict):",
    '    """Live instance whose Mandant() == want, spawning one if needed."""',
)

if OLD_INSTANCE not in src:
    print("TARGET 1 NOT FOUND")
    sys.exit(1)
src = src.replace(OLD_INSTANCE, NEW_HELPERS, 1)

OLD_SKIP = L(
    "        want = _tenant_for(_mailbox_domain(mail), cfg)",
    "        app, err = _instance_for(want, cfg)",
    "        if app is None:",
    '            return False, "%s: %s" % (subject, err)',
)
NEW_SKIP = L(
    "        want = _tenant_for(_mailbox_domain(mail), cfg)",
    "        app, err = _instance_for(want, cfg)",
    "        if app is None:",
    "            incoming = _is_incoming(mail)",
    "            stamp = mail.ReceivedTime if incoming else mail.SentOn",
    '            pfad = _save_msg(mail, cfg) if cfg["save_msg"] else ""',
    "            spool_append(cfg, want, {",
    '                "email": sender, "sender_name": name, "subject": str(mail.Subject)[:160],',
    '                "body": str(mail.Body or "")[:8000],',
    '                "richtung": cfg["richtung_in"] if incoming else cfg["richtung_out"],',
    '                "datum": _utc_naive(stamp).isoformat(), "pfad": pfad,',
    "            })",
    '            return False, "%s: Mandant %s nicht aktiv -> gepoolt" % (subject, want)',
)
if OLD_SKIP not in src:
    print("TARGET 2 NOT FOUND")
    sys.exit(1)
src = src.replace(OLD_SKIP, NEW_SKIP, 1)

OLD_STATUS = L(
    "    def OnStatus(self, control):",
    "        cfg = _cfg()",
    '        text = _status_lines(cfg) + "' + BN + BN + 'Mailbox -> Mandant:' + BN + '" + \\',
    '            "' + BN + '".join("@%s -> %s" % (d, t) for d, t in cfg["tenants"].items())',
    '        _msg("SelectLine", text)',
)
NEW_STATUS = L(
    "    def OnStatus(self, control):",
    "        cfg = _cfg()",
    "        pools = []",
    '        for t in sorted(set(cfg["tenants"].values())):',
    "            n = len(spool_read(cfg, t))",
    "            if n:",
    '                pools.append("%s: %d gepoolt" % (t, n))',
    '        text = _status_lines(cfg) + ("' + BN + BN + 'Mailbox -> Mandant:' + BN + '" +',
    '            "' + BN + '".join("@%s -> %s" % (d, t) for d, t in cfg["tenants"].items()))',
    "        if pools:",
    '            text += "' + BN + BN + 'Pools:' + BN + '" + "' + BN + '".join(pools)',
    '        _msg("SelectLine", text)',
)
if OLD_STATUS not in src:
    print("TARGET 3 NOT FOUND")
    sys.exit(1)
src = src.replace(OLD_STATUS, NEW_STATUS, 1)

OLD_CLI = '    elif "--config" in sys.argv:'
NEW_CLI = L(
    '    elif "--flush" in sys.argv:',
    "        cfg = _cfg()",
    '        i = sys.argv.index("--flush")',
    "        tenants = [sys.argv[i + 1].upper()] if len(sys.argv) > i + 1 else sorted(set(cfg[\"tenants\"].values()))",
    "        for t in tenants:",
    "            res = flush_spool(cfg, t)",
    '            print("%s: %s Eintraege verarbeitet" % (t, len(res)))',
    "            for line, ok in res:",
    '                print("  %s %s" % ("OK " if ok else "FAIL", line))',
    '    elif "--config" in sys.argv:',
)
if OLD_CLI not in src:
    print("TARGET 4 NOT FOUND")
    sys.exit(1)
src = src.replace(OLD_CLI, NEW_CLI, 1)

open(PATH, "w", encoding="utf-8").write(src)
print("spool+flush patched (4 targets)")
