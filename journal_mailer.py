"""Archive Outlook e-mails into SelectLine journals (Journaldatensatz) via the Mobile API.

Why this exists: SelectLine's Outlook plugin journals e-mails automatically, but it is
bound to ONE mandant (tenant) per installation. Asera runs ASERA (Asera AG) and TK
(Thermokon) side by side, so the plugin cannot journal both mailboxes at once. This
script replaces that piece: it reads mail from Outlook locally (COM, read-only), picks
the mandant from the recipient mailbox, and writes the journal through the API.

Runs on nb03 (Windows, Outlook desktop, pywin32). Read-only against Outlook; writes
only journal entries + one .eml attachment each, through the SelectLine API.

Flow per mail
  1. locate the item in Outlook (store = mailbox prefix, e.g. support@asera.ch)
  2. export the full item as .eml (body + attachments, byte-identical round trip)
  3. resolve tenant from the recipient address (TENTANT_MAP)
  4. resolve the anchor: SelectLine journals attach to *documents*, not addresses
     (POST /Customers/.../Journals = 405), so the anchor is a documentKey.
     Address is looked up by sender company/e-mail, then its most recent document.
     No address/document  -> ANCHOR_FALLBACK document, and the journal says so.
  5. POST /Documents/<key>/Journals  -> JournalIdentifier
  6. POST /Journals/<id>/Attachments (multipart .eml), verify sha256 of GET-back
  7. record the message id in a state file, so re-runs are idempotent

Journal field limits (verified against SL_MASERA.dbo.JOURNAL):
  Bezeichnung (Label) nvarchar(80)  -> truncated to 80, longer text goes in Text
  Text              nvarchar(max)
  KontaktartenID    6 = 'E-Mail (Eingang)'  (CRM_KONTAKTARTEN)
  StatusID          4 = 'in Bearbeitung'    (CRM_STATUS)
The API has no DELETE for journals (405), so entries are append-only: keep the label
short and the text self-describing.

Tenants: the API session is bound to the mandant configured for the API user in the
SelectLine Backend Manager. /Login accepts no tenant field and /Tenants/{db} is
GET-only, so multi-tenant = one API user per mandant. Configure
  SL_USER_<TENANT> / SL_PASSWORD_<TENANT>   (e.g. SL_USER_TK / SL_PASSWORD_TK)
and a tenant is journalled with its own login. Missing credentials -> that tenant is
reported as skipped, nothing is written to the wrong mandant.

Usage
  python journal_mailer.py --selftest
  python journal_mailer.py --entry-id <outlook entry id> --tenant ASERA
  python journal_mailer.py --subject "Touch-Display" --mailbox support@asera.ch
  python journal_mailer.py --watch            # poll the watched mailboxes
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import ssl
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
from pathlib import Path

# --------------------------------------------------------------------------- config
BASE = os.environ.get("SL_API_BASE", "https://dc01/slmobileApi").rstrip("/")
APP_KEY = os.environ.get("SL_APP_KEY", "neo-API")
TIMEOUT = float(os.environ.get("SL_TIMEOUT", "40"))
TLS_VERIFY = os.environ.get("SL_TLS_VERIFY", "0") == "1"
LABEL_MAX = 80                       # JOURNAL.Bezeichnung is nvarchar(80)
CONTACT_KIND_INCOMING_MAIL = 6       # CRM_KONTAKTARTEN.ID
STATUS_IN_PROGRESS = 4               # CRM_STATUS.ID

# Mailbox prefix -> mandant name as reported by GET /Tenants.
TENANT_MAP = {
    "support@asera.ch": "ASERA",
    "sales@asera.ch": "ASERA",
    "info@asera.ch": "ASERA",
    "martin.raschle@asera.ch": "ASERA",
    "support@thermokon.ch": "TK",
    "sales@thermokon.ch": "TK",
    "info@thermokon.ch": "TK",
    "martin.raschle@thermokon.ch": "TK",
}
WATCH_MAILBOXES = ("support@asera.ch", "support@thermokon.ch")
# Document to hang the journal on when no address/document match exists.
ANCHOR_FALLBACK = os.environ.get("SL_JOURNAL_ANCHOR", "R110020")
STATE_PATH = Path(os.environ.get("SL_JOURNAL_STATE",
                                 str(Path.home() / ".sl_journal_state.json")))
PILOT_DIR = Path(os.environ.get("SL_JOURNAL_EML_DIR",
                                str(Path.home() / ".sl_journal_eml")))


def _load_secrets() -> None:
    """secrets.env next to this script: SL_USER/SL_PASSWORD/SL_APP_KEY plus
    optional per-tenant SL_USER_<TENANT>/SL_PASSWORD_<TENANT>."""
    for candidate in (Path(__file__).with_name("secrets.env"),
                      Path(os.environ.get("SL_SECRETS", "/nonexistent"))):
        if not candidate.exists():
            continue
        global APP_KEY
        for line in candidate.read_text(encoding="utf-8").splitlines():
            if "=" not in line or line.startswith("#"):
                continue
            k, v = line.split("=", 1)
            k, v = k.strip(), v.strip()
            if k == "SL_APP_KEY":
                APP_KEY = v
            elif k.startswith("SL_"):
                os.environ.setdefault(k, v)
        break


def tenant_credentials(tenant: str) -> tuple[str, str] | None:
    """Credentials for a mandant. Per-tenant first, else the default pair
    (which is bound to the default mandant only)."""
    suf = tenant.upper()
    user = os.environ.get(f"SL_USER_{suf}")
    pw = os.environ.get(f"SL_PASSWORD_{suf}")
    if user and pw:
        return user, pw
    if tenant == os.environ.get("SL_DEFAULT_TENANT", "ASERA"):
        u, p = os.environ.get("SL_USER"), os.environ.get("SL_PASSWORD")
        return (u, p) if u and p else None
    return None


# --------------------------------------------------------------------------- api
class Api:
    def __init__(self, tenant: str, creds: tuple[str, str]) -> None:
        self.tenant = tenant
        self.user, self.password = creds
        self.token: str | None = None

    def _ctx(self) -> ssl.SSLContext:
        ctx = ssl.create_default_context()
        if not TLS_VERIFY:
            ctx.check_hostname = False
            ctx.verify_mode = ssl.CERT_NONE
        return ctx

    def raw(self, method: str, path: str, data: bytes | None = None,
            ctype: str = "application/json") -> tuple[int, bytes]:
        headers = {"Accept": "application/json"}
        if ctype:
            headers["Content-Type"] = ctype
        if self.token:
            headers["Authorization"] = self.token
        req = urllib.request.Request(BASE + path, data=data, headers=headers, method=method)
        try:
            with urllib.request.urlopen(req, timeout=TIMEOUT, context=self._ctx()) as r:
                return r.status, r.read()
        except urllib.error.HTTPError as e:
            try:
                return e.code, e.read(1000)
            except Exception:  # noqa: BLE001
                return e.code, b""
        except Exception as e:  # noqa: BLE001
            return 0, f"{type(e).__name__}: {e}".encode()

    def login(self, force: bool = False) -> dict:
        if self.token and not force:
            return {"ok": True, "cached": True}
        st, body = self.raw("POST", "/Login",
                            data=json.dumps({"username": self.user,
                                             "password": self.password,
                                             "AppKey": APP_KEY}).encode())
        if st != 200:
            return {"ok": False, "status": st, "body": body.decode("utf-8", "replace")[:300]}
        try:
            tok = json.loads(body)["AccessToken"]
        except (json.JSONDecodeError, KeyError):
            return {"ok": False, "status": st, "why": "no AccessToken in response"}
        self.token = f"LoginId {tok}"
        st2, body2 = self.raw("GET", "/Tenants")
        names: list[str] = []
        if st2 == 200:
            try:
                names = [t.get("Name", "") for t in json.loads(body2)]
            except json.JSONDecodeError:
                names = []
        if names and self.tenant not in names:
            return {"ok": False, "why": f"login works but tenant {self.tenant} not in {names}"}
        return {"ok": True, "tenants": names}

    def get_json(self, path: str) -> tuple[int, object]:
        st, body = self.raw("GET", path)
        if st != 200:
            return st, body.decode("utf-8", "replace")[:300]
        try:
            return st, json.loads(body)
        except json.JSONDecodeError:
            return st, body.decode("utf-8", "replace")[:300]

    # ---- address / anchor resolution -------------------------------------------
    def find_address(self, needle: str) -> dict | None:
        """Company name or e-mail fragment -> customer/supplier/prospect record."""
        safe = needle.strip()
        if not safe:
            return None
        for path, filt in (
            ("/Customers", f"CompanyName like '%{safe}%'"),
            ("/Customers", f"EMailAddress like '%{safe}%'"),
            ("/Suppliers", f"CompanyName like '%{safe}%'"),
            ("/Suppliers", f"EMailAddress like '%{safe}%'"),
            ("/Prospects", f"CompanyName like '%{safe}%'"),
        ):
            q = urllib.parse.urlencode({"$filter": filt, "limit": 3})
            st, data = self.get_json(f"{path}?{q}")
            if st == 200 and isinstance(data, list) and data:
                return {"kind": path.strip("/"), "record": data[0]}
        return None

    def document_for_address(self, number: str, kind: str) -> str | None:
        """Most recent documentKey for an address number."""
        st, data = self.get_json(f"/{kind}?limit=100")
        if st != 200 or not isinstance(data, list):
            return None
        docs = [d for d in data if str(d.get("AddressNumber", "")) == str(number)]
        if not docs:
            st, data = self.get_json("/Documents?limit=100")
            if st != 200 or not isinstance(data, list):
                return None
            docs = [d for d in data if str(d.get("AddressNumber", "")) == str(number)]
        if not docs:
            return None
        docs.sort(key=lambda d: d.get("Date") or "", reverse=True)
        d = docs[0]
        return f"{d.get('KindFlag')}{d.get('Number')}"

    def find_document(self, text: str) -> str | None:
        """Document key from a number mentioned in the mail (e.g. 'RE123456', '123456')."""
        m = re.search(r"\b([A-Z]{1,3}\d{5,7})\b", text)
        if not m:
            return None
        key = m.group(1)
        st, _ = self.get_json(f"/Documents/{key}")
        return key if st == 200 else None

    # ---- write ------------------------------------------------------------------
    def journal(self, anchor_key: str, label: str, text: str, sent_iso: str) -> str | None:
        payload = {
            "Date": sent_iso,
            "ContactKindIdentifier": CONTACT_KIND_INCOMING_MAIL,
            "StatusId": STATUS_IN_PROGRESS,
            "Cycle": "None",
            "CategoryId": 0,
            "Label": label[:LABEL_MAX],
            "Text": text,
            "IsPrivateContact": False,
        }
        st, body = self.raw("POST", f"/Documents/{anchor_key}/Journals",
                            data=json.dumps(payload).encode())
        if st != 201:
            raise RuntimeError(f"POST journal -> {st}: {body.decode('utf-8', 'replace')[:300]}")
        return json.loads(body)["JournalIdentifier"]

    def attach(self, journal_id: str, filename: str, content: bytes) -> int:
        boundary = "----slj" + uuid.uuid4().hex
        head = (f"--{boundary}\r\n"
                f'Content-Disposition: form-data; name="file"; filename="{filename}"\r\n'
                f"Content-Type: message/rfc822\r\n\r\n").encode()
        body = head + content + f"\r\n--{boundary}--\r\n".encode()
        st, resp = self.raw("POST", f"/Journals/{journal_id}/Attachments",
                            data=body, ctype=f"multipart/form-data; boundary={boundary}")
        if st != 201:
            raise RuntimeError(f"POST attachment -> {st}: {resp.decode('utf-8', 'replace')[:300]}")
        aid = json.loads(resp)["AttachmentId"]
        st, got = self.raw("GET", f"/Journals/{journal_id}/Attachments/{aid}")
        if st != 200 or hashlib.sha256(got).hexdigest() != hashlib.sha256(content).hexdigest():
            raise RuntimeError(f"attachment round-trip mismatch (status {st}, {len(got)} bytes)")
        return aid


# --------------------------------------------------------------------------- outlook
def outlook_store(mailbox: str):
    import win32com.client  # noqa: PLC0415  nb03 only

    app = win32com.client.Dispatch("Outlook.Application")
    for store in app.Session.Stores:
        if (store.DisplayName or "").lower() == mailbox.lower():
            return store
    raise LookupError(f"no Outlook store named {mailbox}")


def walk(folder, path):
    yield folder, path
    for sub in folder.Folders:
        yield from walk(sub, f"{path}/{sub.Name}")


def inbox(store):
    root = store.GetRootFolder()
    for f, p in walk(root, store.DisplayName):
        if (f.Name or "") == "Posteingang":
            return f, p
    raise LookupError(f"no inbox in {store.DisplayName}")


def export_eml(item, dest: Path) -> Path:
    dest.mkdir(parents=True, exist_ok=True)
    stamp = item.SentOn.strftime("%Y%m%dT%H%M%S")
    out = dest / f"{stamp}-{_slug(item.Subject)}.eml"
    item.SaveAs(str(out), 9)          # 9 = olEML, full content incl. attachments
    return out


def _slug(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "-", (text or "mail")).strip("-")[:40] or "mail"


def find_items(store, *, subject: str | None, entry_id: str | None,
               mailbox_prefix: str | None = None) -> list:
    folder, _ = inbox(store)
    out = []
    for item in folder.Items:
        try:
            if entry_id:
                if item.EntryID == entry_id:
                    out.append(item)
                    break
                continue
            subj = item.Subject or ""
            if subject and subject.lower() not in subj.lower():
                continue
            if mailbox_prefix:
                to = (item.To or "") + ";" + (item.CC or "")
                if mailbox_prefix.lower() not in to.lower():
                    continue
            out.append(item)
        except Exception:  # noqa: BLE001
            continue
    return out


# --------------------------------------------------------------------------- journaling
def _sent_iso(item) -> str:
    sent = getattr(item, "SentOn", None)
    if sent is None:
        return time.strftime("%Y-%m-%dT%H:%M:%S+01:00")
    try:
        return sent.strftime("%Y-%m-%dT%H:%M:%S+01:00")   # SelectLine wants offset form
    except Exception:  # noqa: BLE001
        return str(sent)


def build_text(item, tenant: str, anchor: str, anchor_note: str, eml_name: str) -> str:
    body = re.sub(r"<[^>]+>", " ", item.Body or "")
    body = re.sub(r"[ \t]+", " ", body).strip()[:1800]
    sender = item.SenderEmailAddress or item.SenderName or "?"
    lines = [
        f"Archiviert aus Outlook, Postfach {item.GetAccount().DisplayName if hasattr(item, 'GetAccount') else '?'}",
        f"Von: {sender}",
        f"An: {item.To or ''}" + (f" | CC: {item.CC}" if item.CC else ""),
        f"Gesendet: {_sent_iso(item)} | Betreff: {item.Subject or ''}",
        "",
        body,
        "",
        f"Originalmail (inkl. Anhange) als {eml_name} im Journal abgelegt, sha256-pruefbar.",
        f"Mandant: {tenant}. {anchor_note}",
    ]
    return "\n".join(lines)[:60000]


def journal_one(api: Api, item, eml_path: Path, tenant: str) -> dict:
    sender_domain = ""
    email = item.SenderEmailAddress or ""
    if "@" in email:
        sender_domain = email.split("@", 1)[1]
    company = (item.SenderName or "").split("<")[0].strip()
    company_key = company.split(",")[0].strip() or sender_domain.split(".")[0]

    anchor_note = ""
    anchor = None
    addr = api.find_address(company_key) or (api.find_address(sender_domain.split(".")[0])
                                             if sender_domain else None)
    if addr:
        rec = addr["record"]
        anchor = api.document_for_address(str(rec.get("Number", "")), addr["kind"])
        if anchor:
            anchor_note = (f"Adresse {addr['kind']} Nr. {rec.get('Number')} "
                           f"({rec.get('CompanyName') or rec.get('Name')}) gefunden, "
                           f"Anker = Beleg {anchor}.")
        else:
            anchor_note = (f"Adresse {addr['kind']} Nr. {rec.get('Number')} vorhanden, "
                           f"kein Beleg; API kann Journal nicht an Adressen heften.")
    if not anchor:
        anchor = api.find_document(item.Subject or "")
        if anchor:
            anchor_note = f"Belegnummer aus der Mail uebernommen: {anchor}."
    if not anchor:
        anchor = ANCHOR_FALLBACK
        anchor_note = (f"Keine passende Adresse/Belegnummer ({company_key or sender_domain}); "
                       f"Anker {anchor} = Standard. Adresse in SelectLine anlegen, dann "
                       f"Anker auf echten Beleg stellen.")

    label = f"E-Mail {_sent_iso(item)[:10]} {company_key[:22]}: {(item.Subject or '').strip()}"
    text = build_text(item, tenant, anchor, anchor_note, eml_path.name)
    jid = api.journal(anchor, label, text, _sent_iso(item))
    aid = api.attach(jid, eml_path.name, eml_path.read_bytes())
    return {"journal_id": jid, "attachment_id": aid, "anchor": anchor,
            "tenant": tenant, "subject": item.Subject}


def load_state() -> dict:
    if STATE_PATH.exists():
        try:
            return json.loads(STATE_PATH.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            return {}
    return {}


def save_state(state: dict) -> None:
    STATE_PATH.parent.mkdir(parents=True, exist_ok=True)
    STATE_PATH.write_text(json.dumps(state, indent=1, ensure_ascii=False), encoding="utf-8")


def process(mailbox: str, *, subject: str | None = None, entry_id: str | None = None,
            tenant: str | None = None, force: bool = False) -> list[dict]:
    state = load_state()
    store = outlook_store(mailbox)
    items = find_items(store, subject=subject, entry_id=entry_id)
    results = []
    for item in items:
        key = item.EntryID
        if key in state and not force:
            results.append({"skipped": "already journalled", "entry_id": key})
            continue
        resolved = tenant or TENANT_MAP.get(mailbox.lower())
        if not resolved:
            results.append({"skipped": f"no tenant mapping for {mailbox}", "entry_id": key})
            continue
        creds = tenant_credentials(resolved)
        if not creds:
            results.append({"skipped": f"no API credentials for tenant {resolved} "
                                       f"(set SL_USER_{resolved}/SL_PASSWORD_{resolved})",
                            "entry_id": key})
            continue
        api = Api(resolved, creds)
        lg = api.login()
        if not lg.get("ok"):
            results.append({"skipped": f"login {resolved}: {lg.get('why', lg)}",
                            "entry_id": key})
            continue
        eml = export_eml(item, PILOT_DIR / resolved)
        try:
            res = journal_one(api, item, eml, resolved)
        except RuntimeError as e:
            results.append({"error": str(e), "entry_id": key, "eml": str(eml)})
            continue
        state[key] = {"journal_id": res["journal_id"], "attachment_id": res["attachment_id"],
                      "tenant": resolved, "subject": item.Subject,
                      "at": time.strftime("%Y-%m-%dT%H:%M:%S")}
        save_state(state)
        results.append(res)
    return results


def selftest() -> int:
    _load_secrets()
    print("base:", BASE, "app_key:", APP_KEY)
    print("state:", STATE_PATH)
    for tenant in ("ASERA", "TK"):
        creds = tenant_credentials(tenant)
        if not creds:
            print(f"tenant {tenant}: NO credentials (SL_USER_{tenant}/SL_PASSWORD_{tenant})")
            continue
        api = Api(tenant, creds)
        lg = api.login(force=True)
        if not lg.get("ok"):
            print(f"tenant {tenant}: login failed {lg}")
            continue
        st, data = api.get_json("/Tenants")
        names = [t.get("Name") for t in data] if isinstance(data, list) else data
        print(f"tenant {tenant}: login ok, /Tenants {st} -> {names}")
        st, data = api.get_json(f"/Documents/{ANCHOR_FALLBACK}")
        ok = st == 200
        print(f"tenant {tenant}: anchor {ANCHOR_FALLBACK} -> {st} {'ok' if ok else 'NOT VISIBLE'}")
        st, data = api.get_json("/Journals?limit=1")
        first = (data[0].get("Label") if isinstance(data, list) and data else str(data)[:120])
        print(f"tenant {tenant}: /Journals first label: {first}")
    print("DONE")
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--selftest", action="store_true")
    ap.add_argument("--mailbox", default="support@asera.ch")
    ap.add_argument("--subject")
    ap.add_argument("--entry-id")
    ap.add_argument("--tenant")
    ap.add_argument("--watch", action="store_true", help="poll WATCH_MAILBOXES")
    ap.add_argument("--force", action="store_true", help="ignore the dedup state")
    ap.add_argument("--interval", type=int, default=860, help="watch poll seconds")
    args = ap.parse_args()

    if args.selftest:
        return selftest()

    _load_secrets()
    if args.watch:
        while True:
            for mb in WATCH_MAILBOXES:
                try:
                    out = process(mb, force=args.force)
                except Exception as e:  # noqa: BLE001
                    print(f"[{mb}] error {type(e).__name__}: {e}", flush=True)
                    continue
                for r in out:
                    print(f"[{mb}] {json.dumps(r, ensure_ascii=False)}", flush=True)
            time.sleep(args.interval)
        return 0

    out = process(args.mailbox, subject=args.subject, entry_id=args.entry_id,
                  tenant=args.tenant, force=args.force)
    for r in out:
        print(json.dumps(r, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
