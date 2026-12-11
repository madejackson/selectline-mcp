"""Offline test of the multi-tenant journal logic (no COM, no database writes).

Stubs XFakt.App per tenant and an Outlook mail, then checks:
  * mailbox domain -> tenant mapping
  * instance selection picks the app whose Mandant() matches
  * a mail for a tenant with no live instance is skipped, not misfiled
  * the payload handed to EMailKontaktAnlegen is correct (address, direction, UTC)
"""
import datetime as dt
import sys

sys.path.insert(0, r"C:\Code\Selectline")
import sl_outlook_addin as A  # noqa: E402

CFG = dict(A._cfg())
CFG["confirm"] = False
CFG["save_msg"] = False

FAILS = []


def check(name, cond, detail=""):
    print("%s %s %s" % ("PASS" if cond else "FAIL", name, detail))
    if not cond:
        FAILS.append(name)


class FakeList:
    def __init__(self, ids):
        self.ids = ids
        self.Count = len(ids)

    def AdressID(self, i):
        return self.ids[i - 1]


class FakeApp:
    def __init__(self, tenant, user="mr"):
        self.tenant = tenant
        self.user = user
        self.writes = []
        self.searched = []

    def Mandant(self):
        return self.tenant

    def Benutzer(self):
        return self.user

    def ApplicationReady(self):
        return True

    def LoginReady(self):
        return True

    def SucheAdresse(self, needle):
        self.searched.append(needle)
        return FakeList([900001])

    def EMailKontaktAnlegen(self, *a):
        self.writes.append(a)
        return "GUID-OK"


class FakeFolder:
    def __init__(self, name, parent=None):
        self.Name = name
        self._parent = parent

    def GetParent(self):
        return self._parent


class FakeRecipients:
    def __init__(self, items):
        self.items = items
        self.Count = len(items)

    def Item(self, i):
        return self.items[i - 1]


class FakeRecipient:
    def __init__(self, smtp):
        self._smtp = smtp

    class _PA:
        def __init__(self, v):
            self.v = v

        def GetProperty(self, tag):
            if tag == A.PR_SMTP_ADDRESS:
                return self.v
            raise ValueError("no prop")

    @property
    def PropertyAccessor(self):
        return FakeRecipient._PA(self._smtp)


class FakeMail:
    Class = 43

    def __init__(self, store_root, recipient_smtp, sender, subject, body="hallo"):
        self._root = FakeFolder(store_root, FakeFolder("Outlook", None))
        self.Recipients = FakeRecipients([FakeRecipient(recipient_smtp)])
        self.SenderEmailAddress = sender
        self.SenderName = "Test Absender"
        self.Subject = subject
        self.Body = body
        self.ReceivedTime = dt.datetime(2026, 12, 10, 10, 44, 0)
        self.SentOn = dt.datetime(2026, 12, 10, 9, 30, 0)

    class _PA:
        def GetProperty(self, tag):
            if tag == A.PR_SENDER_SMTP:
                return "kunde@example.com"
            raise ValueError("no prop")

    @property
    def PropertyAccessor(self):
        return self._PA()

    @property
    def Folder(self):
        return self._root


# mailbox detection: store root wins, must be an own account
class FakeAccounts:
    def __init__(self, addrs):
        self.addrs = addrs

    def __iter__(self):
        for a in self.addrs:
            class A:
                SmtpAddress = a
            yield A()


class FakeSession:
    def __init__(self, addrs):
        self.Accounts = FakeAccounts(addrs)


class FakeOutlook:
    def __init__(self, addrs):
        self.Session = FakeSession(addrs)


ACC = ["martin.raschle@asera.ch", "martin.raschle@thermokon.ch",
       "sales@asera.ch", "sales@thermokon.ch"]

for m, expect in ((FakeMail("martin.raschle@asera.ch", "martin.raschle@asera.ch",
                            "kunde@example.com", "Re: Rechnung 42312"), "ASERA"),
                  (FakeMail("martin.raschle@thermokon.ch", "martin.raschle@thermokon.ch",
                            "kunde@example.com", "Austausch Thermokon"), "TK")):
    m.Application = FakeOutlook(ACC)
    dom = A._mailbox_domain(m)
    check("mailbox %s -> %s" % (dom, expect), A._tenant_for(dom, CFG) == expect, dom)
    check("store root name", A._folder_root_name(m).lower().endswith("@" + dom),
          A._folder_root_name(m))
    check("incoming detected", A._is_incoming(m) is True)

    addin = A.SelectLineJournalAddin()

    # both tenants live: each mail goes to the matching instance only
    A.INSTANCES.clear()
    tk, asera = FakeApp("TK"), FakeApp("ASERA")
    A.INSTANCES.update({"TK": tk, "ASERA": asera})
    ok, line = addin._journal_one(m, CFG)
    hit = (asera if expect == "ASERA" else tk)
    other = (tk if expect == "ASERA" else asera)
    check("write ok", ok is True, line[:90])
    check("right instance wrote", len(hit.writes) == 1 and len(other.writes) == 0)
    check("skipped instance never searched", other.searched == [])
    if hit.writes:
        w = hit.writes[0]
        check("payload address", w[0] == 900001, str(w[0]))
        check("payload email", w[1] == "kunde@example.com", str(w[1]))
        check("richtung E (incoming)", w[3] == "E", str(w[3]))
        check("id_status", w[5] == CFG["id_status"], str(w[5]))
        check("datum UTC (09:44 for 10:44 CET)",
              w[8] == dt.datetime(2026, 12, 10, 9, 44, 0), str(w[8]))
        check("body passed", str(w[4]) == "hallo", str(w[4])[:20])

    # only the other tenant live -> refuse, do not write into the wrong tenant.
    # Stub _spawn: the offline suite must never activate the real XFakt.App.
    A._spawn = lambda want, cfg: (None, "stub: no instance for %s" % want)
    A.INSTANCES.clear()
    tk2, asera2 = FakeApp("TK"), FakeApp("ASERA")
    A.INSTANCES["TK" if expect == "ASERA" else "ASERA"] = (tk2 if expect == "ASERA" else asera2)
    ok2, line2 = addin._journal_one(m, CFG)
    check("refuses wrong tenant", ok2 is False, line2[:80])
    check("no write in other tenant", (asera2 if expect == "TK" else tk2).writes == [])

# login credential lookup
sec = {"SL_USER": "mr", "SL_PASSWORD": "pw", "TK_USER": "mr_tk", "TK_PASSWORD": "pw_tk"}
u, p = A._login_credentials(CFG, "TK", sec)
check("TK creds use TK_USER", (u, p) == ("mr_tk", "pw_tk"), str((u, p)))
u2, p2 = A._login_credentials(CFG, "ASERA", sec)
check("ASERA falls back to SL_USER", (u2, p2) == ("mr", "pw"), str((u2, p2)))

print("\n%d failures" % len(FAILS))
sys.exit(1 if FAILS else 0)
