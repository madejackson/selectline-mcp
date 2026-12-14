# SelectLine integration notes (dc01 / nb03)

## Mail routing (Outlook MCP on nb03)
- French offer/quote mail lives in the **thermokon** stores: use folder paths like
  `sales@thermokon.ch/Posteingang`, `martin.raschle@thermokon.ch/Posteingang`.
  Searching `Posteingang` (asera.ch default) returns 0 hits.
- Subject search needs the numeric offer token (`314302`); FTS covers cached items only.

## Vendor Outlook add-in = tenant-per-connection (verified 2026-12-11)
- Registered: HKCU `Outlook\Addins\SelectLine.OutlookAddin.WawiCRM`, LoadBehavior 3,
  Manifest `C:\Program Files (x86)\SelectLine\OutlookAddInAuftragCRM\SelectLine.OutlookAddin.WawiCRM.vsto|vstolocal`
  → **VSTO/.NET**, not native. DLLs there: `SelectLine.OutlookAddIn.WawiCRMIntern.dll`
  (logic), `Interop.XFakt.dll`, `SelectLine.Basis.dll`.
- `WawiCRMIntern.dll` strings: `VerbindeMandant`, `get_WawiMandant`/`set_WawiMandant`,
  `textBoxMandant`, `buttonMandant`/`ButtonMandant_Click`, `SLZuordnen`,
  `KontaktZuordnungen.CRMAdressIdHinzufuegen`, `InterneAutomatischeZuordnung`
  → the add-in opens **its own connection per Mandant** and has a tenant UI.
- Config is stored **per tenant**: `\\dc01\selectline$\SL\SYSTEM\MTK\Outlookmara.ini`
  and `\\dc01\selectline$\SL\SYSTEM\MASERA\Outlookmara.ini` (mapping blobs, key `CR<id>`).
- `SelectLine.Basis.dll` strings: `CommandLineProcess`, `BuildCommand`,
  `BindPortPerProcess`, `InstanceLocker`, `CreateInstance`, `ReleaseInstance`,
  `OpenSession`, `ProcessWasStopped`, `DefaultMaxLoginTime`
  → it launches client processes itself and locks one instance per tenant/port.
- `IApp` has **no** tenant-selection method: `Login(Name, Passwort)`, `LoginIntern(Schluessel)`,
  `LoginReady()`, `Mandant()`, `Benutzer()`, `SQLServer`, `CreateQuery(ADataBaseName)`.
  Tenant comes from the client process, never from COM.
- `GetActiveObject('XFakt.App')` → `MK_E_UNAVAILABLE` (client does not register in the ROT),
  so COM activation spawns a process; that is why one session serves exactly one tenant.
- Client CLI: no `/mandant`-style switch in `AuftragChSQL.exe` (only `AutoLogin`,
  `TMandantPrefix`, Chromium noise). 64-bit `py -3.12` COM activation starts
  `SelectLine\SelectLineClient.exe /COM` — best launch-arg candidate, unverified.
  Use `sl_discover_args()` on nb03 to read a running client's command line.

## Multi-tenant routing (deployed + verified on nb03, 2026-12-14)
Source of truth: repo `madejackson/selectline-mcp` (nb03 downloads files per
commit SHA — raw.githubusercontent `main` is CDN-cached, pin the SHA).
`sl_com_mcp.py` is patched by `apply_patch.py` (18 anchors + 2 slices, asserted
against the original file; `--check` writes nothing; `.bak` backup).

Tenant ↔ database ↔ mailbox:
  TK    = SL_MTK    ← @thermokon.ch   (CRM_ADRESSEN 8719 rows)
  ASERA = SL_MASERA ← @asera.ch, @doz.abbts.ch   (CRM_ADRESSEN 24097 rows)
  default tenant: TK. Mapping lives in `tenants.json['accounts']`.

COM reality (nb03 2026-12-11/14): activation binds the FIRST registered client
process, so a COM session serves exactly ONE Mandant. Therefore:
- `Pool.connect(alias)` verifies `app.Mandant()`; a mismatch raises
  `TenantNotActive(want, active)` — never writes into the wrong Mandant.
- `connect('')` = "whatever the client is logged into" (no enforcement).
- A journal request for a non-active tenant is SPOOLED as JSONL
  (`%LOCALAPPDATA%\SelectLineJournal\journal_spool_<TENANT>.jsonl`) and flushed
  by `sl_flush_spool(mandant, confirm=true)` once that tenant's client is active.
  Failed rows stay queued.
- SQL is routed per tenant db; unmapped tenant → env fallback, never a wrong db.

Live verification 2026-12-14 (client pid 16852, session TK):
  sl_active_mandant → TK
  sl_status('ASERA') → refused: "mandant 'ASERA' is not active (client session is 'TK')"
  sl_attach_email(..., confirm=true, mandant='ASERA') → {'spooled': True,
      'active_mandant': 'TK'} (nothing written)
  sl_flush_spool('ASERA', true) → {'flushed': 0, 'queued': 1,
      'error': 'client is on TK, spool is for ASERA'}
  sl_select(..., 'TK') / (..., 'ASERA') → 8719 / 24097 rows (right databases)
  offline test_sl_tenants.py → 10/10 PASS

Tools added: `sl_tenants_list`, `sl_active_mandant`, `sl_route_mail`,
`sl_flush_spool`, `sl_ensure_mandant`, `sl_discover_args`, `sl_start_client`. All
existing tools take `mandant: str = ""` (empty = active client session for COM,
default tenant for SQL). MCP process must be restarted for the new tools to appear.

## Auto-start of tenant clients (deployed 2026-12-14, repo ae2eeae)
Vendor launch switch **verified**: `AuftragChSQL.exe M:<MANDANT>` (nb03 pid 40840
ran `M:ASERA`); no argument = interactive login dialog, tenant unknown to us.
`sl_tenants.running_clients()` reads pid + `M:` argument from Win32_Process.

`_connect(mandant, take_over=False)` flow:
  1. bind the tenant if it owns the session.
  2. TenantNotActive → read the session's tenant via COM; spawn `M:<alias>` only
     if the session is provably not the target (an argless client may already
     serve it — never launch a duplicate), then retry the bind.
  3. A foreign client owns the session → `take_over=True` closes those processes
     (closes the user's ERP windows!) and binds the target. Without it the caller
     spools. Ask the user before take_over.

`Pool.plan_for(alias)` classifies clients: target / unknown (no `M:` arg, COM
decides) / other. `ensure_launch()` is non-destructive (launch only);
`ensure(confirm=True)` also closes foreign clients. Live nb03 check (TK session,
ASERA client running): `sl_ensure_mandant('ASERA')` → `need_launch: False`,
`com_bound: TK`, `unknown: [16852]`, hint "ask the user, then take_over=true" —
no duplicate client spawned.

Gotcha: `_state()` still reads `_login_ok`, so the patch keeps the
`_app`/`_login_ok` module globals next to `CFG`/`_pool`.

## SQL (read-only; writes blocked)
`DRIVER={ODBC Driver 17 for SQL Server};SERVER=dc01\SELECTLINE;Database=SL_MTK;Trusted_Connection=yes;`
Databases: `SL_MTK`, `SL_MASERA`, `SL_Daten`, `ShipXpert`.
- `ADRESS`: `ADRESS_ID, Adresse, Adresstyp, Briefanrede, Anrede, Titel, Vorname, Name,
  Zusatz[2,3], Strasse, Land, PLZ, Ort, Postfach[...], Telefon[2,3], Fax, EMail, HomePage, Firma`.
  **No** `ADRESS_BK`, **no** `EMAILADRESSE`, **no** `NAME1` — use `EMail`, `Firma`, `Name`.
- `CRM_KONTAKTE` (27 cols): `CRM_KONTAKTE_ID, ID, CRM_AdressenID, CRM_KontaktartenID,
  CRM_StatusID, Bezeichnung, Datum, Text, Privatkontakt, FreierText1/2, FreieZahl1-4, FreiesDatum1/2...`
  **No** `Betreff`, **No** `Kontaktart`, **No** `KontaktDatum`, **No** `KontaktID`,
  **No** `CRM_AdressenID`-named `AdressID` — use `Bezeichnung` / `Datum` / `CRM_AdressenID`.
- `CRM_KONTAKTARTEN`: **no** `KontaktartID` column (probe `ID`, `Kontaktart`).
- Sauter Building Control Schweiz SA = `SL_MTK` `ADRESS_ID 126` (Basel; `EMail` is NULL →
  `SucheAdresse('arnaud.frossard@sauter-bc.ch')` cannot find it; `Frossard` is not an
  `ADRESS` row at all, so the add-in also failed to recognise the address).

## COM (XFakt.App) — the only write path
- ProgID `XFakt.App`, CLSID `{2D5F94E3-E945-11D3-939F-0080C8FA308C}`,
  LocalServer32 (WOW6432Node) = `C:\PROGRA~2\SELECT~1\AUFTRA~1.EXE` → **32-bit**: use
  `C:\Code\Selectline\venv\Scripts\python.exe` (32-bit). `py -3.12` is 64-bit and launches
  `SelectLine\SelectLineClient.exe /COM`.
- `IApp` signatures (from `%LOCALAPPDATA%\Temp\gen_py\3.12\D5F94E0-.../IApp.py`):
  `Login(Name, Passwort) -> bool`, `LoginIntern(Schluessel)`, `LogoutIntern(Schluessel)`,
  `SetLogonOk(SetOn)`, `LoginReady()`, `Mandant()`, `Benutzer()`, `SQLServer`, `MandantLand`,
  `SucheAdresse(EMailAdresse)`, `SucheAdresseUeberId(Id)`,
  `EMailKontaktAnlegen(IdAdresse, EMailAdresse, Betreff, Richtung)`,
  `KontaktadresseAnlegen(HauptBlobKey, HauptNummer, AdressID, FieldList)`,
  `KontaktStatusListe()`, `CreateOleAdress()`.
- A spawned instance has no tenant selected: nb03 has no
  `AppData\Roaming\SelectLine\sl-einstellungen.xml` and registry has only `Installation`.
  Result: `LoginReady()=False`, `ApplicationReady=False`, every property throws
  `0x8000FFFF`, and `Login()` throws/returns False for all arg combos
  (`""`, `SL_MTK`, `mara`, `ASERA\mara`, `SA`, with/without password).
- The **running logged-in client registers nothing** in the ROT: only entry is
  `!{0006F03A-0000-0000-C000-000000000046}` = `Outlook.Application`. `GetActiveObject`
  on `XFakt.App` → `Vorgang nicht verfügbar`; `AuftragCHSQL.App`/`SelectLineCRM.App`/
  `XFakt.CRM`/`WawiCRM.App` → invalid class string. DDE dll absent. No XFakt ProgID keys
  under `WOW6432Node\CLSID`.
- Add-in (`SelectLine.OutlookAddIn.WawiCRM*.dll`) has **0** `Login` call sites: it runs
  in-process with the client, which is why the ribbon works and COM activation cannot.

## MobileApi (read-only)
`https://dc01/slmobileApi` (no `/api` prefix): `POST /Login {username,password,AppKey='neo-API'}`
→ `AccessToken`; header `Authorization: LoginId <tok>`. Licence `plurality` is read-only —
writes return 500 (not 403). Journals are document-scoped only:
`GET/POST /Documents/{docKey}/Journals?journalMod`, docKey = KindFlag+Number (e.g. `R110020`).
No address/CRM endpoints.

## Files on nb03 (`C:\Code\Selectline`)
- `selectline_com.py` — MCP server, 9 tools (`selectline-com` registered in client mcp.json,
  runs on 64-bit py -3.12). Writes gated on `confirm=true`.
- `selectline_write.py` — document journals via MobileApi (read-only licence → refuses writes).
- `sl_write_journal.py` — the HUG/OF314302 write: `Login(SL_MTK,pw)` → `SucheAdresse` →
  `EMailKontaktAnlegen(id, email, subject, 1)` → SQL verify. Preview by default, `--confirm` writes.
- `sl_verify2.py` — schema read-back of the add-in's row + `ADRESS 126` + CLI switch strings.

## HARD RULE (Martin, 2026-12-09)
**Never write to the SelectLine database.** No INSERT/UPDATE/DELETE — SELECT only, for
verification. All writes go through the COM-Connector (`XFakt.App`).

## WORKING COM path (2026-12-09)
`C:\Code\Selectline\sl_com_journal.py` (+ `mail_teca_farewell.json`). Preview by default,
`--confirm` writes. Requires the SelectLine client **running and logged into a tenant**
(Martin starts it) — `XFakt.App` then attaches to that session.
Sequence that works:
1. `app = win32com.client.Dispatch('XFakt.App')` — spawns as child of the running client.
2. **Poll `app.ApplicationReady()`** up to ~10–15 s; it is False until the child is ready.
3. `app.Login(SL_USER, SL_PASSWORD)` → True. `Login` takes a **SelectLine user** (e.g. `api`),
   NOT a mandant — earlier failures (`Login('TK', pw)`, `LoginIntern(<api token>)`) were the
   wrong arguments. Tenant comes from the client: `app.Mandant()` → `'TK'`, user → `'mr'`.
4. `al = app.SucheAdresse(email)`; `al.Count` / `al.AdressID(i)` / `al.Name(i)` /
   `al.EMailAdresse(i)` are **0-based methods** (setting `.AdressID` raises, props are put-less).
5. `app.EMailKontaktAnlegen(IdAdresse, EMailAdresse, Betreff, Richtung, Text, IdStatus,
   PrivatKontakt, Pfad, Datum, Automatik)` → returns the new journal GUID as a string.
   `Richtung='E'` works (E-Mail Eingang). `IdStatus` from `app.KontaktStatusListe()`
   (0-based; ids 1..7 = aufgenommen/begonnen/in Bearbeitung/warten/bearbeitet/erledigt).
   Client converts the passed `Datum` to UTC (10:44 CET → stored 09:44).
Result written via COM: JOURNAL_ID 122730 / ID 57BFB21A-499E-4D80-B660-422979C51E87,
KontaktartenID 6, Bezeichnung 'Mein Abschied von der Teca-Print AG zum Jahresende',
AngelegtVon/Zustaendig 'mr', JOURNALLINK 127266 Blobkey 'CR' SchluesselID 16210
(= CRM_ADRESSEN_ID of Denis Reuthebuch — COM links on CRM_ADRESSEN_ID, not Id).

## My earlier SQL write (do not repeat)
JOURNAL_ID 122727 (AngelegtVon 'pl') on Denis Reuthebuch was inserted directly via SQL —
that is the row Martin could not find in the UI and the practice he forbade. I deleted it
at 10:57; it was present again afterwards (client restart/restore), so it is **still there**
and must be removed from the UI, not by SQL. COM path is the one to use going forward.

## MCP server on nb03 (registered 2026-12-09)
`C:\Code\Selectline\sl_com_mcp.py` — local stdio MCP server, registered in the client's
`%APPDATA%\com.beyond\plurality\mcp.json` as `selectline-com` (32-bit venv python,
`stateful: true`). Docs: `C:\Code\Selectline\README_sl_com_mcp.md`.
Tools: `sl_status`, `sl_select` (SELECT/WITH-only guard), `sl_find_address`,
`sl_address_journals`, `sl_journal_by_id`, `sl_contact_statuses`,
`sl_attach_email` (COM write, preview→confirm), `sl_create_address_field_value` (experimental).
`_connect()` polls `ApplicationReady()`, probes `Mandant()` after12 s, and on failure
distinguishes "client not running" from "client running but session stale" via
`tasklist`, then caches the failure60 s so a broken session does not stall every call.
Old broken servers on that box: `selectline_wrapper.py` (read-only Mobile API, keep),
`selectline_com.py` (ROT bind + `Login(Mandant,PW)` — superseded by sl_com_mcp.py).

## Data quirk
`CRM_ADRESSEN_ID 15958` (the `Hauptadresse` of every Teca-Print person row) is
**CBRE GWS GmbH**; the Teca-Print AG company row is `CRM_ADRESSEN_ID 15977 / Id 15958`.
Mail journals from the client land in `JOURNAL` (+ `JOURNALLINK`), not in `CRM_KONTAKTE`.

## Client mcp.json quirk (2026-12-09)
`%APPDATA%\com.beyond\plurality\mcp.json` (UTF-8, **no BOM**, key `mcpServers`).
Entries with a `cwd` key are **ignored** by the client — working `outlook`/`selectline`
entries have none. `selectline-com` had `cwd` → server never spawned. Fix: only
`command` + `args` + `stateful` + `description`. `sl_com_mcp.py` resolves secrets/paths
from `__file__`, so cwd is not needed.

## CRM lookup is SQL-first (2026-12-09)
Journals key on `CRM_ADRESSEN_ID` (JOURNALLINK `Blobkey='CR'`, `SchluesselID`), so address
lookup must be CRM, not ERP:
- `CRM_ADRESSEN` (8714 rows) = CRM person/company; `ADRESS` (12842) = ERP addresses.
- COM `SucheAdresse(email)` matches only the `Email` column → often `count=0`
  (`'Thermokon'`, `info@thermokon.ch` → 0 hits). `SucheAdresseUeberId(id)` needs a live
  session (else `Login failed: Nummer=0`).
- `sl_find_address` SELECTs `CRM_ADRESSEN` on
  `Email/Email2/Homepage/Zusatz/Zusatz2 LIKE '%email%'` (mirrors the Outlook add-in),
  returns person rows + parent company (`Hauptadresse`); `com_probe=true` adds COM probes.
- `CRM_KONTAKTARTEN` IDs: Notiz 0, Vermerk 1, Tel ein 2, Tel aus 3, Termin 4, Brief 5,
  **E-Mail Eingang 6**, **E-Mail Ausgang 7**, Fax 8, Besuch 9, Serienbrief 10,
  Serienmail 11, E-Mail Entwurf 12, Support 13, Offerten 14, Tel EIN/AUS 15.
- `JOURNAL` cols: `JOURNAL_ID, ID (GUID), KontaktartenID, StatusID, Bezeichnung, Datum,
Text, Privatkontakt, AngelegtAm/Von, Zustaendig, KategorieID`; link table `JOURNALLINK`.
- No `CRM_KONTAKTSTATUS` table (statuses come from COM `KontaktStatusListe()`).
- `_connect()` timeout 25 s, failure cache 300 s (stale session must not stall every call).
- `C:\Code\Selectline\test_com_guards.py` — read-only invariants (sl_select refuses
  INSERT/UPDATE/DELETE/EXEC, no write SQL in read tools, preview-before-confirm).

## COM session state on nb03 (2026-12-09 14:55)
Client running (`AuftragCHSQL.exe` title `... [TK]`, `SelectLineCRM`), direct pyodbc to
`dc01\SELECTLINE` works (8714 CRM rows), but the spawned `XFakt.App` child answers
`ApplicationReady()=False`, its own SQL fails with
`Named Pipes Provider: Could not open a connection to SQL Server [2]`,
`Login(user,pw) -> False`, `SucheAdresseUeberId` → generic COM exception.
The connector's backend session is broken → Martin must re-select/re-login the tenant in
the client (title bar alone is not proof of a live session). `GetActiveObject('XFakt.App')`
stays unavailable (no ROT registration).
