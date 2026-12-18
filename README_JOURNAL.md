# SelectLine Kontaktjournal (Outlook-Station)

Legt Outlook-Mails als Kontakt-Journal in SelectLine ab — automatisch beim
**"als gelesen markieren"**, und manuell per **Button** im Panel.

Geschrieben wird **nur über den COM-Connector** `XFakt.App`. SQL ist SELECT-only
(Ableitung/Verifikation). Niemals INSERT/UPDATE/DELETE.

## Verhalten

| Auslöser | Wo | Mandant |
|---|---|---|
| Mail als gelesen markiert | nur `auto_mailboxes` (Sales/Support-Mailboxen) | nach Mailbox-Domain |
| Tray-Icon-Menue **SL ablegen** | **jedes** Postfach, auch privat | nach Mailbox-Domain |
| Strg+Alt+J (global) | **jedes** Postfach, auch privat | nach Mailbox-Domain |

Der Button existiert auf Firmendrehern wie nb03 **nicht**: eigene COM-Add-Ins
sind dort nicht zugaessig. Gruende, alle nachgewiesen:

* Endpoint-Security (Cynet) blockiert die Muster, die ein selbst registriertes
  Add-In braucht: HKCU\Software\Classes\CLSID\{...}\InprocServer32 =
  mscoree.dll mit Codebase auf eine unsignierte DLL in %LOCALAPPDATA%.
* GPO `adminsecuritymode=3` (corp.asera.ch) = alle Add-Ins deaktiviert;
  `trusted add-in list` und DoNotDisableAddinList greifen bei Mode 3 nicht.
* Die VBA-Engine fehlt: Vbe7.dll/Vba7.dll nicht vorhanden, `Outlook.Application.VBE`
  ist nicht erreichbar (der gelistete "Microsoft VBA for Outlook Addin" ist nur
  der Host OUTLVBA.DLL). VBA-Makros sind auf diesem Client nicht ausfuehrbar.

Ablage ohne Outlook-Eingriff: Mail als gelesen markieren (Auto-Journal) und
**Tray-Icon** in der Taskleiste - Linksklick zeigt den Status, Rechtsklick das
Menue **SL ablegen** (Outlook-Auswahl, jedes Postfach), **Status anzeigen**,
**Station beenden**. Das Icon ist gruen, orange wenn ein Spool Warteaufnahmen
hat; der Tooltip nennt Auto-Mailboxen, Spool-Tiefe und Journal-Anzahl. Der
Mandant kommt aus der Mailbox der Mail, geschrieben wird nur ueber COM
(`XFakt.App`), SQL bleibt SELECT-only.
 Fuer einen Button im Outlook-Band: IT-Ticket, signiertes freigegebenes Add-In.

## Multi-Tenant: Sitzung, Mandant, Warteschlange
SelectLine hat pro Outlook-Sitzung genau EINE COM-Sitzung (`XFakt.App`), und
die dient genau einen Mandanten. Registriert wird sie vom offiziellen
SelectLine-Add-In zusammen mit dem Client, in dem eingeloggt ist.
Verifiziert auf nb03 (2026-12-17): das ASERA-Fenster in den Vordergrund
bringen und die TK-Clients schliessen aendert `Mandant()` nicht (bleibt TK).
Clients starten/schliessen verschiebt die Sitzung also NICHT - die Station
macht das deshalb nie.

Das tut die Station:
- Mail aus `*thermokon.ch` -> Mandant TK, Mail aus `*asera.ch` -> Mandant ASERA
  (Massstab ist die Mailbox der Mail, der Absender ist egal).
- Dient die aktuelle Sitzung dem Zielmandanten: sofort journalisiert.
- Dient sie einem anderen Mandanten: die Zeile kommt nach
  `journal_spool_<T>.jsonl` - inklusive Grund (`session_serves`) - und wird vom
  Drain (alle 5 Minuten) geschrieben, sobald die Sitzung diesen Mandanten
  dient. Ledger- und SELECT-Pruefung machen das idempotent, kein Duplikat.
- Systemabsender (`/O=EXCHANGELABS/...`, `notifications@stripe.com`,
  `no.reply@resi.cc`) werden nicht vorgemerkt; bereits im Spool liegende
  werden beim Drain verworfen.
- Tray-Status und Tooltip zeigen die Spool-Tiefen und `Sitzung dient: <Mandant>`.

Den ASERA-Spool arbeitet die Station ab, sobald die Sitzung ASERA dient - das
stellt das offizielle SelectLine-Add-In in Outlook um. Dann laeuft der Drain
automatisch innerhalb von 5 Minuten, oder sofort ueber Rechtsklick
-> **Spool jetzt abarbeiten**.

## Mandant wechseln (COM dient einen Mandanten zur Zeit)

Beweis nb03: zwei `AuftragCHSQL.exe` (je `M:ASERA` und `M:TK`) laufen parallel,
jeder mit eigenem `SelectLine.ModuleService.exe` - und jede `Dispatch("XFakt.App")`
meldet denselben Mandanten. `Login()`, `LogoutIntern()`, `SetLogonOk()`,
`LoginIntern()` und der Startalias `M:` bewegen die Sitzung **nicht**.

Der Schalter ist `GetMandant(Mandant, Auswahl)` - derselbe Weg, den das
offizielle SelectLine-Add-In benutzt (Log: `VerbindeMandant: TK`). Nachgewiesen:
`GetMandant("ASERA", 1)` wechselte die Sitzung von TK nach ASERA **ohne
Benutzereingabe** (`start mandant='ASERA' benutzer='mr' ready=True`).

Implementiert in `drain_spools()`: hat ein Mandant Warteschlangen-Einträge,
wechselt die Station die Sitzung automatisch (`auto_switch: true`, Timeout
`switch_timeout_s: 90`). `GetMandant` ist modal, laeuft daher auf einem eigenen
STA-Thread, waehrend die Station `Mandant()` pollt. Rechtsklick Tray-Icon ->
**"Sitzung auf ASERA wechseln"** (bzw. TK) macht dasselbe per Hand und drainiert
danach sofort.

Konsequenz: ASERA und TK koennen nicht gleichzeitig journalen. Die Station
barbeitet die Warteschlangen nacheinander ab (alle 5 Minuten), pro Mandant mit
eigenem Wechsel.

## Autostart
Der Installer legt eine Verknuepfung an:
`%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\SelectLineJournal.lnk`
-> `pythonw.exe "<bin>\sl_journal_hotkey.pyw"`, Arbeitsverzeichnis = bin-Ordner
(dort liegt `secrets.env`). Nach einem Neustart ist das Tray-Icon damit wieder
da; die Station startet vor Outlook und wartet, bis Outlook laeuft (sie
attacht nur per `GetActiveObject` und startet selbst kein Outlook).
Von Hand anlegen:

```powershell
$lnk = Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs\Startup\SelectLineJournal.lnk'
$sh  = New-Object -ComObject WScript.Shell
$sc  = $sh.CreateShortcut($lnk)
$sc.TargetPath      = "$env:LOCALAPPDATA\Programs\Python\Python312\pythonw.exe"
$sc.Arguments       = '"C:\Code\Selectline\sl_journal_hotkey.pyw"'
$sc.WorkingDirectory = 'C:\Code\Selectline'
$sc.Save()
```

Kein Registry-Eintrag, kein Dienst, kein Office-/COM-Add-In.

`sl_addin_tenant.json` steuert beides:

```json
{
  "tenants":       {"asera.ch": "ASERA", "thermokon.ch": "TK"},
  "default_tenant":"TK",
  "auto_mailboxes":["sales@asera.ch","support@asera.ch",
                    "sales@thermokon.ch","support@thermokon.ch"],
  "id_status":2, "richtung_in":"E", "richtung_out":"A",
  "confirm":false, "auto_read":true,
  "msg_dir":"%LOCALAPPDATA%\\SelectLineJournal",
  "spool_dir":"%LOCALAPPDATA%\\SelectLineJournal"
}
```

* Der Mandant kommt aus der **Mailbox**, in der die Mail liegt (`sales@…`,
  `support@…`, `martin.raschle@asera.ch` → ASERA, `…@thermokon.ch` → TK).
  Der Absender ist egal — externe Mail in `sales@thermokon.ch` → TK.
* `auto_mailboxes` = leer → alle Mailboxen automatisch.
* Ist der Ziel-Mandant nicht aktiv, wird die Mail nach
  `%LOCALAPPDATA%\SelectLineJournal\journal_spool_<TENANT>.jsonl` vorgemerkt und
  abgelegt, sobald der Client dieses Mandanten läuft.
  **Wichtig:** COM-Activierung bindet genau *eine* Client-Instanz. Sind beide
  Mandanten gleichzeitig gestartet, kann der zweite Mandant (typisch ASERA)
  nicht erreicht werden → Mails bleiben im Spool. Abhilfe: nur den Ziel-Mandanten
  laufen lassen, oder die Warteschlange über den MCP-Server abarbeiten
  (`sl_flush_spool`, Mandant = ASERA). Der Panel zeigt die Spool-Tiefe.
* Dedup: Ledger `journal_ledger.jsonl` + SELECT-Probe gegen `JOURNAL/JOURNALLINK`.
  Dieselbe Mail → "bereits abgelegt (GUID)", keine zweite Zeile.
* kein Dialog (`confirm=false`), nur Toast; Toasts sind Topmost und self-destruct.

## Dateien (Source of truth: `github.com/madejackson/selectline-mcp`, branch `main`)

| Datei | Zweck |
|---|---|
| `sl_journal_hotkey.pyw` | Station: Panel, Hotkey, Auto-Read, Toasts |
| `sl_outlook_addin_v2.py` | Routing, COM-Write, Spool, Status |
| `sl_journal_dedup.py` | Ledger + SELECT-Probe |
| `sl_addin_tenant.json` | Routing/Auto-Konfiguration |
| `tenants.json` | Mandant ↔ DB ↔ Mailbox, Launch-Args |
| `install_journal.py` | Installer für andere Clients |
| `install_vba.py` | Makro in Outlook importieren + AccessVBOM setzen |
| `secrets.env` | SelectLine-Benutzer/Passwort (nicht im Repo) |

## Installation auf einem anderen Client

Voraussetzungen: Windows, Outlook (2016/365), SelectLine-Client kann den
Ziel-Mandant starten, Python 3.12 (64-bit) mit pywin32.

```powershell
# 1. Python + pywin32
py -3.12 -m pip install pywin32

# 2. Installer holen (SHA pinnt die Dateien - Reproducible)
$sha = '3345f587836400b018d05618f2b4d04ef4669d8f'
Invoke-WebRequest -UseBasicParsing `
  "https://raw.githubusercontent.com/madejackson/selectline-mcp/$sha/install_journal.py" `
  -OutFile "$env:LOCALAPPDATA\install_journal.py"

# 3. Installieren (Dateien + Autostart + secrets.env-Vorlage)
py -3.12 -X utf8 "$env:LOCALAPPDATA\install_journal.py"

# 4. Zugangsdaten eintragen
notepad "$env:LOCALAPPDATA\SelectLineJournal\bin\secrets.env"
#   SL_USER=mr
#   SL_PASSWORD=...
#   optional pro Mandant: SL_USER_TK / SL_PASSWORD_TK, SL_USER_ASERA / SL_PASSWORD_ASERA

# 5. Starten (Abmelden/Anmelden macht der Autostart)
py -3.12 -X utf8 "$env:LOCALAPPDATA\SelectLineJournal\bin\sl_journal_hotkey.pyw" --test
```

`--test` journalt die aktuell in Outlook markierte Mail und druckt das Ergebnis.
Danach: Abmelden/Anmelden → Toast "Station laeuft". Den Button ins Band stellen
siehe oben (Makro importieren, Outlook neu starten, ans Band hinzufügen).

**Wichtig:** Autostart läuft über das Startmenü-Verzeichnis
(`%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\SelectLineJournal.lnk`).
Von einem Dienst/Shell gestartete Prozesse landen auf einem anderen Desktop —
dann sind Panel und Hotkey unsichtbar/tot. `schtasks` braucht Admin-Rechte.

Probe/Debug:

```powershell
Get-Content "$env:LOCALAPPDATA\SelectLineJournal\hotkey.log" -Tail 20
Get-Content "$env:LOCALAPPDATA\SelectLineJournal\addin.log" -Tail 20
Get-Content "$env:LOCALAPPDATA\SelectLineJournal\journal_ledger.jsonl" -Tail 5
py -3.12 "$env:LOCALAPPDATA\SelectLineJournal\bin\sl_journal_dedup.py" --seen TK <entryid> E
```

## Betrieb auf nb03

Dateien liegen in `C:\Code\Selectline` (nicht in `%LOCALAPPDATA%\...\bin`);
dort nutzt der Client zusätzlich `sl_com_mcp.py` (MCP-Server) und
`selectline_wrapper.py` (MobileApi, read-only). Autostart:
`SelectLineJournal.lnk` + `SelectLine Auftrag SQL TK.lnk` +
`SelectLine Auftrag SQL ASERA.lnk` im Startup-Ordner.

## Status-Ampel im Tray-Icon

Gruen = keine Warteschlangen. Orange = es liegen Eintraege bereit.

Der Queue-Zaehler ist die Summe aller `journal_spool_<MANDANT>.jsonl`. Ein
Eintrag, der sich nie schreiben laesst (Absender ohne CRM-Adresse), wandert nach
`journal_dead.jsonl` und zaehlt nicht mehr - sonst bliebe das Icon dauerhaft
orange. Rechtsklick -> **"Spool jetzt abarbeiten"** barbeitet die Queue sofort.

`journal_dead.jsonl` (im selben Ordner) enthält Grund und Absender jeder
verworfenen Zeile. Das sind in der Praxis Exchange-interne Absender
(`/O=EXCHANGELABS/...`) und Externen, die kein CRM-Kontakt haben.

## Troubleshooting

- **Icon bleibt orange**: `Get-Content "$env:LOCALAPPDATA\SelectLineJournal\journal_spool_ASERA.jsonl"` ansehen. Zeilen, die mit `"` (Meldungs-Text) statt `{` beginnen, stammen aus einem alten Bug - die aktuelle Version verwirft sie beim naechsten Drain.
- **Station laeuft alten Code im Speicher**: nach jedem Deploy neu starten (Stop-Process + `spawn_interactive.py listener`).

| Symptom | Ursache / Fix |
|---|---|
| Station startet ohne Toast | vom Dienst aus gestartet → über Startmenü-Verknüpfung starten |
| `VBE nicht erreichbar` im Installer | AccessVBOM wird beim Start gelesen → Outlook beenden, neu starten, Installer erneut |
| Ribbon-Button tut nichts, Station loggt nichts | Makrosicherheit: Outlook-Frage "Makros aktivieren" bestätigen |
| "0 Inboxen" / `AttributeError` auf Outlook-Objekten | korrupter pywintypes-Cache: `%LOCALAPPDATA%\Temp\gen_py` löschen, Station neu starten |
| Hotkey tot | Combo belegt → Fallback Strg+Alt+F9/F11; `hotkey.log` nennt den aktiven Combo |
| Mail geht in den Spool | Ziel-Mandant nicht aktiv → SelectLine-Client mit `M:<MANDANT>` starten, dann flushen (`sl_flush_spool`). laufen **beide** Mandanten gleichzeitig, ist der zweite über COM nicht erreichbar |
| keine CRM-Adresse | Absender steht nicht in `CRM_ADRESSEN` (E-Mail/EMail2/Homepage/Zusatz) — im CRM anlegen |
| Konfig ignoriert | Datei darf **keinen BOM** haben; `Set-Content -Encoding utf8` schreibt BOM in PowerShell 5.1 → `[IO.File]::WriteAllText(..., UTF8Encoding($false))` |
