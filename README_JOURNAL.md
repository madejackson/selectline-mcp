# SelectLine Kontaktjournal (Outlook-Station)

Legt Outlook-Mails als Kontakt-Journal in SelectLine ab — automatisch beim
**"als gelesen markieren"**, und manuell per **Button** im Panel.

Geschrieben wird **nur über den COM-Connector** `XFakt.App`. SQL ist SELECT-only
(Ableitung/Verifikation). Niemals INSERT/UPDATE/DELETE.

## Verhalten

| Auslöser | Wo | Mandant |
|---|---|---|
| Mail als gelesen markiert | nur `auto_mailboxes` (Sales/Support-Mailboxen) | nach Mailbox-Domain |
| Ribbon-Button **SL ablegen** in Outlook | **jedes** Postfach, auch privat | nach Mailbox-Domain |
| Strg+Alt+J (global) | **jedes** Postfach, auch privat | nach Mailbox-Domain |

Der Button ist ein **COM-Add-In** (`SelectLineJournalAddin.cs`, kompiliert zur DLL): es
schreibt die EntryIDs der Auswahl nach
`%LOCALAPPDATA%\SelectLineJournal\journal_trigger.json`. Die Station
(`sl_journal_hotkey.pyw`, ohne Fenster) liest die Datei und legt ab. Ein eigenes
Panel-Fenster gibt es nicht mehr; `--panel` startet es bei Bedarf zusätzlich.

Add-In registrieren (pro Client, ohne Administrator, ohne Office-Änderung):

```powershell
cd "$env:LOCALAPPDATA\SelectLineJournal\bin"
powershell -NoProfile -ExecutionPolicy Bypass -File .\register_addin.ps1
```

Das kompiliert mit `csc.exe` (.NET Framework 4, Windows-Bordmittel), registriert
die DLL in `HKCU\Software\Classes` und setzt
`HKCU\Software\Microsoft\Office\Outlook\AddIns\SelectLineJournal.Addin`
`LoadBehavior=3`. **Outlook beenden und neu starten.** Der Button erscheint als
Band-Tab **SelectLine** → Gruppe **Kontaktjournal** → **SL ablegen**; für die
Schnellzugriffleiste: Rechtsklick auf den Button → **Ganz oben hinzufügen**.
Kontrolle: `register_addin.ps1 -Verify`, Rücknahme: `-Uninstall`.

Warum kein VBA-Makro: auf diesem Client fehlt die VBA-Laufzeit (C2R
`HomeBusiness2024Retail` ohne `Vbe7.dll`), `Outlook.Application.VBE` ist nicht
erreichbar, auch mit `AccessVBOM=1`. `SelectLineJournal.bas` + `install_vba.py`
bleiben als Notlösung für Clients **mit** VBA.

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
| `SelectLineJournalAddin.cs` | Outlook-COM-Add-In: Ribbon-Button **SL ablegen** schreibt die Auswahl-EntryIDs in `journal_trigger.json` |
| `register_addin.ps1` | kompiliert (csc.exe) + registriert das Add-In pro Benutzer; `-Verify`, `-Uninstall` |
| `SelectLineJournal.bas` | VBA-Makro (Notlösung, nur Clients mit VBA-Laufzeit) |
| `install_vba.py` | Makro in Outlook importieren + AccessVBOM setzen |
| `secrets.env` | SelectLine-Benutzer/Passwort (nicht im Repo) |

## Installation auf einem anderen Client

Voraussetzungen: Windows, Outlook (2016/365), SelectLine-Client kann den
Ziel-Mandant starten, Python 3.12 (64-bit) mit pywin32.

```powershell
# 1. Python + pywin32
py -3.12 -m pip install pywin32

# 2. Installer holen (SHA pinnt die Dateien - Reproducible)
$sha = '7a3bafd125fd3470ddad031853f81e92997fb7de'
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

## Troubleshooting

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
