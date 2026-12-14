# Journal daemon (journal_daemon.py)

Drains the per-tenant spool files the Outlook add-in fills when its tenant's
client is not the active COM session.

## Model

- One client process == one Mandant. The COM session is exclusive: activating
  tenant B closes tenant A's client (`sl_tenants.launch`).
- Mail for an inactive tenant is parked in
  `%LOCALAPPDATA%\SelectLineJournal\journal_spool_<T>.jsonl` (UTF-8 **no BOM** -
  `spool_read` uses plain `utf-8`, a BOM makes the row invisible).
- The daemon serves tenants sequentially: for each tenant with queued mail it
  calls `sl_com_mcp.sl_flush_spool(alias, confirm=True, take_over=...)`.
  Client startup is delegated to `_connect -> sl_tenants.ensure_launch`, which
  launches `AuftragChSQL.exe M:<alias>` when no client serves the tenant.

## Safety guards

- **Preview (no `--flush`)** never touches COM: `confirm=False` returns before
  any COM call. `--flush` is the only mode that journals.
- **Takeover window** (`daemon.takeover_window`, default `18:30-07:30`): outside
  it the daemon will not close a foreign tenant's client. The queue stays
  intact; the log records "takeover not allowed".
- Mutex `Local\SelectLineJournalDaemon` = one daemon per session.
- Per-tenant failure counter: `max_failures` (3) -> `cooldown_seconds` (900).

## Run

```powershell
py -3.12 C:\Code\Selectline\journal_daemon.py --once           # preview
py -3.12 C:\Code\Selectline\journal_daemon.py --once --flush   # journal now
```

Autostart (windowless, flush mode):

```powershell
reg add HKCU\Software\Microsoft\Windows\CurrentVersion\Run ^
  /v SelectLineJournalDaemon /d "\"%LOCALAPPDATA%\Programs\Python\Python312\pythonw.exe\" C:\Code\Selectline\journal_daemon.py --loop --flush" /f
```

Log: `%LOCALAPPDATA%\SelectLineJournal\daemon.log`.

## Config (tenants.json "daemon")

| key | default | meaning |
|-----|---------|---------|
| `interval_seconds` | 60 | seconds between passes |
| `takeover_window` | `18:30-07:30` | hours in which a foreign client may be closed |
| `auto_takeover` | true | allow takeovers inside the window |
| `eager_mandanten` | `[]` | tenants kept warm without queued mail (launching closes the other!) |
| `max_failures` / `cooldown_seconds` | 3 / 900 | per-tenant backoff |

`launch_args` per tenant: `["M:TK"]` / `["M:ASERA"]` (vendor switch, verified nb03).

## Verified 2026-12-14 (nb03)

- Preview: `TK: 1 queued, client running=none, launch needed=True` and
  `ASERA: 1 queued, client running=pid18820` - no COM call, no client killed.
- With queue present and window closed, a real flush is refused by the tenant
  guard ("session on TK, takeover not allowed"); nothing journalled.
