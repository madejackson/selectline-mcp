$ErrorActionPreference = 'Continue'
"=== config ==="
Get-Content 'C:\Program Files (x86)\SelectLine\OutlookAddInAuftragCRM\SelectLine.OutlookAddIn.WawiCRM.dll.config' -Raw
"=== vsto + registry ==="
foreach ($k in 'HKCU:\Software\Microsoft\Office\Outlook\Addins\SelectLine.OutlookAddIn.WawiCRM', 'HKLM:\SOFTWARE\Microsoft\Office\Outlook\Addins\SelectLine.OutlookAddIn.WawiCRM') {
  if (Test-Path $k) { $p = Get-ItemProperty $k; "$k Manifest=$($p.Manifest) Load=$($p.LoadBehavior)" } else { "absent $k" }
}
"=== running process ==="
Get-Process -EA SilentlyContinue | Where-Object { $_.Name -match 'Auftrag|XFakt' } | ForEach-Object { "pid=$($_.Id) name=$($_.Name) path=$($_.Path)" }
"=== pywin32 ==="
C:\Code\Selectline\venv\Scripts\python.exe -m pip install -q pywin32 2>&1 | Select-Object -Last 1
C:\Code\Selectline\venv\Scripts\python.exe -c "import win32com.client; print('pywin32 ok')" 2>&1 | Select-Object -First 3
