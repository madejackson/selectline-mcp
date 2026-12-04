$ErrorActionPreference = 'Continue'
$d = 'C:\Program Files (x86)\SelectLine\OutlookAddInAuftragCRM'
"=== add-in config (connection settings) ==="
Get-Content -LiteralPath "$d\SelectLine.OutlookAddIn.WawiCRM.dll.config" -Raw -EA SilentlyContinue
"=== XFakt ProgID registration ==="
foreach ($k in 'HKLM:\SOFTWARE\Classes\XFakt', 'HKLM:\SOFTWARE\Classes\XFakt.Application', 'HKLM:\SOFTWARE\Classes\WOW6432Node\XFakt', 'HKLM:\SOFTWARE\Classes\SLFakt', 'HKLM:\SOFTWARE\Classes\SelectLine.Fakt') {
  if (Test-Path $k) { "FOUND $k"; (Get-ItemProperty $k -EA SilentlyContinue). '(default)' }
  else { "absent $k" }
}
"=== reg.exe targeted ==="
foreach ($p in 'HKCR\XFakt', 'HKCR\XFakt.Application', 'HKCR\SLFakt', 'HKLM\SOFTWARE\SelectLine') {
  $o = reg query $p 2>&1
  if ($LASTEXITCODE -eq 0) { "== $p"; ($o -join "`n") } else { "absent $p" }
}
"=== SelectLine client install ==="
Get-ChildItem 'C:\Program Files (x86)\SelectLine' -Directory -EA SilentlyContinue | ForEach-Object { "  " + $_.Name }
Get-ChildItem 'C:\Program Files\SelectLine' -Directory -EA SilentlyContinue | ForEach-Object { "  " + $_.Name }
"=== XFakt COM surface via reflection (no instantiation) ==="
try {
  $asm = [Reflection.Assembly]::LoadFile("$d\Interop.XFakt.dll")
  "assembly: $($asm.FullName)"
  foreach ($t in $asm.GetTypes()) {
    if ($t.IsInterface -or $t.IsClass) {
      $m = ($t.GetMembers() | ForEach-Object { $_.Name }) -join ','
      "TYPE $($t.Name) : $($m.Substring(0, [Math]::Min(700, $m.Length)))"
    }
  }
} catch { "REFLECT FAIL: $($_.Exception.Message)" }
"=== WawiCRM add-in assembly: journal/address method names ==="
try {
  $asm2 = [Reflection.Assembly]::LoadFile("$d\SelectLine.OutlookAddIn.WawiCRM.dll")
  foreach ($t in ($asm2.GetTypes() | Where-Object { $_.Name -match 'Journal|Address|CRM|Connect|Server|Login' })) {
    $m = ($t.GetMethods('Public,Instance,Static,DeclaredOnly') | ForEach-Object { $_.Name }) -join ','
    "ADDINTYPE $($t.FullName) : $($m.Substring(0, [Math]::Min(600, $m.Length)))"
  }
} catch { "REFLECT2 FAIL: $($_.Exception.Message)" }
