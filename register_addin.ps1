# SelectLine Kontaktjournal - Outlook COM-Add-In registrieren (pro Benutzer,
# ohne Administrator).
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File register_addin.ps1
#   powershell -NoProfile -ExecutionPolicy Bypass -File register_addin.ps1 -Verify
#   powershell -NoProfile -ExecutionPolicy Bypass -File register_addin.ps1 -Uninstall
#
# Ablauf:
#  1. Sign-Key sljournal.snk erzeugen (bleibt lokal auf diesem Client).
#  2. SelectLineJournalAddin.cs mit csc.exe + /keyfile kompilieren. Die
#     Assembly muss strong-named sein: ohne PublicKeyToken ignoriert Fusion den
#     Registry-Wert 'Codebase', die CLR kann die DLL nicht finden, Outlook
#     setzt LoadBehavior=2 und lädt nichts.
#  3. PublicKeyToken aus der fertigen DLL lesen und fuer die Registrierung
#     verwenden.
#  4. Managed-COM-Registrierung in HKCU\Software\Classes (kein regasm, kein HKLM).
#  5. Outlook\AddIns\Eintrag: LoadBehavior=3, Load=3, Enabled=1.
#  6. Outlook beenden und neu starten -> Band-Tab 'SelectLine', Button
#     'SL ablegen' (Schnellzugriffleiste: Rechtsklick -> Ganz oben hinzufuegen).
param(
    [switch]$Uninstall,
    [switch]$Verify
)

$ErrorActionPreference = 'Stop'
$ProgId = 'SelectLineJournal.Addin'
$Guid = '{7D5F4B1E-9C2A-4F6B-8E3D-1A2B3C4D5E6F}'
$Bin = Join-Path $env:LOCALAPPDATA 'SelectLineJournal\bin'
$Dll = Join-Path $Bin 'SelectLineJournalAddin.dll'
$Src = Join-Path $Bin 'SelectLineJournalAddin.cs'
$Snk = Join-Path $Bin 'sljournal.snk'
$Class = 'SelectLineJournal.Addin'

$clsidKey = "HKCU:\Software\Classes\CLSID\$Guid"
$inprocKey = "$clsidKey\InprocServer32"
$progKey = "HKCU:\Software\Classes\$ProgId"
$addinKey = "HKCU:\Software\Microsoft\Office\Outlook\AddIns\$ProgId"

if ($Uninstall) {
    foreach ($p in @($clsidKey, $progKey, $addinKey)) {
        if (Test-Path $p) { Remove-Item $p -Recurse -Force; Write-Host "entfernt: $p" }
    }
    Write-Host 'Add-In deregistriert. Outlook neu starten.'
    exit 0
}

if ($Verify) {
    "dll      : $(Test-Path $Dll)  $(if (Test-Path $Dll) { (Get-Item $Dll).Length } else { '-' }) bytes"
    "snk      : $(Test-Path $Snk)"
    if (Test-Path $Dll) {
        "name     : $([System.Reflection.AssemblyName]::GetAssemblyName($Dll).FullName)"
    }
    "clsid    : $(Test-Path $clsidKey)"
    "inproc   : $(Test-Path $inprocKey)"
    "class    : $(if (Test-Path $inprocKey) { (Get-ItemProperty $inprocKey).Class } else { '-' })"
    "assembly : $(if (Test-Path $inprocKey) { (Get-ItemProperty $inprocKey).Assembly } else { '-' })"
    "codebase : $(if (Test-Path $inprocKey) { (Get-ItemProperty $inprocKey).Codebase } else { '-' })"
    "addins   : $(Test-Path $addinKey) LoadBehavior=$(if (Test-Path $addinKey) { (Get-ItemProperty $addinKey).LoadBehavior } else { '-' })"
    "outlook  : $((Get-Process outlook -EA SilentlyContinue | Measure-Object).Count) Prozess(e)"
    $log = Join-Path $env:LOCALAPPDATA 'SelectLineJournal\addin_net.log'
    if (Test-Path $log) { 'addin_net.log (letzte 5):'; Get-Content $log -Encoding UTF8 | Select-Object -Last 5 }
    exit 0
}

if (-not (Test-Path $Bin)) { New-Item -ItemType Directory -Path $Bin -Force | Out-Null }
$here = Join-Path (Get-Location).Path 'SelectLineJournalAddin.cs'
if ((Test-Path $here) -and ($here -ne $Src)) { Copy-Item $here $Src -Force }
if (-not (Test-Path $Src)) {
    throw 'SelectLineJournalAddin.cs nicht gefunden - zuerst aus dem Repo laden (siehe README_JOURNAL.md)'
}

if (-not (Test-Path $Snk)) {
    $cp = New-Object System.Security.Cryptography.CspParameters
    $cp.Flags = [System.Security.Cryptography.CspProviderFlags]::UseArchivableKey
    $csp = New-Object System.Security.Cryptography.RSACryptoServiceProvider(2048, $cp)
    [System.IO.File]::WriteAllBytes($Snk, $csp.ExportCspBlob($true))
    Write-Host "sign-Key erzeugt: $Snk"
}

$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path $csc)) {
    $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
}
if (-not (Test-Path $csc)) { throw 'csc.exe (.NET Framework 4 C#-Compiler) nicht gefunden' }

Write-Host "kompiliere $Src"
& $csc /nologo /target:library /optimize+ /keyfile:"$Snk" /out:"$Dll" "$Src"
if ($LASTEXITCODE -ne 0) { throw "csc fehlgeschlagen ($LASTEXITCODE)" }
Write-Host "DLL: $Dll $((Get-Item $Dll).Length) bytes"

$asmName = [System.Reflection.AssemblyName]::GetAssemblyName($Dll)
$tokBytes = $asmName.GetPublicKeyToken()
if (-not $tokBytes -or $tokBytes.Count -eq 0) { throw "Assembly ist nicht strong-named (keyfile ignored?)" }
$token = ($tokBytes | ForEach-Object { $_.ToString('x2') }) -join ''
$Assembly = "SelectLineJournalAddin, Version=$($asmName.Version), Culture=neutral, PublicKeyToken=$token"
Write-Host "PublicKeyToken: $token"

New-Item -Path $clsidKey -Force | Out-Null
Set-ItemProperty -Path $clsidKey -Name '(default)' -Value $ProgId
Set-ItemProperty -Path $clsidKey -Name 'Managed' -Value '1'

New-Item -Path $inprocKey -Force | Out-Null
Set-ItemProperty -Path $inprocKey -Name '(default)' -Value 'mscoree.dll'
Set-ItemProperty -Path $inprocKey -Name 'ThreadingModel' -Value 'Both'
Set-ItemProperty -Path $inprocKey -Name 'Class' -Value $Class
Set-ItemProperty -Path $inprocKey -Name 'Assembly' -Value $Assembly
Set-ItemProperty -Path $inprocKey -Name 'RuntimeVersion' -Value 'v4.0.30319'
Set-ItemProperty -Path $inprocKey -Name 'Codebase' -Value "file://$Dll"

New-Item -Path $progKey -Force | Out-Null
New-Item -Path "$progKey\CLSID" -Force | Out-Null
Set-ItemProperty -Path "$progKey\CLSID" -Name '(default)' -Value $Guid

New-Item -Path $addinKey -Force | Out-Null
Set-ItemProperty -Path $addinKey -Name 'Description' -Value 'SelectLine Kontaktjournal (Ribbon-Button)'
Set-ItemProperty -Path $addinKey -Name 'FriendlyName' -Value 'SelectLine Kontaktjournal'
Set-ItemProperty -Path $addinKey -Name 'LoadBehavior' -Value 3 -Type DWord
Set-ItemProperty -Path $addinKey -Name 'Load' -Value 3 -Type DWord
Set-ItemProperty -Path $addinKey -Name 'Enabled' -Value 1 -Type DWord

Write-Host "registriert: $ProgId ($Guid) LoadBehavior=3 Load=3 Enabled=1"
Write-Host 'Outlook beenden und neu starten, dann Band-Tab "SelectLine". Fuer die Schnellzugriffleiste: Rechtsklick auf den Button -> Ganz oben hinzufuegen.'
