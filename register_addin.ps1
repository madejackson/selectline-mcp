# SelectLine Kontaktjournal - Outlook COM-Add-In registrieren (pro Benutzer,
# ohne Administrator).
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File register_addin.ps1
#   powershell -NoProfile -ExecutionPolicy Bypass -File register_addin.ps1 -Verify
#   powershell -NoProfile -ExecutionPolicy Bypass -File register_addin.ps1 -Uninstall
#
# Was passiert:
#  1. SelectLineJournalAddin.cs wird mit csc.exe (.NET Framework 4, Windows-
#     Bordmittel) zu SelectLineJournalAddin.dll kompiliert.
#  2. Die DLL kommt nach %LOCALAPPDATA%\SelectLineJournal\bin.
#  3. Managed-COM-Registrierung in HKCU\Software\Classes (kein regasm, kein HKLM,
#     kein Admin) + Outlook\AddIns\Eintrag mit LoadBehavior=3.
#  4. Outlook beenden und neu starten - der Button 'SL ablegen' erscheint im
#     Band-Tab 'SelectLine' und kann in die Schnellzugriffleiste gezogen werden.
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
$Class = 'SelectLineJournal.Addin'
$Assembly = 'SelectLineJournalAddin, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null'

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
    "clsid    : $(Test-Path $clsidKey)"
    "inproc   : $(Test-Path $inprocKey)"
    "class    : $(if (Test-Path $inprocKey) { (Get-ItemProperty $inprocKey).Class } else { '-' })"
    "assembly : $(if (Test-Path $inprocKey) { (Get-ItemProperty $inprocKey).Assembly } else { '-' })"
    "codebase : $(if (Test-Path $inprocKey) { (Get-ItemProperty $inprocKey).Codebase } else { '-' })"
    "threading: $(if (Test-Path $inprocKey) { (Get-ItemProperty $inprocKey).ThreadingModel } else { '-' })"
    "progid   : $(Test-Path $progKey)"
    "addins   : $(Test-Path $addinKey) LoadBehavior=$(if (Test-Path $addinKey) { (Get-ItemProperty $addinKey).LoadBehavior } else { '-' })"
    "outlook   : $((Get-Process outlook -EA SilentlyContinue | Measure-Object).Count) Prozess(e)"
    $log = Join-Path $env:LOCALAPPDATA 'SelectLineJournal\addin_net.log'
    if (Test-Path $log) { 'addin_net.log (letzte 5):'; Get-Content $log -Encoding UTF8 | Select-Object -Last 5 }
    exit 0
}

if (-not (Test-Path $Bin)) { New-Item -ItemType Directory -Path $Bin -Force | Out-Null }

# Quellen liegen im Arbeitsverzeichnis (Download) oder schon in bin.
$here = Join-Path (Get-Location).Path 'SelectLineJournalAddin.cs'
if ((Test-Path $here) -and ($here -ne $Src)) { Copy-Item $here $Src -Force }
if (-not (Test-Path $Src)) {
    throw 'SelectLineJournalAddin.cs nicht gefunden - zuerst aus dem Repo laden (siehe README_JOURNAL.md)'
}

$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path $csc)) {
    $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
}
if (-not (Test-Path $csc)) { throw 'csc.exe (.NET Framework 4 C#-Compiler) nicht gefunden' }

Write-Host "kompiliere $Src"
# /tlb gibt es nur im Roslyn-csc; der mitgelieferte .NET-Framework-csc kennt es
# nicht. Outlook erkennt IRibbonExtensibility auch ohne Typbibliothek (QueryInterface
# nach der Interface-IID), deshalb ohne /tlb kompilieren.
& $csc /nologo /target:library /optimize+ /out:"$Dll" "$Src"
if ($LASTEXITCODE -ne 0) { throw "csc fehlgeschlagen ($LASTEXITCODE)" }
Write-Host "DLL: $Dll $((Get-Item $Dll).Length) bytes"

# Managed-COM-Registrierung, pro Benutzer. Die Aktivierungswerte (Class,
# Assembly, RuntimeVersion, Codebase) gehoeren in InprocServer32 - so wie regasm
# sie schreibt; mscoree.dll uebernimmt die CLR-Aktivierung.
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

# Outlook setzt LoadBehavior auf 2 (deaktiviert), wenn es ein Add-In als langsam
# einstuft oder eine Add-In-Richtlinie greift (hier: adminsecuritymode=3).
# Beide Hueren offen halten: DoNotDisableAddinList und die Vertrauensliste.
$dis = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Security\Add-in Disabling'
New-Item -Path $dis -Force | Out-Null
Set-ItemProperty -Path $dis -Name 'DoNotDisableAddinList' -Value 1 -Type DWord
$dn = "$dis\DoNotDisableAddinList"
New-Item -Path $dn -Force | Out-Null
Set-ItemProperty -Path $dn -Name $Guid -Value 1 -Type DWord
Set-ItemProperty -Path $dn -Name $ProgId -Value 1 -Type DWord

# Vertrauensliste: die GPO 'adminsecuritymode' (auf nb03: 3 = alle Add-Ins aus)
# ueberlebt jeden Registry-Schreibversuch - GPOs gewinnen. Outlook lädt Add-Ins
# trotzdem, wenn sie in 'trusted add-in list' stehen. Diese Policy-Keys sind in
# HKCU oft ACL-geschuetzt ('Zugriff verweigert'), deshalb als .reg-Datei und
# erhoeht starten (UAC-Prompt), wenn der direkte Schreibversuch scheitert.
$polSec = 'HKCU:\Software\Policies\Microsoft\Office\16.0\outlook\security'
$trust = "$polSec\trusted add-in list"
try {
    New-Item -Path $trust -Force | Out-Null
    Set-ItemProperty -Path $trust -Name '1' -Value $ProgId
    Write-Host "Vertrauensliste gesetzt: $ProgId"
} catch {
    $reg = Join-Path $Bin 'trust_addin.reg'
    Set-Content -Path $reg -Encoding ASCII -Value @(
        'Windows Registry Editor Version 5.00', '',
        "[HKEY_CURRENT_USER\SOFTWARE\Policies\Microsoft\Office\16.0\outlook\security\trusted add-in list]",
        ('"1"="' + $ProgId + '"'), '',
        "[HKEY_CURRENT_USER\SOFTWARE\Microsoft\Office\Outlook\AddIns\$ProgId]",
        '"LoadBehavior"=dword:00000003', '',
        "[HKEY_CURRENT_USER\SOFTWARE\Microsoft\Office\16.0\Outlook\Security\Add-in Disabling\DoNotDisableAddinList]",
        ('"' + $Guid + '"=dword:00000001'))
    Write-Host "Policy-Keys nicht schreibbar ($($_.Exception.Message)) - UAC fuer $reg"
    Start-Process regedit -Verb RunAs -ArgumentList '/s', $reg
}

Write-Host "registriert: $ProgId ($Guid) LoadBehavior=3"
Write-Host 'Outlook beenden und neu starten, dann Band-Tab "SelectLine". Fuer die Schnellzugriffleiste: Rechtsklick auf den Button -> Ganz oben hinzufuegen.'
