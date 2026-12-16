r"""Install the Outlook ribbon button for the SelectLine Kontaktjournal.

    py -3.12 install_vba.py

Imports SelectLineJournal.bas into Outlook's VBA project (ThisOutlookSession)
and enables VBE access. The button writes the selected mail EntryIDs to
%LOCALAPPDATA%\SelectLineJournal\journal_trigger.json; the station
(sl_journal_hotkey.pyw) journals them.

Afterwards add the macro to the top bar: right-click the ribbon ->
"Ganz oben" (Schnellschrittliste) -> "Weitere Befehle..." -> category
"Makros" -> SelectLineJournal.SelectLineAblegen -> Add.
"""
import os
import sys
import winreg

VENDOR = "Microsoft Office"
VERSION = "16.0"
SEC_KEY = r"Software\Microsoft\Office\%s\Outlook\Security" % VERSION
MACRO_KEY = r"Software\Microsoft\Office\%s\Outlook\Security" % VERSION


def enable_vbe() -> str:
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, SEC_KEY) as key:
        winreg.SetValueEx(key, "AccessVBOM", 0, winreg.REG_DWORD, 1)
    return "AccessVBOM=1 (VBE-Zugriff erlaubt)"


def import_module(bas_path: str) -> str:
    import win32com.client
    # Late binding: the cached gen_py wrapper of Outlook.Application has no VBE
    # property (it is hidden while AccessVBOM=0), so early binding fails.
    outlook = win32com.client.dynamic.Dispatch("Outlook.Application")
    try:
        vbe = outlook.VBE
    except Exception as e:
        raise SystemExit(
            "VBE nicht erreichbar (%s). AccessVBOM ist gesetzt - Outlook "
            "beenden und neu starten, dann erneut laufen lassen." % str(e)[:120])
    proj = vbe.ActiveVBProject
    name = "SelectLineJournal"
    for i in range(proj.VBComponents.Count, 0, -1):
        comp = proj.VBComponents.Item(i)
        if str(comp.Name) == name:
            proj.VBComponents.Remove(comp)
    comp = proj.VBComponents.Import(bas_path)
    return "Modul '%s' importiert in '%s'" % (comp.Name, proj.Name)


def macro_security() -> str:
    """Tell the user what Outlook will allow; changing it is a UI decision."""
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, MACRO_KEY) as key:
            val, _ = winreg.QueryValueEx(key, "Level")
        names = {0: "alle Makros ausfuehren (ohne Nachfragen)",
                 1: "Benachrichtigung bei unsignierten Makros",
                 2: "unsignierte Makros deaktiveren",
                 3: "alle Makros deaktiveren"}
        return "Makrosicherheit (Registry Level %s): %s" % (val, names.get(val, "unbekannt"))
    except OSError:
        return "Makrosicherheit: Standard (Outlook fragt beim ersten Start)"


def main() -> int:
    here = os.path.dirname(os.path.abspath(__file__))
    bas = os.path.join(here, "SelectLineJournal.bas")
    if not os.path.exists(bas):
        print("SelectLineJournal.bas fehlt in %s" % here)
        return 1
    print(enable_vbe())
    print(macro_security())
    print(import_module(bas))
    print("\nans Band/Schnellschrittliste:")
    print("  1. Outlook neu starten (Makrosicherheit neu geladen)")
    print("  2. Rechtsklick auf das Band -> 'Ganz oben' -> 'Weitere Befehle...'")
    print("  3. Liste 'Befehle nicht im Band' -> Kategorie 'Makros'")
    print("  4. 'SelectLineJournal.SelectLineAblegen' -> Hinzufuegen -> OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
