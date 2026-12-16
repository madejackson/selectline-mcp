Attribute VB_Name = "SelectLineJournal"
' SelectLine Kontaktjournal - Ribbon-Button fuer Outlook.
'
' Der Button schreibt die EntryIDs der markierten Mails in
'   %LOCALAPPDATA%\SelectLineJournal\journal_trigger.json
' Die Station (sl_journal_hotkey.pyw) liest die Datei und legt die Mails in
' SelectLine ab - Mandant nach Mailbox, ohne Dialog.
'
' An das Band stellen: Rechtsklick auf das Band -> "Ganz oben" -> Schnellschritt
'liste, dort "SelectLineJournal.SelectLineAblegen" aufnehmen. Alternativ
' Rechtsklick auf den Button im Outlook-VBA-Editor (VBE) -> "Fuenf
' Symbolleisten-Schaltflaechen erstellen" und die Schaltflaeche ans Band ziehen.

Private Const TRIGGER_FILE = "journal_trigger.json"

Public Sub SelectLineAblegen()
    Dim ids As String
    Dim count As Long
    Dim item As Object

    ids = ""
    count = 0
    On Error Resume Next
    For Each item In Outlook.ActiveExplorer.Selection
        If item.Class = olMail Then
            ids = ids & IIf(Len(ids) > 0, ",", "") & """" & item.EntryID & """"
            count = count + 1
        End If
    Next
    On Error GoTo 0

    If count = 0 Then
        MsgBox "Keine E-Mail ausgewaehlt.", vbInformation, "SelectLine Kontaktjournal"
        Exit Sub
    End If

    Dim dirPath As String
    dirPath = Environ("LOCALAPPDATA") & "\SelectLineJournal"
    If Dir(dirPath, vbDirectory) = "" Then MkDir dirPath

    Dim json As String
    json = "{" & Chr(34) & "ts" & Chr(34) & ": " & Format(Now, "yyyymmddhhnnss") & _
           ", " & Chr(34) & "source" & Chr(34) & ": ""ribbon"", " & _
           Chr(34) & "count" & Chr(34) & ": " & count & ", " & _
           Chr(34) & "ids" & Chr(34) & ": [" & ids & "]}"

    Dim f As Integer
    f = FreeFile
    Open dirPath & "\" & TRIGGER_FILE For Output As #f
    Print #f, json
    Close #f

    ' Kurze Rueckmeldung ohne Dialog: Statuszeile.
    On Error Resume Next
    Outlook.ActiveExplorer.StatusBar = _
        "SelectLine: " & count & " Mail(s) ans Journal-Team uebergeben"
    On Error GoTo 0
End Sub
