Attribute VB_Name = "modEntwicklung"
'==============================================================================
' Nur für die Entwicklung: Quellcode für Git exportieren
'
' Voraussetzung (einmalig): Datei > Optionen > Trust Center > Einstellungen
' für das Trust Center > Makroeinstellungen > "Zugriff auf das
' VBA-Projektobjektmodell vertrauen" aktivieren.
'
' Zielordner: Einstellung "Quellcode-Ordner" (z. B. C:\Work\PDF2E\src),
' sonst Unterordner "src" neben der Arbeitsmappe. Die Dateien landen flach in
' einem Ordner; im Repo gehören sie nach src/kern, src/pdf2e bzw. src/xl2e.
'==============================================================================
Option Explicit

Public Sub Quellcode_Exportieren()
    Dim ziel As String, comp As Object, anzahl As Long

    ziel = EinstellungOderLeer("Quellcode-Ordner")
    If Len(ziel) = 0 Then ziel = ThisWorkbook.Path & "\src"
    If Len(Dir$(ziel, vbDirectory)) = 0 Then MkDir ziel

    On Error GoTo Fehler
    For Each comp In ThisWorkbook.VBProject.VBComponents
        Select Case comp.Type
            Case 1          ' Standardmodul
                comp.Export ziel & "\" & comp.name & ".bas"
                anzahl = anzahl + 1
            Case 2          ' Klassenmodul
                comp.Export ziel & "\" & comp.name & ".cls"
                anzahl = anzahl + 1
            Case 3, 100     ' UserForm, DieseArbeitsmappe/Tabellen: nur der Code als Text
                If comp.CodeModule.CountOfLines > 0 Then
                    CodeAlsText comp, ziel & "\" & DateiName(comp) & "_Code.txt"
                    anzahl = anzahl + 1
                End If
        End Select
    Next comp

    MsgBox anzahl & " Dateien exportiert nach" & vbLf & ziel, vbInformation, TOOL_NAME
    Exit Sub

Fehler:
    MsgBox "Export fehlgeschlagen:" & vbLf & Err.Description & vbLf & vbLf & _
           "Ist der Zugriff auf das VBA-Projektobjektmodell erlaubt (Trust Center)?", vbExclamation, TOOL_NAME
End Sub

' "DieseArbeitsmappe" heißt intern je nach Sprache unterschiedlich - einheitlich exportieren
Private Function DateiName(ByVal comp As Object) As String
    If comp.Type = 100 And comp.name = ThisWorkbook.CodeName Then
        DateiName = "ThisWorkbook"
    Else
        DateiName = comp.name
    End If
End Function

Private Sub CodeAlsText(ByVal comp As Object, ByVal pfad As String)
    Dim f As Integer
    f = FreeFile
    Open pfad For Output As #f
    Print #f, comp.CodeModule.Lines(1, comp.CodeModule.CountOfLines)
    Close #f
End Sub

'------------------------------------------------------------------------------
' Versionsdatei für den Update-Ordner schreiben (ab Starter 1.2.0):
' <Produkt>.version.txt neben dieser Mappe mit Version, Dateiname und Größe.
' Ablauf: Mappe fertig machen, Makro ausführen (speichert die Mappe vorher),
' dann Mappe und Versionsdatei zusammen in den Update-Ordner kopieren.
' Rückschritt: in der Versionsdatei Version und Datei auf die ältere Mappe
' (z. B. PDF2E_1.34.0.xlsm im Update-Ordner) setzen und Groesse anpassen
' oder die Zeile Groesse löschen. Die Starter holen dann diese Version.
'------------------------------------------------------------------------------
Public Sub VersionsdateiSchreiben()
    Dim pfad As String, f As Integer
    On Error GoTo Fehler
    ThisWorkbook.Save
    pfad = ThisWorkbook.Path & "\" & TOOL_NAME & ".version.txt"
    f = FreeFile
    Open pfad For Output As #f
    Print #f, "Version=" & TOOL_VERSION
    Print #f, "Datei=" & ThisWorkbook.Name
    Print #f, "Groesse=" & FileLen(ThisWorkbook.FullName)
    Print #f, "Stand=" & Format$(Now, "yyyy-mm-dd hh:nn")
    Close #f
    MsgBox "Versionsdatei geschrieben:" & vbLf & pfad & vbLf & vbLf & _
           "Mappe (" & ThisWorkbook.Name & ") und Versionsdatei zusammen in den Update-Ordner kopieren." & vbLf & _
           "Wird die Mappe danach noch einmal gespeichert, das Makro erneut ausführen (die Größe ändert sich).", vbInformation, TOOL_NAME
    Exit Sub
Fehler:
    MsgBox "Versionsdatei nicht geschrieben:" & vbLf & Err.Description, vbExclamation, TOOL_NAME
End Sub
