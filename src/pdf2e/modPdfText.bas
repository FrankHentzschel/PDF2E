Attribute VB_Name = "modPdfText"
'==============================================================================
' PDF-Text auslesen mit pdftotext (Xpdf-Kommandozeilenwerkzeug)
'==============================================================================
Option Explicit

' Liefert den Text der PDF. modus "layout" (Standard): Spalten bleiben erhalten.
' modus "raw": Text in der Reihenfolge der PDF, für das Tabellen-Layout der
' BSI-Rechnung (ParseBSITabelle), bei dem -layout den Summenblock verschiebt.
' Seiten sind durch Seitenvorschub (Chr(12)) getrennt, Zeilenenden sind vbLf.
Public Function PdfZuText(ByVal pdfPfad As String, Optional ByVal modus As String = "layout") As String
    Dim exe As String, txtPfad As String, cmd As String, rc As Long, s As String

    exe = PfadBereinigt(Einstellung("pdftotext-Pfad"))
    If Len(exe) = 0 Then Err.Raise vbObjectError + 10, , "Im Blatt 'Einstellungen' ist kein pdftotext-Pfad eingetragen (Zeile 'pdftotext-Pfad', z. B. C:\PDF2E\pdftotext.exe)."
    If Not DateiVorhanden(exe) Then Err.Raise vbObjectError + 10, , "pdftotext nicht gefunden: " & exe & vbLf & _
        "Bitte die Zeile 'pdftotext-Pfad' im Blatt 'Einstellungen' prüfen (pdftotext.exe liegt im ZIP)."
    If Not DateiVorhanden(pdfPfad) Then Err.Raise vbObjectError + 11, , "PDF nicht gefunden: " & pdfPfad
    If Not OrdnerVorhanden(Environ$("TEMP")) Then Err.Raise vbObjectError + 13, , "Der Ordner für temporäre Dateien (TEMP) ist nicht vorhanden: " & Environ$("TEMP")

    txtPfad = Environ$("TEMP") & "\zugferd_" & Format$(Now, "yyyymmdd_hhnnss") & IIf(modus = "layout", "", "_" & modus) & ".txt"
    cmd = """" & exe & """ -" & modus & " -enc UTF-8 """ & pdfPfad & """ """ & txtPfad & """"
    rc = CreateObject("WScript.Shell").Run(cmd, 0, True)
    If rc <> 0 Or Not DateiVorhanden(txtPfad) Then
        Err.Raise vbObjectError + 12, , "pdftotext meldet Fehler (Code " & rc & ") für " & pdfPfad
    End If

    s = DateiLesenUtf8(txtPfad)
    If UCase$(EinstellungOderLeer("Textdatei behalten")) = "JA" Then
        Protokoll "Info", "pdftotext-Ausgabe gespeichert: " & txtPfad
    Else
        On Error Resume Next            ' Aufräumen darf das Einlesen nicht abbrechen
        Kill txtPfad
        On Error GoTo 0
    End If

    s = Replace(s, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    PdfZuText = s
End Function

Private Function DateiLesenUtf8(ByVal pfad As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2            ' Text
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile pfad
    DateiLesenUtf8 = st.ReadText(-1)
    st.Close
End Function
