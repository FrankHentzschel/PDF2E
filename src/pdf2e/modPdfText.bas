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
    ' Ein anderes Programm im Pfad (z. B. ein Editor) würde unsichtbar starten und Excel
    ' anhalten, bis es beendet wird (ab PDF2E 1.61.6)
    If Not (LCase$(Mid$(exe, InStrRev(exe, "\") + 1)) Like "*pdftotext*.exe") Then Err.Raise vbObjectError + 10, , _
        "Die Zeile 'pdftotext-Pfad' im Blatt 'Einstellungen' zeigt nicht auf pdftotext.exe:" & vbLf & exe & vbLf & _
        "Bitte den Pfad zu pdftotext.exe eintragen (liegt im ZIP)."
    If Not DateiVorhanden(pdfPfad) Then Err.Raise vbObjectError + 11, , "PDF nicht gefunden: " & pdfPfad
    If Not OrdnerVorhanden(Environ$("TEMP")) Then Err.Raise vbObjectError + 13, , "Der Ordner für temporäre Dateien (TEMP) ist nicht vorhanden: " & Environ$("TEMP")

    txtPfad = Environ$("TEMP") & "\zugferd_" & Format$(Now, "yyyymmdd_hhnnss") & IIf(modus = "layout", "", "_" & modus) & ".txt"
    cmd = """" & exe & """ -" & modus & " -enc UTF-8 """ & pdfPfad & """ """ & txtPfad & """"
    rc = CreateObject("WScript.Shell").Run(cmd, 0, True)
    If rc <> 0 Or Not DateiVorhanden(txtPfad) Then
        Select Case rc          ' Exitcodes von pdftotext (Xpdf)
            Case 1: Err.Raise vbObjectError + 12, , "Die Datei lässt sich nicht als PDF lesen (beschädigt, unvollständig kopiert " & _
                    "oder keine echte PDF-Datei):" & vbLf & pdfPfad
            Case 2: Err.Raise vbObjectError + 12, , "pdftotext kann die Textdatei im TEMP-Ordner nicht schreiben (" & Environ$("TEMP") & "). " & _
                    "Speicherplatz oder Rechte prüfen."
            Case 3: Err.Raise vbObjectError + 12, , "Die PDF ist geschützt (Kennwort oder Kopierschutz), ihr Text kann nicht gelesen werden:" & vbLf & pdfPfad
            Case Else: Err.Raise vbObjectError + 12, , "pdftotext meldet Fehler (Code " & rc & ") für " & pdfPfad
        End Select
    End If

    s = DateiLesenUtf8(txtPfad)
    If UCase$(EinstellungOderLeer("Textdatei behalten")) = "JA" Then
        Protokoll "Info", "pdftotext-Ausgabe gespeichert: " & txtPfad
    Else
        On Error Resume Next            ' Aufräumen darf das Einlesen nicht abbrechen
        Kill txtPfad
        On Error GoTo 0
    End If

    If Len(Trim$(Replace(Replace(Replace(s, vbCr, ""), vbLf, ""), Chr$(12), ""))) = 0 Then
        Err.Raise vbObjectError + 14, , "Die PDF enthält keinen lesbaren Text, vermutlich ist sie eingescannt oder ein Bild:" & vbLf & pdfPfad & vbLf & _
            "Eingelesen werden können nur Rechnungen, die direkt aus der BSI-Software als PDF gedruckt wurden."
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
