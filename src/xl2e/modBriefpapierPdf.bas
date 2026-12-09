Attribute VB_Name = "modBriefpapierPdf"
' Briefpapier als PDF unter die von Excel erzeugte Rechnung legen (qpdf --underlay)
' und Ausgabe über "Microsoft Print to PDF" (gleiche Lage auf jedem PC).
' Gemeinsam für XL2E und TXT2E (ab TXT2E 1.12.0 / XL2E 1.30.0, vorher in modProdukt von TXT2E).
' Einstellungen: "Briefpapier Seite 1 (PDF)", "Briefpapier Folgeseiten (PDF)", "qpdf-Pfad".
' qpdf: https://qpdf.sourceforge.io (Apache-2.0), keine Installation nötig.
Option Explicit

Private Const PDF_DRUCKER As String = "Microsoft Print to PDF"
Private Const QPDF_EINSTELLUNG As String = "qpdf-Pfad"
Private Const BP_PDF_SEITE1 As String = "Briefpapier Seite 1 (PDF)"
Private Const BP_PDF_FOLGE As String = "Briefpapier Folgeseiten (PDF)"
Private mPdfDrucker As String       ' gefundener Name samt Anschluss (Ne..:)
Private mPdfDruckerFehlt As Boolean ' einmal gesucht, nicht vorhanden

' Zeilen für "Einrichtung prüfen" (nur wenn "Briefpapier Seite 1 (PDF)" gesetzt ist)
Public Sub EinrichtungBriefpapierPdf()
    Dim exe As String, rc As Long, ausgabe As String
    If Len(PfadEinstellung(BP_PDF_SEITE1)) > 0 Then
        EinrichtungDatei "PDF-Ausgabe", BP_PDF_SEITE1, True, "Briefpapier als PDF, erste Seite"
        EinrichtungDatei "PDF-Ausgabe", BP_PDF_FOLGE, False, "Briefpapier als PDF, Folgeseiten"
        exe = QpdfPfad()
        If Len(exe) > 0 Then
            ' Probelauf: startet qpdf.exe auf diesem PC (fehlende DLL/Laufzeit, Virenschutz)?
            rc = QpdfAufruf(exe, "--version", ausgabe)
            If rc = 0 And InStr(1, ausgabe, "qpdf version", vbTextCompare) > 0 Then
                EinrichtungZeile "PDF-Ausgabe", "qpdf", "OK", exe, Split(ausgabe & vbLf, vbLf)(0)
            ElseIf rc = -1073741515 Or rc = -1073741701 Then      ' 0xC0000135 DLL fehlt, 0xC000007B falsche Bitness
                EinrichtungZeile "PDF-Ausgabe", "qpdf", "Fehler", exe, "qpdf.exe startet nicht, eine DLL fehlt (Code " & rc & "). " & _
                    "Den ganzen Ordner bin mit allen DLLs kopieren; hilft das nicht, 'Microsoft Visual C++ Redistributable x64' installieren oder die mingw64-Ausgabe von qpdf nehmen."
            Else
                EinrichtungZeile "PDF-Ausgabe", "qpdf", "Fehler", exe, "qpdf.exe --version liefert keine Versionsnummer (Code " & rc & ")" & _
                    IIf(Len(ausgabe) > 0, ": " & Left$(Replace(ausgabe, vbLf, " "), 200), "") & _
                    ". In der Eingabeaufforderung '" & exe & " --version' testen; Virenschutz/Unblock-File prüfen."
            End If
        Else
            EinrichtungZeile "PDF-Ausgabe", "qpdf", "Fehler", IIf(Len(PfadEinstellung(QPDF_EINSTELLUNG)) > 0, PfadEinstellung(QPDF_EINSTELLUNG), "(nicht gefunden)"), _
                "qpdf.exe fehlt. Ordner qpdf (mit bin\qpdf.exe und DLLs) neben die Programmmappe legen oder Zeile '" & QPDF_EINSTELLUNG & "' im Blatt 'Einstellungen' setzen."
        End If
    End If
End Sub

' Excel richtet auch "Als PDF speichern" am aktiven Drucker aus: Mit einem
' Bürodrucker (z. B. HP) lag das Briefpapier 4 mm tiefer als mit "Microsoft
' Print to PDF" (gemessen 06.12.2026). Daher für den Export kurz auf diesen
' Drucker umschalten. Rückgabe: bisheriger Drucker ("" = nichts umgeschaltet).
Public Function PdfDruckerSetzen() As String
    Dim alt As String, i As Long, drucker As String, wort As Variant
    On Error Resume Next
    alt = Application.ActivePrinter
    If InStr(1, alt, PDF_DRUCKER, vbTextCompare) = 1 Then Exit Function     ' schon aktiv
    If Len(mPdfDrucker) > 0 Then
        Application.ActivePrinter = mPdfDrucker
        If Err.Number = 0 Then PdfDruckerSetzen = alt: Exit Function
        Err.Clear: mPdfDrucker = vbNullString
    End If
    If mPdfDruckerFehlt Then Exit Function
    For Each wort In Array(" auf ", " on ")         ' Excel deutsch bzw. englisch
        For i = 0 To 30
            drucker = PDF_DRUCKER & wort & "Ne" & Format$(i, "00") & ":"
            Err.Clear
            Application.ActivePrinter = drucker
            If Err.Number = 0 Then
                mPdfDrucker = drucker
                PdfDruckerSetzen = alt
                Exit Function
            End If
        Next i
    Next wort
    Err.Clear
    mPdfDruckerFehlt = True
    Protokoll "Info", "PDF: Drucker '" & PDF_DRUCKER & "' nicht gefunden, das Briefpapier wird mit dem aktuellen Drucker ausgerichtet (" & alt & ")."
End Function

Public Sub DruckerZurueck(ByVal alt As String)
    If Len(alt) = 0 Then Exit Sub
    On Error Resume Next
    Application.ActivePrinter = alt
End Sub

' Einstellungen "Briefpapier Seite 1 (PDF)" und "Briefpapier Folgeseiten (PDF)"
' (Folgeseiten leer = Folgeseiten ohne Briefpapier). Rückgabe Array(qpdf,
' Seite 1, Folgeseiten) oder Empty = nicht eingestellt bzw. auf Wunsch des
' Anwenders ohne PDF-Briefpapier weiter (dann Excel-Vorlage bzw. Text-Briefkopf).
Public Function BriefpapierPdf() As Variant
    Dim s1 As String, fs As String, exe As String, fehlt As String
    s1 = PfadEinstellung(BP_PDF_SEITE1)
    If Len(s1) = 0 Then Exit Function
    fs = PfadEinstellung(BP_PDF_FOLGE)
    If Not DateiVorhanden(s1) Then fehlt = fehlt & vbLf & "- " & BP_PDF_SEITE1 & ": " & s1
    If Len(fs) > 0 Then
        If Not DateiVorhanden(fs) Then fehlt = fehlt & vbLf & "- " & BP_PDF_FOLGE & ": " & fs
    End If
    exe = QpdfPfad()
    If Len(exe) = 0 Then fehlt = fehlt & vbLf & "- qpdf.exe (Zeile '" & QPDF_EINSTELLUNG & "' bzw. Ordner qpdf\bin neben " & ThisWorkbook.Name & ")"
    If Len(fehlt) > 0 Then
        Protokoll "Warnung", "Briefpapier als PDF nicht möglich, nicht gefunden:" & Replace(fehlt, vbLf, " ")
        Application.ScreenUpdating = True
        If MsgBox("Das Briefpapier als PDF kann nicht verwendet werden. Nicht gefunden oder nicht erreichbar:" & fehlt & vbLf & vbLf & _
                  "OK: ohne PDF-Briefpapier weiter (Briefpapier-Vorlage bzw. Briefkopf als Text)." & vbLf & _
                  "Abbrechen: abbrechen und die Zeilen im Blatt 'Einstellungen' prüfen.", _
                  vbOKCancel + vbExclamation, TOOL_NAME) <> vbOK Then
            Err.Raise vbObjectError + 45, , "Abgebrochen: Briefpapier als PDF nicht verfügbar." & fehlt
        End If
        Exit Function
    End If
    BriefpapierPdf = Array(exe, s1, fs)
End Function

' qpdf.exe: Einstellung "qpdf-Pfad" (auch aus dem Blatt Arbeitsplatz), sonst
' qpdf\bin\qpdf.exe bzw. qpdf\qpdf.exe im Ordner der Programmmappe. Leer = nicht gefunden.
Private Function QpdfPfad() As String
    Dim p As String, k As Variant
    p = PfadEinstellung(QPDF_EINSTELLUNG)
    If Len(p) > 0 Then
        If DateiVorhanden(p) Then QpdfPfad = p: Exit Function
        ' Ordner eingetragen (z. B. E:\TXT2E\qpdf): darin bin\qpdf.exe bzw. qpdf.exe suchen
        If OrdnerVorhanden(p) Then
            For Each k In Array("\bin\qpdf.exe", "\qpdf.exe")
                If DateiVorhanden(p & k) Then QpdfPfad = p & k: Exit Function
            Next k
        End If
        Exit Function
    End If
    For Each k In Array("\qpdf\bin\qpdf.exe", "\qpdf\qpdf.exe", "\qpdf.exe")
        If DateiVorhanden(ThisWorkbook.Path & k) Then QpdfPfad = ThisWorkbook.Path & k: Exit Function
    Next k
End Function

' Briefpapier-PDF unter das von Excel erzeugte PDF legen: Seite 1 unter die
' erste Seite, Folgeseiten (falls angegeben) unter alle weiteren. Das Ergebnis
' ersetzt "ziel". qpdf skaliert das Briefpapier auf die Seitengröße (A4).
Public Sub BriefpapierUnterlegen(ByVal ziel As String, ByVal exe As String, ByVal s1 As String, ByVal fs As String)
    Dim tmp As String, args As String, seiten As Long, rc As Long, meldung As String
    tmp = Left$(ziel, InStrRev(ziel, ".") - 1) & "_bp.pdf"
    If DateiVorhanden(tmp) Then DateiLoeschen tmp
    seiten = QpdfSeiten(exe, ziel)
    args = """" & ziel & """ --underlay """ & s1 & """ --to=1 --from=1 --"
    If seiten > 1 And Len(fs) > 0 Then args = args & " --underlay """ & fs & """ --to=2-z --from=1 --repeat=1 --"
    args = args & " """ & tmp & """"
    rc = QpdfAufruf(exe, args, meldung)
    ' qpdf: 0 = OK, 3 = OK mit Warnungen, 2 = Fehler
    If (rc <> 0 And rc <> 3) Or Not DateiVorhanden(tmp) Then
        Err.Raise vbObjectError + 46, , "qpdf konnte das Briefpapier nicht unterlegen (Code " & rc & ")." & _
            IIf(Len(meldung) > 0, vbLf & meldung, "") & vbLf & "Briefpapier: " & s1
    End If
    If rc = 3 Then Protokoll "Info", "qpdf meldet Warnungen beim Unterlegen des Briefpapiers: " & Replace(meldung, vbLf, " ")
    DateiUmbenennen tmp, ziel
    Protokoll "Info", "Briefpapier als PDF unterlegt (" & seiten & IIf(seiten = 1, " Seite", " Seiten") & "): " & s1 & _
                      IIf(seiten > 1 And Len(fs) > 0, " / " & fs, "")
End Sub

' Seitenzahl eines PDF (qpdf --show-npages), 0 = unbekannt
Private Function QpdfSeiten(ByVal exe As String, ByVal pdf As String) As Long
    Dim meldung As String, rc As Long
    rc = QpdfAufruf(exe, "--show-npages """ & pdf & """", meldung)
    If rc = 0 Then QpdfSeiten = CLng(Val(Trim$(meldung)))
End Function

' qpdf unsichtbar ausführen, Ausgabe (stdout und stderr) in "ausgabe".
' Rückgabe: Exit-Code von qpdf, -1 = nicht gestartet oder Zeit überschritten.
Private Function QpdfAufruf(ByVal exe As String, ByVal args As String, ByRef ausgabe As String) As Long
    Dim sh As Object, logDatei As String, cmd As String, rc As Long, f As Integer
    If Not OrdnerVorhanden(Environ$("TEMP")) Then Err.Raise vbObjectError + 13, , "Der Ordner für temporäre Dateien (TEMP) ist nicht vorhanden: " & Environ$("TEMP")
    logDatei = Environ$("TEMP") & "\qpdf_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CLng(Timer * 100) Mod 100000 & ".txt"
    ' cmd /c "..." mit äußeren Anführungszeichen, damit Pfade mit Leerzeichen gehen
    cmd = "cmd /c """"" & exe & """ " & args & " > """ & logDatei & """ 2>&1"""
    Set sh = CreateObject("WScript.Shell")
    On Error Resume Next
    rc = sh.Run(cmd, 0, True)
    If Err.Number <> 0 Then rc = -1: ausgabe = "qpdf nicht startbar: " & Err.Description
    On Error GoTo 0
    If DateiVorhanden(logDatei) Then
        f = FreeFile
        Open logDatei For Input As #f
        If LOF(f) > 0 Then ausgabe = Input$(LOF(f), #f)
        Close #f
        ausgabe = Trim$(Replace(Replace(ausgabe, vbCrLf, vbLf), vbCr, vbLf))
        On Error Resume Next
        Kill logDatei
        On Error GoTo 0
    End If
    QpdfAufruf = rc
End Function
