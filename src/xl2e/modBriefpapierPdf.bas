Attribute VB_Name = "modBriefpapierPdf"
' Briefpapier als PDF unter die von Excel erzeugte Rechnung legen (qpdf --underlay)
' und Ausgabe über "Microsoft Print to PDF" (gleiche Lage auf jedem PC).
' Gemeinsam für XL2E und TXT2E (ab TXT2E 1.12.0 / XL2E 1.30.0, vorher in modProdukt von TXT2E).
' Einstellungen: "Briefpapier Seite 1 (PDF)", "Briefpapier Folgeseiten (PDF)", "qpdf-Pfad".
' qpdf: https://qpdf.sourceforge.io (Apache-2.0), keine Installation nötig.
'
' qpdf-Start (ab XL2E 1.55.8 / TXT2E 1.35.8, Franks Test 27.12.2026): Bis dahin lief
' qpdf über "cmd /c qpdf ... > Datei 2>&1", damit die Ausgabe in eine Datei kommt.
' Malwarebytes (Exploit.OfficeSpawningBatchCommands) blockiert, dass Excel cmd.exe
' startet; damit fielen die Prüfung beim Start und das Unterlegen des Briefpapiers
' aus. Jetzt startet QpdfAufruf qpdf.exe direkt per Windows-API (CreateProcessW),
' ohne cmd oder anderen Kommandointerpreter, unsichtbar (CREATE_NO_WINDOW).
' Ausgabe und Fehlerausgabe gehen über ein vererbbares Dateihandle in eine
' Textdatei im TEMP-Ordner, der Exit-Code kommt aus GetExitCodeProcess.
' Lehnt Windows bzw. der Virenschutz den Start ab, kommt eine verständliche
' Meldung (QpdfStartHinweis). Gleiches Muster wie pdftotext in PDF2E.
Option Explicit

Private Const PDF_DRUCKER As String = "Microsoft Print to PDF"
Private Const QPDF_EINSTELLUNG As String = "qpdf-Pfad"
Private Const BP_PDF_SEITE1 As String = "Briefpapier Seite 1 (PDF)"
Private Const BP_PDF_FOLGE As String = "Briefpapier Folgeseiten (PDF)"
Private mPdfDrucker As String       ' gefundener Name samt Anschluss (Ne..:)
Private mPdfDruckerFehlt As Boolean ' einmal gesucht, nicht vorhanden

' qpdf direkt starten (QpdfAufruf), Windows-API
Private Const QPDF_WARTEZEIT_MS As Long = 120000        ' länger = qpdf hängt, wird beendet
Private Const QPDF_ZEIT_UEBERSCHRITTEN As Long = -2     ' Rückgabe von QpdfAufruf
Private Const STARTF_USESHOWWINDOW As Long = &H1
Private Const STARTF_USESTDHANDLES As Long = &H100
Private Const SW_HIDE As Integer = 0
Private Const CREATE_NO_WINDOW As Long = &H8000000
Private Const GENERIC_WRITE As Long = &H40000000
Private Const FILE_SHARE_READ As Long = &H1
Private Const FILE_SHARE_WRITE As Long = &H2
Private Const CREATE_ALWAYS As Long = 2
Private Const FILE_ATTRIBUTE_NORMAL As Long = &H80
Private Const WAIT_TIMEOUT As Long = &H102

Private Type QPDF_SICHERHEIT            ' SECURITY_ATTRIBUTES
    nLength As Long
    lpSecurityDescriptor As LongPtr
    bInheritHandle As Long
End Type

Private Type QPDF_STARTINFO             ' STARTUPINFOW
    cb As Long
    lpReserved As LongPtr
    lpDesktop As LongPtr
    lpTitle As LongPtr
    dwX As Long
    dwY As Long
    dwXSize As Long
    dwYSize As Long
    dwXCountChars As Long
    dwYCountChars As Long
    dwFillAttribute As Long
    dwFlags As Long
    wShowWindow As Integer
    cbReserved2 As Integer
    lpReserved2 As LongPtr
    hStdInput As LongPtr
    hStdOutput As LongPtr
    hStdError As LongPtr
End Type

Private Type QPDF_PROZESS               ' PROCESS_INFORMATION
    hProcess As LongPtr
    hThread As LongPtr
    dwProcessId As Long
    dwThreadId As Long
End Type

Private Declare PtrSafe Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As LongPtr, ByVal lpCommandLine As LongPtr, _
    ByVal lpProcessAttributes As LongPtr, ByVal lpThreadAttributes As LongPtr, ByVal bInheritHandles As Long, _
    ByVal dwCreationFlags As Long, ByVal lpEnvironment As LongPtr, ByVal lpCurrentDirectory As LongPtr, _
    ByRef lpStartupInfo As QPDF_STARTINFO, ByRef lpProcessInformation As QPDF_PROZESS) As Long
Private Declare PtrSafe Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, _
    ByVal dwShareMode As Long, ByRef lpSecurityAttributes As QPDF_SICHERHEIT, ByVal dwCreationDisposition As Long, _
    ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare PtrSafe Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As LongPtr, ByVal dwMilliseconds As Long) As Long
Private Declare PtrSafe Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As LongPtr, ByRef lpExitCode As Long) As Long
Private Declare PtrSafe Function TerminateProcess Lib "kernel32" (ByVal hProcess As LongPtr, ByVal uExitCode As Long) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long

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
            ElseIf rc = -1 Or rc = QPDF_ZEIT_UEBERSCHRITTEN Then   ' nicht gestartet oder hängt
                EinrichtungZeile "PDF-Ausgabe", "qpdf", "Fehler", exe, ausgabe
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
    If rc = -1 Or rc = QPDF_ZEIT_UEBERSCHRITTEN Then    ' nicht gestartet (Virenschutz?) oder hängt: Text aus QpdfAufruf
        Err.Raise vbObjectError + 46, , "Das Briefpapier konnte nicht unterlegt werden." & vbLf & meldung & vbLf & "Briefpapier: " & s1
    End If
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
' Rückgabe: Exit-Code von qpdf; -1 = nicht gestartet, QPDF_ZEIT_UEBERSCHRITTEN =
' nach QPDF_WARTEZEIT_MS beendet. Bei diesen beiden steht in "ausgabe" ein
' verständlicher Text für den Anwender.
' Startet qpdf.exe direkt (CreateProcessW), ohne cmd.exe (siehe Modulkopf).
Private Function QpdfAufruf(ByVal exe As String, ByVal args As String, ByRef ausgabe As String) As Long
    Dim logDatei As String, befehl As String, rc As Long, f As Integer, fehler As Long
    Dim sa As QPDF_SICHERHEIT, si As QPDF_STARTINFO, pi As QPDF_PROZESS, hLog As LongPtr
    ausgabe = vbNullString
    If Not OrdnerVorhanden(Environ$("TEMP")) Then Err.Raise vbObjectError + 13, , "Der Ordner für temporäre Dateien (TEMP) ist nicht vorhanden: " & Environ$("TEMP")
    logDatei = Environ$("TEMP") & "\qpdf_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CLng(Timer * 100) Mod 100000 & ".txt"

    ' Ausgabedatei mit vererbbarem Handle: qpdf schreibt stdout und stderr hinein
    sa.nLength = LenB(sa)
    sa.bInheritHandle = 1
    hLog = CreateFileW(StrPtr(logDatei), GENERIC_WRITE, FILE_SHARE_READ Or FILE_SHARE_WRITE, sa, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0)
    If hLog = -1 Or hLog = 0 Then
        fehler = Err.LastDllError
        ausgabe = "Die Ausgabedatei für qpdf kann im TEMP-Ordner nicht angelegt werden (Windows-Fehler " & fehler & "): " & logDatei
        QpdfAufruf = -1
        Exit Function
    End If

    si.cb = LenB(si)
    si.dwFlags = STARTF_USESTDHANDLES Or STARTF_USESHOWWINDOW
    si.wShowWindow = SW_HIDE
    si.hStdOutput = hLog
    si.hStdError = hLog
    ' Befehlszeile: Programm in Anführungszeichen (Pfade mit Leerzeichen), dann die Argumente.
    ' CreateProcessW darf den Puffer ändern, daher eine eigene Zeichenkette.
    befehl = """" & exe & """ " & args
    If CreateProcessW(StrPtr(exe), StrPtr(befehl), 0, 0, 1, CREATE_NO_WINDOW, 0, 0, si, pi) = 0 Then
        fehler = Err.LastDllError
        CloseHandle hLog
        rc = -1
        ausgabe = QpdfStartHinweis(exe, fehler)
    Else
        CloseHandle pi.hThread
        CloseHandle hLog                    ' qpdf hat eine eigene Kopie des Handles
        If WaitForSingleObject(pi.hProcess, QPDF_WARTEZEIT_MS) = WAIT_TIMEOUT Then
            TerminateProcess pi.hProcess, 1
            rc = QPDF_ZEIT_UEBERSCHRITTEN
        ElseIf GetExitCodeProcess(pi.hProcess, rc) = 0 Then
            rc = -1
            ausgabe = "Das Ergebnis von qpdf ist nicht lesbar (Windows-Fehler " & Err.LastDllError & ", " & exe & ")."
        End If
        CloseHandle pi.hProcess
    End If

    If DateiVorhanden(logDatei) Then
        If Len(ausgabe) = 0 Then
            f = FreeFile
            Open logDatei For Input As #f
            If LOF(f) > 0 Then ausgabe = Input$(LOF(f), #f)
            Close #f
            ausgabe = Trim$(Replace(Replace(ausgabe, vbCrLf, vbLf), vbCr, vbLf))
        End If
        On Error Resume Next
        Kill logDatei
        On Error GoTo 0
    End If
    If rc = QPDF_ZEIT_UEBERSCHRITTEN Then
        ausgabe = "qpdf hat nach " & QPDF_WARTEZEIT_MS \ 1000 & " Sekunden nicht geantwortet und wurde beendet (" & exe & "). " & _
                  "Möglicherweise hält der Virenschutz das Programm an. Bitte die Meldungen des Virenschutzes prüfen."
    End If
    QpdfAufruf = rc
End Function

' Verständlicher Text, wenn Windows qpdf.exe nicht startet (Windows-Fehlercode aus CreateProcessW)
Private Function QpdfStartHinweis(ByVal exe As String, ByVal fehler As Long) As String
    Dim s As String
    Select Case fehler
        Case 2, 3                           ' Datei bzw. Pfad nicht gefunden
            s = "qpdf.exe wurde nicht gefunden oder ist nicht erreichbar (Netzlaufwerk getrennt?)."
        Case 5, 1260                        ' Zugriff verweigert, durch Richtlinie gesperrt
            s = "Windows hat den Start von qpdf.exe verweigert. Häufige Ursache: Der Virenschutz oder eine " & _
                "Richtlinie der Firma erlaubt nicht, dass Excel Programme startet. Bitte in den Meldungen des " & _
                "Virenschutzes nachsehen und die Freigabe mit dem zuständigen IT-Betreuer klären."
        Case 225, 226                       ' Virus erkannt / Datei vom Virenschutz entfernt
            s = "Der Virenschutz hat qpdf.exe als verdächtig eingestuft und den Start verhindert. " & _
                "Bitte die Meldungen des Virenschutzes prüfen und mit dem zuständigen IT-Betreuer klären."
        Case 193, 216                       ' keine gültige Windows-Anwendung / falsche Bitness
            s = "qpdf.exe ist keine für diesen PC passende Windows-Anwendung (beschädigt oder falsche Ausgabe). " & _
                "Den Ordner qpdf aus dem ZIP neu kopieren."
        Case Else
            s = "qpdf.exe konnte nicht gestartet werden. Möglicherweise blockiert der Virenschutz den Start; " & _
                "bitte dessen Meldungen prüfen."
    End Select
    QpdfStartHinweis = s & " (Windows-Fehler " & fehler & ", " & exe & ")"
End Function
