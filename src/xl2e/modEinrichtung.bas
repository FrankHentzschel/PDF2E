Attribute VB_Name = "modEinrichtung"
'==============================================================================
' Einrichtung prüfen (ab PDF2E 1.29.0 / XL2E 1.18.0), gemeinsam für PDF2E und XL2E
'
' Geht alles durch, was außerhalb der Mappe stimmen muss: Ordner und Dateien
' aus den Einstellungen, Backend und Access-Engine, Verweise im VBA-Projekt,
' Smart-Tools-Lizenz, Outlook, Ablagefenster, Stammdaten der Brauerei.
' Ergebnis im Blatt "Einrichtung" (wird angelegt), je Zeile OK / Hinweis /
' Warnung / Fehler mit Abhilfe. Produktspezifisches (pdftotext, Briefpapier)
' steuert modProdukt.EinrichtungProdukt bei.
'
' Aufruf: Schaltfläche "Einrichtung prüfen" im Blatt Start, Makro
' <Produkt>_EinrichtungPruefen, und still beim Start (Einstellung
' "Einrichtung beim Start prüfen", leer = Ja): dann nur bei Fehlern eine Meldung.
' Die Prüfung verändert nichts außer dem Blatt "Einrichtung" (Schreibproben
' werden sofort gelöscht).
'==============================================================================
Option Explicit

Public Const BLATT_EINRICHTUNG As String = "Einrichtung"
Private Const E_OK As String = "OK"
Private Const E_HINWEIS As String = "Hinweis"
Private Const E_WARNUNG As String = "Warnung"
Private Const E_FEHLER As String = "Fehler"
Private Const MOTW_ABHILFE As String = "Windows hat die Datei als 'aus dem Internet' markiert (Download, Mail-Anhang, " & _
    "TeamViewer). Excel sperrt dann ggf. Makros oder öffnet sie in der geschützten Ansicht. Abhilfe: Rechtsklick auf die " & _
    "Datei > Eigenschaften > 'Zulassen' anhaken > OK, oder PowerShell: Unblock-File -Path ""<Datei>"""

Private mWs As Worksheet
Private mZeile As Long
Private mFehler As Long
Private mWarnungen As Long
Private mOhneMeldung As Boolean

' Makro für die Schaltfläche "Einrichtung prüfen"
Public Sub EinrichtungPruefen()
    If Not AktionBeginnen("Einrichtung prüfen") Then Exit Sub
    On Error GoTo Fehler
    EinrichtungPruefenAblauf
    ExcelZuruecksetzen
    AktionBeenden
    Exit Sub
Fehler:
    AktionFehler "Einrichtung prüfen"
End Sub

Private Sub EinrichtungPruefenAblauf()
    EinrichtungAusfuehren False
End Sub

' Beim Start (nach dem Splash): still, Meldung nur bei Fehlern
Public Sub EinrichtungBeimStart()
    On Error GoTo Ende
    Select Case UCase$(Trim$(EinstellungOderLeer("Einrichtung beim Start prüfen")))
        Case "NEIN", "N", "AUS", "0", "FALSCH": Exit Sub
    End Select
    EinrichtungAusfuehren True
Ende:
End Sub

' Nur das Blatt "Einrichtung" aktualisieren, ohne jede Meldung (Diagnose-Export)
Public Sub EinrichtungOhneMeldung()
    mOhneMeldung = True
    EinrichtungAusfuehren True
    mOhneMeldung = False
End Sub

Private Sub EinrichtungAusfuehren(ByVal still As Boolean)
    Dim gespeichert As Boolean, ereignisse As Boolean, txt As String
    gespeichert = ThisWorkbook.Saved
    ereignisse = Application.EnableEvents
    On Error GoTo Fehler
    Application.EnableEvents = False
    Application.StatusBar = TOOL_NAME & ": Einrichtung wird geprüft ..."
    BlattVorbereiten
    mFehler = 0: mWarnungen = 0

    PruefeProgramm
    PruefeVerweise
    PruefeOrdner
    PruefeBackend
    PruefeAdapter
    PruefeOutlook
    PruefeAblage
    PruefeLogos
    PruefeStammdaten
    On Error Resume Next
    Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!EinrichtungProdukt"     ' modProdukt
    If Err.Number <> 0 Then Zeile "Programm", "Produktprüfung", E_HINWEIS, Err.Description, ""
    On Error GoTo Fehler

    BlattAbschliessen
    Application.StatusBar = False
    Application.EnableEvents = ereignisse
    If still Then
        ThisWorkbook.Saved = gespeichert        ' Mehrplatz: Mappe schreibgeschützt, keine Speicherfrage
        If mFehler = 0 Or mOhneMeldung Then Exit Sub
        Protokoll "Warnung", "Einrichtung prüfen: " & mFehler & " Fehler, " & mWarnungen & " Warnungen (Blatt " & BLATT_EINRICHTUNG & ")"
        If MsgBox("Die Prüfung der Einrichtung meldet " & mFehler & " Fehler" & _
                  IIf(mWarnungen > 0, " und " & mWarnungen & " Warnung(en)", "") & "." & vbLf & vbLf & _
                  "Ohne Behebung schlagen Einlesen oder E-Rechnung erzeugen voraussichtlich fehl." & vbLf & _
                  "Blatt '" & BLATT_EINRICHTUNG & "' jetzt anzeigen?", vbYesNo + vbExclamation, TOOL_NAME) = vbYes Then mWs.Activate
    Else
        ThisWorkbook.Saved = gespeichert
        mWs.Activate
        Protokoll "Info", "Einrichtung geprüft: " & mFehler & " Fehler, " & mWarnungen & " Warnungen"
        MsgBox "Einrichtung geprüft:" & vbLf & vbLf & _
               mFehler & " Fehler" & vbLf & mWarnungen & " Warnung(en)" & vbLf & vbLf & _
               IIf(mFehler + mWarnungen = 0, "Alles in Ordnung.", "Einzelheiten und Abhilfe im Blatt '" & BLATT_EINRICHTUNG & "'."), _
               IIf(mFehler > 0, vbExclamation, vbInformation), TOOL_NAME
    End If
    Exit Sub
Fehler:
    txt = Err.Description
    Application.StatusBar = False
    Application.EnableEvents = ereignisse
    If Not still Then MsgBox "Die Prüfung der Einrichtung ist abgebrochen:" & vbLf & txt, vbExclamation, TOOL_NAME
    Protokoll "Warnung", "Einrichtung prüfen abgebrochen: " & txt
End Sub

' Schaltflächen "Einrichtung prüfen" und "Diagnose exportieren" (ab 1.32.0 / 1.23.0)
' unter den Schaltflächen im Blatt Start, falls sie fehlen (ältere Mappen).
' Ändert den Speicherstatus nicht.
Public Sub EinrichtungSchaltflaeche()
    SchaltflaecheErgaenzen "EinrichtungPruefen", "Einrichtung prüfen"
    SchaltflaecheErgaenzen "DiagnoseExportieren", "Diagnose exportieren"
End Sub

Private Sub SchaltflaecheErgaenzen(ByVal makro As String, ByVal beschriftung As String)
    Dim ws As Worksheet, shp As Shape, s As Shape, unten As Double, links As Double, gespeichert As Boolean
    On Error GoTo Ende
    gespeichert = ThisWorkbook.Saved
    Set ws = ThisWorkbook.Worksheets("Start")
    links = -1
    For Each s In ws.Shapes
        If s.Name = TOOL_NAME & "_" & makro Then Exit Sub
        If Left$(s.Name, Len(TOOL_NAME) + 1) = TOOL_NAME & "_" Then
            If s.Top + s.Height > unten Then unten = s.Top + s.Height
            If links < 0 Or s.Left < links Then links = s.Left
        End If
    Next s
    If links < 0 Then Exit Sub                  ' keine Schaltflächen: Einrichten legt sie an
    Set shp = ws.Shapes.AddShape(5, links, unten + 6, 160, 26)
    With shp
        .Name = TOOL_NAME & "_" & makro
        .OnAction = makro
        .Placement = xlFreeFloating
        .Fill.ForeColor.RGB = RGB(90, 90, 90)
        .Line.Visible = msoFalse
        With .TextFrame2
            .VerticalAnchor = 3
            .TextRange.Text = beschriftung
            .TextRange.ParagraphFormat.Alignment = 2
            .TextRange.Font.Size = 10
            .TextRange.Font.Bold = msoTrue
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        End With
    End With
    ThisWorkbook.Saved = gespeichert
Ende:
End Sub

'------------------------------------------------------------------------------
' Ergebniszeilen (auch für modProdukt.EinrichtungProdukt)
'------------------------------------------------------------------------------
Public Sub EinrichtungZeile(ByVal bereich As String, ByVal pruefung As String, ByVal ergebnis As String, _
                            ByVal wert As String, ByVal abhilfe As String)
    Zeile bereich, pruefung, ergebnis, wert, abhilfe
End Sub

' Datei aus einer Einstellung prüfen (für modProdukt). pflicht: leer ist ein Fehler
Public Sub EinrichtungDatei(ByVal bereich As String, ByVal schluessel As String, ByVal pflicht As Boolean, ByVal zweck As String)
    Dim pfad As String
    pfad = PfadEinstellung(schluessel)
    If Len(pfad) = 0 Then
        If pflicht Then
            Zeile bereich, schluessel, E_FEHLER, "(leer)", "Im Blatt 'Einstellungen' die Zeile '" & schluessel & "' ausfüllen (" & zweck & ")."
        Else
            Zeile bereich, schluessel, E_HINWEIS, "(leer)", "Nicht gesetzt: " & zweck & " wird nicht verwendet."
        End If
    ElseIf Not PfadGueltig(pfad) Then
        Zeile bereich, schluessel, IIf(pflicht, E_FEHLER, E_WARNUNG), pfad, "Kein gültiger Pfad. Vollständig angeben, z. B. C:\Ordner\Datei oder \\SERVER\Freigabe\Datei."
    ElseIf Not LaufwerkErreichbar(pfad) Then
        Zeile bereich, schluessel, IIf(pflicht, E_FEHLER, E_WARNUNG), pfad, "Laufwerk bzw. Netzwerkfreigabe nicht erreichbar (Netzlaufwerk verbunden?)."
    ElseIf Not DateiVorhanden(pfad) Then
        Zeile bereich, schluessel, IIf(pflicht, E_FEHLER, E_WARNUNG), pfad, "Datei nicht gefunden. Pfad im Blatt 'Einstellungen' prüfen."
    ElseIf InternetMarkierung(pfad) Then
        Zeile bereich, schluessel, E_WARNUNG, pfad, MOTW_ABHILFE
    Else
        Zeile bereich, schluessel, E_OK, pfad, ""
    End If
End Sub

Private Sub Zeile(ByVal bereich As String, ByVal pruefung As String, ByVal ergebnis As String, _
                  ByVal wert As String, ByVal abhilfe As String)
    mZeile = mZeile + 1
    With mWs
        .Cells(mZeile, 1).Value = bereich
        .Cells(mZeile, 2).Value = pruefung
        .Cells(mZeile, 3).Value = ergebnis
        .Cells(mZeile, 4).NumberFormat = "@"
        .Cells(mZeile, 4).Value = wert
        .Cells(mZeile, 5).Value = abhilfe
        Select Case ergebnis
            Case E_OK: .Cells(mZeile, 3).Interior.Color = RGB(198, 239, 206)
            Case E_HINWEIS: .Cells(mZeile, 3).Interior.Color = RGB(221, 235, 247)
            Case E_WARNUNG: .Cells(mZeile, 3).Interior.Color = RGB(255, 235, 156): mWarnungen = mWarnungen + 1
            Case E_FEHLER: .Cells(mZeile, 3).Interior.Color = RGB(255, 199, 206): mFehler = mFehler + 1
        End Select
    End With
End Sub

Private Sub BlattVorbereiten()
    On Error Resume Next
    Set mWs = ThisWorkbook.Worksheets(BLATT_EINRICHTUNG)
    On Error GoTo 0
    If mWs Is Nothing Then
        Set mWs = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        mWs.Name = BLATT_EINRICHTUNG
    End If
    mWs.Cells.Clear
    mWs.Range("A1").Value = TOOL_NAME & " " & TOOL_VERSION & ": Prüfung der Einrichtung vom " & Format$(Now, "dd.mm.yyyy hh:nn") & _
                            " auf " & Environ$("COMPUTERNAME") & " (" & Environ$("USERNAME") & ")"
    mWs.Range("A1").Font.Bold = True
    mWs.Range("A3:E3").Value = Array("Bereich", "Prüfung", "Ergebnis", "Wert", "Abhilfe")
    mWs.Range("A3:E3").Font.Bold = True
    mWs.Range("A3:E3").Interior.Color = RGB(122, 74, 18)
    mWs.Range("A3:E3").Font.Color = RGB(255, 255, 255)
    mZeile = 3
End Sub

Private Sub BlattAbschliessen()
    With mWs
        .Range("A2").Value = mFehler & " Fehler, " & mWarnungen & " Warnung(en)"
        .Range("A2").Font.Bold = True
        .Range("A2").Font.Color = IIf(mFehler > 0, RGB(192, 0, 0), IIf(mWarnungen > 0, RGB(156, 101, 0), RGB(0, 97, 0)))
        .Columns(1).ColumnWidth = 16
        .Columns(2).ColumnWidth = 30
        .Columns(3).ColumnWidth = 10
        .Columns(4).ColumnWidth = 55
        .Columns(5).ColumnWidth = 80
        .Range(.Cells(4, 1), .Cells(mZeile, 5)).WrapText = True
        .Range(.Cells(4, 1), .Cells(mZeile, 5)).VerticalAlignment = xlTop
    End With
End Sub

'------------------------------------------------------------------------------
' Prüfungen
'------------------------------------------------------------------------------
Private Sub PruefeProgramm()
    Dim bit As String
    #If Win64 Then
        bit = "64-Bit"
    #Else
        bit = "32-Bit"
    #End If
    Zeile "Programm", "Version", E_HINWEIS, TOOL_NAME & " " & TOOL_VERSION, ""
    Zeile "Programm", "Excel", E_HINWEIS, "Excel " & Application.Version & " (Build " & Application.Build & "), " & bit, ""
    Zeile "Programm", "Speicherort der Mappe", E_HINWEIS, ThisWorkbook.FullName & IIf(ThisWorkbook.ReadOnly, " (schreibgeschützt)", ""), ""
    If InternetMarkierung(ThisWorkbook.FullName) Then
        Zeile "Programm", "Internet-Markierung der Mappe", E_WARNUNG, ThisWorkbook.FullName, MOTW_ABHILFE
    End If
    If Application.International(xlDecimalSeparator) <> "," Then
        Zeile "Programm", "Dezimaltrennzeichen", E_HINWEIS, Application.International(xlDecimalSeparator), _
              "Nicht deutsch eingestellt. Beträge bitte nach dem ersten Einlesen besonders prüfen."
    End If
End Sub

' Verweise im VBA-Projekt: "NICHT VORHANDEN" führt sonst zu Kompilierfehlern an
' unerwarteter Stelle. Braucht "Zugriff auf das VBA-Projektobjektmodell vertrauen".
Private Sub PruefeVerweise()
    Dim refs As Object, r As Object, n As Long, kaputt As String, nKaputt As Long
    On Error Resume Next
    Set refs = ThisWorkbook.VBProject.References
    If refs Is Nothing Or Err.Number <> 0 Then
        Err.Clear
        Zeile "VBA-Verweise", "Verweise", E_HINWEIS, "nicht prüfbar", _
              "Zur Prüfung: Trust Center > Makroeinstellungen > 'Zugriff auf das VBA-Projektobjektmodell vertrauen'. " & _
              "Sonst im VBA-Editor Extras > Verweise auf 'NICHT VORHANDEN' prüfen."
        Exit Sub
    End If
    For Each r In refs
        n = n + 1
        If r.IsBroken Then
            nKaputt = nKaputt + 1
            kaputt = r.Description
            If Len(kaputt) = 0 Then kaputt = r.Name
            If Len(kaputt) = 0 Then kaputt = r.GUID
            Zeile "VBA-Verweise", "Verweis", E_FEHLER, kaputt & " (" & r.FullPath & ")", _
                  "Verweis fehlt auf diesem Rechner. VBA-Editor > Extras > Verweise: den als NICHT VORHANDEN markierten " & _
                  "Eintrag abwählen und den passenden neu setzen (z. B. Smart Tools oder Microsoft Windows Common Controls 6.0 (SP6))."
        End If
    Next r
    On Error GoTo 0
    If nKaputt = 0 Then Zeile "VBA-Verweise", "Verweise", E_OK, n & " Verweise, keiner fehlt", ""
End Sub

Private Sub PruefeOrdner()
    OrdnerPruefen "Ausgabeordner", True, True, "Hier werden die E-Rechnungen abgelegt."
    OrdnerPruefen "Eingangsordner", False, False, "Startordner der Dateiauswahl."
End Sub

' Ordner aus einer Einstellung: gültig, erreichbar, vorhanden, ggf. beschreibbar
Private Sub OrdnerPruefen(ByVal schluessel As String, ByVal pflicht As Boolean, ByVal schreiben As Boolean, ByVal zweck As String)
    Dim ordner As String, fehlerStufe As String
    ordner = PfadEinstellung(schluessel)
    fehlerStufe = IIf(pflicht, E_FEHLER, E_WARNUNG)
    If Len(ordner) = 0 Then
        If pflicht Then
            Zeile "Ordner", schluessel, E_FEHLER, "(leer)", "Im Blatt 'Einstellungen' einen Ordner eintragen. " & zweck
        Else
            Zeile "Ordner", schluessel, E_HINWEIS, "(leer)", zweck & " Nicht gesetzt."
        End If
        Exit Sub
    End If
    If Not PfadGueltig(ordner) Then
        Zeile "Ordner", schluessel, fehlerStufe, ordner, "Kein gültiger Pfad. Vollständig angeben, z. B. D:\Rechnungen\E-Rechnungen oder \\SERVER\Freigabe\E-Rechnungen."
    ElseIf Not LaufwerkErreichbar(ordner) Then
        Zeile "Ordner", schluessel, fehlerStufe, ordner, "Laufwerk bzw. Netzwerkfreigabe nicht erreichbar. Netzlaufwerk im Explorer verbinden oder Pfad ändern."
    ElseIf Not OrdnerVorhanden(ordner) Then
        Zeile "Ordner", schluessel, IIf(schreiben, E_WARNUNG, fehlerStufe), ordner, _
              IIf(schreiben, "Ordner fehlt. Er wird beim ersten Erzeugen nach Rückfrage angelegt, oder jetzt im Explorer anlegen.", "Ordner fehlt. Im Explorer anlegen oder Pfad ändern.")
    ElseIf schreiben And Not Beschreibbar(ordner) Then
        Zeile "Ordner", schluessel, fehlerStufe, ordner, "Ordner nicht beschreibbar (Schreibrechte oder Schreibschutz prüfen)."
    Else
        Zeile "Ordner", schluessel, E_OK, ordner, ""
    End If
End Sub

' Schreibprobe ohne Rückfrage, Probedatei wird sofort gelöscht
Private Function Beschreibbar(ByVal ordner As String) As Boolean
    Dim probe As String, f As Integer
    probe = ordner & IIf(Right$(ordner, 1) = "\", "", "\") & "~" & TOOL_NAME & "_Probe_" & Format$(Now, "hhnnss") & ".tmp"
    On Error GoTo Ende
    f = FreeFile
    Open probe For Output As #f
    Close #f
    Kill probe
    Beschreibbar = True
Ende:
End Function

Private Sub PruefeBackend()
    Dim pfad As String, eng As Object, db As Object, ver As String, txt As String, rs As Object
    pfad = BackendPfad()
    If Len(pfad) = 0 Then
        Zeile "Backend", "Backend-Pfad", E_HINWEIS, "(leer)", "Einzelplatz: Stammdaten nur in dieser Mappe."
        Exit Sub
    End If
    If Not PfadGueltig(pfad) Then
        Zeile "Backend", "Backend-Pfad", E_FEHLER, pfad, "Kein gültiger Pfad (Starter-Mappe bzw. Blatt Arbeitsplatz prüfen)."
        Exit Sub
    End If
    If Not LaufwerkErreichbar(pfad) Then
        Zeile "Backend", "Backend-Pfad", E_FEHLER, pfad, "Laufwerk bzw. Netzwerkfreigabe nicht erreichbar (Netzlaufwerk verbunden?)."
        Exit Sub
    End If
    If Not OrdnerVorhanden(OrdnerVonPfad(pfad)) Then
        Zeile "Backend", "Backend-Ordner", E_FEHLER, OrdnerVonPfad(pfad), "Ordner fehlt. Anlegen oder Backend-Pfad korrigieren."
        Exit Sub
    End If
    If Not Beschreibbar(OrdnerVonPfad(pfad)) Then
        Zeile "Backend", "Schreibrechte Backend-Ordner", E_FEHLER, OrdnerVonPfad(pfad), _
              "Access braucht im Ordner des Backends Schreibrechte (Sperrdatei .laccdb), auch nur zum Lesen."
    Else
        Zeile "Backend", "Schreibrechte Backend-Ordner", E_OK, OrdnerVonPfad(pfad), ""
    End If
    On Error Resume Next
    Set eng = CreateObject("DAO.DBEngine.120")
    On Error GoTo 0
    If eng Is Nothing Then
        Zeile "Backend", "Access-Datenbank-Engine", E_FEHLER, "nicht installiert", _
              "Microsoft Access Database Engine (ACE) in der Bitness von Excel installieren, oder Backend-Pfad leeren (Einzelplatz)."
        Exit Sub
    End If
    Zeile "Backend", "Access-Datenbank-Engine", E_OK, "DAO.DBEngine.120", ""
    If Not DateiVorhanden(pfad) Then
        Zeile "Backend", "Backend-Datei", E_WARNUNG, pfad, "Fehlt noch. Wird beim nächsten Start angelegt und mit den Stammdaten dieser Mappe gefüllt."
        Exit Sub
    End If
    On Error Resume Next
    Set db = eng.OpenDatabase(pfad, False, True)
    If Err.Number <> 0 Then
        txt = FehlerMitHinweis(Err.Number, Err.Description)
        Err.Clear
        Zeile "Backend", "Backend öffnen", E_FEHLER, pfad, txt
        Exit Sub
    End If
    Set rs = db.OpenRecordset("SELECT [Wert] FROM Systeminfo WHERE [Schluessel] = 'SchemaVersion'")
    If Not rs Is Nothing Then
        If Not rs.EOF Then ver = CStr(rs.Fields(0).Value)
        rs.Close
    End If
    db.Close
    Err.Clear
    On Error GoTo 0
    Zeile "Backend", "Backend öffnen", E_OK, pfad & IIf(Len(ver) > 0, " (Schema " & ver & ")", ""), ""
    If Len(PfadBereinigt(EinstellungOderLeer("Backup-Ordner"))) > 0 Then
        OrdnerPruefen "Backup-Ordner", False, True, "Tägliche Sicherung des Backends."
    Else
        Zeile "Ordner", "Backup-Ordner", E_HINWEIS, "(leer)", "Keine Tagessicherung des Backends eingestellt."
    End If
End Sub

Private Sub PruefeAdapter()
    Dim adapter As String, txt As String
    adapter = UCase$(Trim$(EinstellungOderLeer("E-Rechnung-Adapter")))
    Select Case adapter
        Case "STUB"
            Zeile "E-Rechnung", "E-Rechnung-Adapter", E_WARNUNG, "STUB", "Testmodus: es entstehen KEINE gültigen E-Rechnungen. Für den Betrieb SMARTTOOLS eintragen."
        Case "SMARTTOOLS"
            Zeile "E-Rechnung", "E-Rechnung-Adapter", E_OK, "SMARTTOOLS", ""
            On Error Resume Next
            txt = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!SmartToolsEinrichtung")
            If Err.Number <> 0 Then
                txt = "Smart Tools nicht ansprechbar: " & Err.Description & " (Verweis auf die Smart-Tools-Bibliothek gesetzt?)"
                Err.Clear
            End If
            On Error GoTo 0
            If Len(txt) = 0 Then
                Zeile "E-Rechnung", "Smart-Tools-Lizenz", E_OK, "gültig", ""
            Else
                Zeile "E-Rechnung", "Smart-Tools-Lizenz", E_FEHLER, txt, "Lizenzdatei in %APPDATA%\SmartTools\Excel E-Rechnung VBA ablegen bzw. Lizenz prüfen (gilt je Windows-Benutzer)."
            End If
        Case ""
            Zeile "E-Rechnung", "E-Rechnung-Adapter", E_FEHLER, "(leer)", "Im Blatt 'Einstellungen' SMARTTOOLS eintragen."
        Case Else
            Zeile "E-Rechnung", "E-Rechnung-Adapter", E_FEHLER, adapter, "Unbekannt. Erlaubt: SMARTTOOLS (Betrieb) oder STUB (Test)."
    End Select
End Sub

' Klassisches Outlook (COM) für "E-Mail erstellen". Nur Registry, Outlook wird nicht gestartet.
Private Sub PruefeOutlook()
    Dim sh As Object, clsid As String
    On Error Resume Next
    Set sh = CreateObject("WScript.Shell")
    clsid = sh.RegRead("HKCR\Outlook.Application\CLSID\")
    On Error GoTo 0
    If Len(clsid) > 0 Then
        Zeile "E-Mail", "Outlook (klassisch)", E_OK, "registriert", ""
    Else
        Zeile "E-Mail", "Outlook (klassisch)", E_WARNUNG, "nicht gefunden", _
              "'E-Mail erstellen' braucht das klassische Outlook. Das neue Outlook (Windows-App) unterstützt keine Automatisierung."
    End If
End Sub

Private Sub PruefeAblage()
    Dim ok As Boolean
    Select Case UCase$(Trim$(EinstellungOderLeer(ABLAGE_EINSTELLUNG)))
        Case "NEIN", "N", "AUS", "0", "FALSCH"
            Zeile "Ablagefenster", ABLAGE_EINSTELLUNG, E_HINWEIS, "Nein", "Abgeschaltet, nur die Schaltfläche zum Einlesen."
            Exit Sub
    End Select
    On Error Resume Next
    ok = AblageRegistriert()
    On Error GoTo 0
    If ok Then
        Zeile "Ablagefenster", "MSCOMCTL.OCX (ListView)", E_OK, "registriert", ""
    Else
        Zeile "Ablagefenster", "MSCOMCTL.OCX (ListView)", E_HINWEIS, "nicht registriert", _
              "Ablagefenster nicht verfügbar, Einlesen über die Schaltfläche geht weiter. Einzelheiten: Makro " & TOOL_NAME & "_AblageDiagnose."
    End If
End Sub

Private Sub PruefeLogos()
    Dim s As Variant
    For Each s In Array("Anwendungslogo", "Firmenlogo")
        If Len(PfadEinstellung(CStr(s))) > 0 Then EinrichtungDatei "Logos", CStr(s), False, "Logo im Info-Fenster"
    Next s
End Sub

Private Sub PruefeStammdaten()
    Dim s As Variant, z As Long, iban As String, fehlt As String
    For Each s In Array("Name", "Straße", "PLZ", "Ort")
        If Len(Trim$(StammOderLeer(CStr(s)))) = 0 Then fehlt = fehlt & ", " & s
    Next s
    If Len(fehlt) > 0 Then
        Zeile "Stammdaten", "Brauerei: Anschrift", E_FEHLER, "fehlt: " & Mid$(fehlt, 3), "Im Blatt 'Brauerei' ergänzen."
    Else
        Zeile "Stammdaten", "Brauerei: Anschrift", E_OK, StammOderLeer("Name"), ""
    End If
    If Len(Trim$(StammOderLeer("USt-IdNr"))) = 0 And Len(Trim$(StammOderLeer("Steuernummer"))) = 0 Then
        Zeile "Stammdaten", "Brauerei: USt-IdNr./Steuernummer", E_FEHLER, "(leer)", "Pflichtangabe der E-Rechnung. Im Blatt 'Brauerei' eintragen."
    Else
        Zeile "Stammdaten", "Brauerei: USt-IdNr./Steuernummer", E_OK, Trim$(StammOderLeer("USt-IdNr") & " " & StammOderLeer("Steuernummer")), ""
    End If
    On Error Resume Next
    z = StandardZeile("Bankkonten", 5)
    If z > 0 Then iban = Trim$(CStr(ThisWorkbook.Worksheets("Bankkonten").Cells(z, 3).Value))
    On Error GoTo 0
    If z = 0 Then
        Zeile "Stammdaten", "Standard-Bankkonto", E_WARNUNG, "keins", "Im Blatt 'Bankkonten' ein Konto mit x als Standard markieren."
    ElseIf Len(iban) = 0 Then
        Zeile "Stammdaten", "Standard-Bankkonto", E_FEHLER, "ohne IBAN", "Im Blatt 'Bankkonten' die IBAN des Standardkontos eintragen."
    Else
        Zeile "Stammdaten", "Standard-Bankkonto", E_OK, iban, ""
    End If
    z = 0
    On Error Resume Next
    z = StandardZeile("Zahlungskonditionen", 4)
    On Error GoTo 0
    If z = 0 Then
        Zeile "Stammdaten", "Standard-Zahlungskondition", E_WARNUNG, "keine", "Im Blatt 'Zahlungskonditionen' eine Kondition mit x als Standard markieren."
    Else
        Zeile "Stammdaten", "Standard-Zahlungskondition", E_OK, CStr(ThisWorkbook.Worksheets("Zahlungskonditionen").Cells(z, 1).Value), ""
    End If
    If Len(Trim$(EinstellungOderLeer("Sammelkundennummern"))) = 0 Then
        Zeile "Stammdaten", "Sammelkundennummern", E_HINWEIS, "(leer)", _
              "Gibt es Kundennummern für viele Kunden (Barverkauf, Festlichkeiten), hier eintragen (Blatt 'Einstellungen')."
    Else
        Zeile "Stammdaten", "Sammelkundennummern", E_OK, EinstellungOderLeer("Sammelkundennummern"), ""
    End If
    If Len(Trim$(StammOderLeer("Gläubiger-ID"))) = 0 Then
        Zeile "Stammdaten", "Gläubiger-ID (SEPA)", E_HINWEIS, "(leer)", "Nur für Lastschrift-Rechnungen nötig (Blatt 'Brauerei', Zeile 'Gläubiger-ID')."
    End If
End Sub
