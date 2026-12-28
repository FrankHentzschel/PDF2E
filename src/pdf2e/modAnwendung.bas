Attribute VB_Name = "modAnwendung"
'==============================================================================
' Gemeinsamer Rahmen für PDF2E und XL2E: Start (Splash), Info, Prüfen,
' Einrichtung der Schaltflächen. Name, Version und Quelle stehen je Produkt im
' Modul modProdukt (src/pdf2e bzw. src/xl2e).
'
' Versionierung nach Semantic Versioning (HAUPT.NEBEN.KORREKTUR):
'   Fehlerbehebung          -> dritte Stelle +1          (1.0.0 -> 1.0.1)
'   neue Funktion           -> zweite Stelle +1, dritte 0 (1.0.1 -> 1.1.0)
'   inkompatible Änderung   -> erste Stelle +1, Rest 0   (1.4.2 -> 2.0.0)
' Jede Änderung zusätzlich im Blatt "Versionshistorie" eintragen.
'==============================================================================
Option Explicit

Private Const SPLASH_SEKUNDEN As Long = 3
Private Const NAME_CODESTAND As String = "_CodeStand"     ' verborgener Name, siehe SpeicherfrageVermeiden
Private mMappeErgaenzt As Boolean                       ' beim Start Schaltfläche ergänzt: Speicherfrage behalten
Private mCodeStandGemerkt As Boolean                    ' False nach Projekt-Reset (z. B. Modul importiert)
Private mStartSeit As Date                              ' ab 1.64.13: Start läuft, Fenster erst nach ProduktNachStart (0 = fertig)
' Hersteller: fest im Programm (gehört zum Produkt, nicht zu den Kundendaten)
Public Const HERSTELLER_ENTWICKLER As String = "Frank Hentzschel"
Public Const HERSTELLER_FIRMA As String = "office & database development"
Public Const HERSTELLER_KONTAKT As String = "Frank.Hentzschel@gmx.de"
Public Const VERSION_ZELLE As String = "Z1"     ' Blatt Start, von der Starter-Mappe gelesen (R1C26)

' Aufruf aus ThisWorkbook.Workbook_Open
Public Sub AnwendungStart()
    SpaltenStartBeginn              ' bis zum Wiederherstellen keine Spaltenbreiten merken (modSpalten)
    DatenStart                      ' Backend prüfen, anlegen, migrieren, sichern (modDaten, meldet selbst)
    On Error Resume Next            ' Ein fehlender Splash darf den Start nie verhindern
    StartblattAktualisieren
    VersionshistorieAktualisieren
    EinrichtungSchaltflaeche        ' ältere Mappen: Schaltfläche "Einrichtung prüfen" ergänzen
    AnzeigenSchaltflaecheErgaenzen  ' ältere Mappen: "E-Rechnung anzeigen" vor "E-Mail erstellen"
    mStartSeit = Now                ' Ablage-/Stapelfenster warten, bis ProduktNachStart durch ist
    ThisWorkbook.Worksheets("Start").Activate   ' immer auf "Start" beginnen, nicht auf dem zuletzt gespeicherten Blatt
    frmInfo.Anzeigen True
    Application.OnTime Now + TimeSerial(0, 0, SPLASH_SEKUNDEN), "SplashSchliessen"
    Application.OnTime Now + TimeSerial(0, 0, SPLASH_SEKUNDEN + 1), "ProduktNachStart"
End Sub

' Nach dem Splash: Erweiterungen, die nur ein Produkt hat (PDF2E: Ablagefeld,
' modAblage). Getrennt vom Start, weil das Anlegen eines ActiveX-Felds den
' Zustand des VBA-Projekts zurücksetzt.
Public Sub ProduktNachStart()
    On Error GoTo Fehler
    FensterLog "Start: EinrichtungBeimStart ..."
    EinrichtungBeimStart            ' still, Meldung nur bei Fehlern (modEinrichtung)
    FensterLog "Start: EinrichtungBeimStart fertig"
    SpaltenbreitenWiederherstellen  ' gemerkte Spaltenbreiten (modSpalten), nach der Einrichtungsprüfung, die ihr Blatt neu aufbaut
    mStartSeit = 0                  ' ab hier dürfen Ablage- und Stapelfenster entstehen
    FensterLog "Start: AblageStart ..."
    ProduktAufruf "AblageStart"
    FensterLog "Start: AblageStart fertig"
    FensterLog "Start: ProduktStart ..."
    ProduktAufruf "ProduktStart"    ' TXT2E: Schaltfläche "Stapel anzeigen", offenen Stapel zeigen
    FensterLog "Start: ProduktStart fertig"
    FensterLog "Start: StapelAuffrischen ..."
    ProduktAufruf "StapelAuffrischen"   ' falls schon auf "Rechnung" gewechselt (ab 1.64.13)
    FensterLog "Start: StapelAuffrischen fertig"
    FensterLog "Start: SchaltflaechenZustand ..."
    SchaltflaechenZustand           ' Schaltflächen ohne sinnvolle Funktion grau
    FensterLog "Start: SchaltflaechenZustand fertig"
    FensterLog "Start: CodeStandMerken ..."
    CodeStandMerken                 ' für SpeicherfrageVermeiden
    FensterLog "Start: CodeStandMerken fertig"
    Exit Sub
Fehler:
    mStartSeit = 0
    SpaltenbreitenWiederherstellen  ' sonst merkt modSpalten bis Excel-Ende nichts
    EreignisFehler "Programmstart", False
End Sub

' Ab PDF2E 1.64.13 / XL2E 1.56.12 / TXT2E 1.36.13 (Frank 28.12.2026): Solange der Start
' läuft (Splash bis Ende ProduktNachStart, höchstens 30 s), entstehen Ablage- und
' Stapelfenster nicht schon beim Blattwechsel. Das Anlegen der ListView (ActiveX) setzt
' das VBA-Projekt zurück; danach lief die Einrichtungsprüfung, und Excel meldete
' 'Nicht genügend Speicher' (Statusleiste stand auf 'Einrichtung wird geprüft').
' Nach einem Projekt-Reset ist mStartSeit 0, die Fenster sind dann sofort erlaubt.
Public Function StartLaeuft() As Boolean
    If mStartSeit = 0 Then Exit Function
    If Now - mStartSeit > TimeSerial(0, 0, 30) Then mStartSeit = 0: Exit Function
    StartLaeuft = True
End Function

'------------------------------------------------------------------------------
' Schaltflächen nach Zustand der Rechnung sperren (ab PDF2E 1.54.0 / XL2E 1.46.0 /
' TXT2E 1.26.0, Frank 14.12.2026): Was für die Rechnung im Blatt Rechnung nicht
' sinnvoll ist, wird grau und tut nichts, statt eine Meldung zu bringen. Gilt
' für die Formen auf Start und Rechnung und für das Stapelfenster (modStapel).
' Grundlage ist der Status der letzten Prüfung (f_Status): Nach dem Beheben
' eines Fehlers wird "E-Rechnung erzeugen" mit "Prüfen" wieder aktiv.
'   Prüfen               eine Rechnung ist eingelesen
'   E-Rechnung erzeugen  eingelesen, keine Fehler, kein interner Beleg, keine
'                        Barrechnung ohne Käufer (Warnungen und EDI: weiter möglich)
'   E-Rechnung anzeigen  zur Rechnung gibt es eine E-Rechnung (auch früher erzeugt)
'   E-Mail erstellen     E-Rechnung vorhanden (nicht bei EDI, nicht bei internen
'                        Belegen) oder Barrechnung ohne Käufer (Original-PDF)
'------------------------------------------------------------------------------

' eDa: zur eingelesenen Rechnung gibt es eine E-Rechnung. grund: kurzer Text,
' warum etwas gesperrt ist ("" = alles frei).
Public Sub SchaltZustand(ByVal eDa As Boolean, ByRef pruefen As Boolean, ByRef erzeugen As Boolean, _
                         ByRef mail As Boolean, ByRef grund As String)
    Dim nr As String, st As String, quelle As String
    pruefen = False: erzeugen = False: mail = False: grund = ""
    On Error Resume Next
    nr = Trim$(CStr(Feld("f_RechNr").Value))
    quelle = Trim$(CStr(Feld("f_Quelldatei").Value))
    st = LCase$(CStr(Feld("f_Status").Value))
    On Error GoTo 0
    ' Eingelesen = Quelldatei gesetzt. Fehlt nur die Rechnungsnummer (z. B. Gutschrift, Nummer
    ' wird von Hand eingetragen), bleibt "Prüfen" frei (ab 1.56.2 / 1.48.2 / 1.28.3)
    If Len(nr) = 0 And Len(quelle) = 0 Then
        grund = "Keine Rechnung eingelesen."
        Exit Sub
    End If
    pruefen = True
    If Len(nr) = 0 Then
        grund = "Rechnungsnummer fehlt: im Blatt Rechnung eintragen, dann 'Prüfen'."
        Exit Sub
    End If
    If InStr(st, "fehler") > 0 Then
        mail = eDa
        grund = "Die Prüfung meldet Fehler (Blatt Protokoll): beheben, dann 'Prüfen'."
    ElseIf InStr(st, "interner beleg") > 0 Then
        grund = "Interner Beleg: keine E-Rechnung und keine E-Mail."
    ElseIf InStr(st, "kleinbetrag") > 0 Then
        mail = True
        grund = "Barrechnung ohne Käufer: keine E-Rechnung nötig, E-Mail mit der Original-PDF möglich."
    ElseIf InStr(st, "edifact") > 0 Then
        erzeugen = True
        grund = "EDIFACT über BSI: keine E-Mail."
    Else
        erzeugen = True
        mail = eDa
        If Not eDa Then grund = "E-Mail erst nach 'E-Rechnung erzeugen'."
    End If
End Sub

' Formen auf Start und Rechnung nachführen. Aufruf nach jeder Aktion
' (modHilfen.AktionBeenden), beim Start und nach dem Einrichten.
Public Sub SchaltflaechenZustand()
    Dim p As Boolean, e As Boolean, m As Boolean, g As String, eDa As Boolean
    Dim nr As String, gespeichert As Boolean, blatt As Variant, ws As Worksheet, pfad As String
    On Error GoTo Ende
    gespeichert = ThisWorkbook.Saved
    nr = Trim$(CStr(Feld("f_RechNr").Value))
    pfad = Trim$(CStr(Feld("f_Ausgabedatei").Value))
    ' Früher erzeugte E-Rechnung (Rechnung neu eingelesen): Pfad aus dem
    ' Verarbeitungsprotokoll ins Feld Ausgabedatei (ab PDF2E 1.54.1 / XL2E 1.46.1 / TXT2E 1.26.1)
    If Len(pfad) = 0 And Len(nr) > 0 Then
        pfad = ERechnungPfad(nr)
        If Len(pfad) > 0 Then Feld("f_Ausgabedatei").Value = pfad
    End If
    ' Nur eine vorhandene Datei zählt (ab PDF2E 1.61.3 / XL2E 1.53.3 / TXT2E 1.33.3)
    eDa = DateiVorhanden(pfad)
    SchaltZustand eDa, p, e, m, g
    For Each blatt In Array("Start", BLATT_RECHNUNG)
        Set ws = ThisWorkbook.Worksheets(CStr(blatt))
        KnopfSetzen ws, "PruefenStarten", p
        KnopfSetzen ws, "ZugferdErzeugen", e
        KnopfSetzen ws, "ERechnungAnzeigen", eDa And Len(nr) > 0
        KnopfSetzen ws, "EMailErstellen", m
    Next blatt
Ende:
    ThisWorkbook.Saved = gespeichert        ' Zustand der Formen ist keine Änderung der Mappe
End Sub

' Form TOOL_NAME_<makro>: aktiv = braun mit Makro, gesperrt = grau ohne Makro.
' Nur bei Abweichung ändern (kein Flackern).
Private Sub KnopfSetzen(ByVal ws As Worksheet, ByVal makro As String, ByVal aktiv As Boolean)
    Dim s As Shape, fuell As Long, schrift As Long
    On Error Resume Next
    Set s = ws.Shapes(TOOL_NAME & "_" & makro)
    If s Is Nothing Then Exit Sub
    If aktiv Then
        fuell = RGB(122, 74, 18): schrift = RGB(255, 255, 255)   ' wie SchaltflaechenAnlegen
    Else
        fuell = RGB(205, 205, 205): schrift = RGB(245, 245, 245)
    End If
    If (Len(s.OnAction) > 0) <> aktiv Then s.OnAction = IIf(aktiv, makro, "")
    If s.Fill.ForeColor.RGB <> fuell Then s.Fill.ForeColor.RGB = fuell
    If s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB <> schrift Then s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = schrift
End Sub

'------------------------------------------------------------------------------
' Schaltfläche "E-Rechnung anzeigen" (ab PDF2E 1.47.0 / XL2E 1.38.0 / TXT2E 1.19.0)
'------------------------------------------------------------------------------
Public Sub ERechnungAnzeigen()
    Dim reNr As String
    On Error Resume Next
    reNr = CStr(Feld("f_RechNr").Value)
    On Error GoTo 0
    ERechnungOeffnen reNr
End Sub

' Pfad der erzeugten E-Rechnung zu einer RE-Nr, nur wenn die Datei vorhanden ist,
' sonst leer. Erst Verarbeitungsprotokoll, dann Feld Ausgabedatei der geladenen
' Rechnung (ab PDF2E 1.61.3 / XL2E 1.53.3 / TXT2E 1.33.3).
Public Function ERechnungPfad(ByVal reNr As String) As String
    Dim pfad As String
    On Error Resume Next
    If Len(reNr) > 0 Then pfad = VerarbeitungAusgabedatei(reNr)
    If Not DateiVorhanden(pfad) Then
        pfad = ""
        If Trim$(CStr(Feld("f_RechNr").Value)) = Trim$(reNr) Then pfad = Trim$(CStr(Feld("f_Ausgabedatei").Value))
        If Not DateiVorhanden(pfad) Then pfad = ""
    End If
    ERechnungPfad = pfad
End Function

' Erzeugte E-Rechnung zu einer RE-Nr mit dem PDF-Programm öffnen. Pfad aus dem
' Verarbeitungsprotokoll (auch früher erzeugte), sonst aus dem Blatt Rechnung.
Public Sub ERechnungOeffnen(ByVal reNr As String)
    Dim pfad As String
    pfad = VerarbeitungAusgabedatei(reNr)
    If Len(pfad) = 0 Or Not DateiVorhanden(pfad) Then
        On Error Resume Next
        If CStr(Feld("f_RechNr").Value) = reNr Or Len(reNr) = 0 Then pfad = CStr(Feld("f_Ausgabedatei").Value)
        On Error GoTo 0
    End If
    If Len(pfad) = 0 Then
        MsgBox IIf(Len(reNr) > 0, "Für Rechnung " & reNr & " wurde noch keine E-Rechnung erzeugt.", _
               "Es ist keine Rechnung eingelesen."), vbInformation, TOOL_NAME
        Exit Sub
    End If
    If Not DateiVorhanden(pfad) Then
        MsgBox "Die E-Rechnung ist nicht mehr vorhanden:" & vbLf & pfad, vbExclamation, TOOL_NAME
        Exit Sub
    End If
    On Error GoTo Fehler
    CreateObject("Shell.Application").ShellExecute pfad, "", "", "open", 1
    Exit Sub
Fehler:
    MsgBox "Die E-Rechnung konnte nicht geöffnet werden:" & vbLf & pfad & vbLf & vbLf & _
           FehlerMitHinweis(Err.Number, Err.Description), vbExclamation, TOOL_NAME
End Sub

' Ältere Mappen: Schaltfläche vor "E-Mail erstellen" einfügen, die darunter
' liegenden Schaltflächen rücken eine Zeile nach unten
Private Sub AnzeigenSchaltflaecheErgaenzen()
    Dim blatt As Variant, ws As Worksheet, mail As Shape, s As Shape, neu As Shape
    Dim gespeichert As Boolean, oben As Double, abstand As Double
    On Error GoTo Ende
    gespeichert = ThisWorkbook.Saved
    For Each blatt In Array("Start", BLATT_RECHNUNG)
        Set ws = ThisWorkbook.Worksheets(CStr(blatt))
        Set mail = Nothing: Set neu = Nothing
        For Each s In ws.Shapes
            If s.Name = TOOL_NAME & "_EMailErstellen" Then Set mail = s
            If s.Name = TOOL_NAME & "_ERechnungAnzeigen" Then Set neu = s
        Next s
        If Not mail Is Nothing And neu Is Nothing Then
            oben = mail.Top
            abstand = mail.Height + 6
            For Each s In ws.Shapes
                If Left$(s.Name, Len(TOOL_NAME) + 1) = TOOL_NAME & "_" Then
                    If s.Top >= oben - 1 And Abs(s.Left - mail.Left) < 5 Then s.Top = s.Top + abstand
                End If
            Next s
            Set neu = mail.Duplicate
            neu.Left = mail.Left
            neu.Top = oben
            neu.Name = TOOL_NAME & "_ERechnungAnzeigen"
            neu.OnAction = "ERechnungAnzeigen"
            neu.TextFrame2.TextRange.Text = "E-Rechnung anzeigen"
            mMappeErgaenzt = True
        End If
    Next blatt
Ende:
    ThisWorkbook.Saved = gespeichert And Not mMappeErgaenzt   ' neue Schaltfläche: Excel fragt beim Schließen
End Sub

'------------------------------------------------------------------------------
' Keine Speicherfrage beim Schließen (ab PDF2E 1.42.0 / XL2E 1.33.0 / TXT2E 1.15.0)
' Mit Backend stehen Stammdaten, Einstellungen, Mailvorlage und Verarbeitung in
' der Datenbank; die Blätter Rechnung, Positionen, Protokoll sind Arbeitsstand,
' das Blatt Arbeitsplatz setzt der Starter bei jedem Start. Speichern ist dann
' unnötig. Die Frage bleibt, wenn
'   - kein Backend eingetragen ist (Einzelplatz: Daten nur in den Blättern),
'   - der VBA-Code seit dem Start geändert wurde (Code-Import der Betreuung;
'     erkannt an einer anderen Programmversion als beim Start, ab PDF2E 1.64.15 /
'     XL2E 1.56.14 / TXT2E 1.36.15; jede Lieferung hat eine neue Version),
'   - <Produkt>_Einrichten lief (Schaltflächen sollen erhalten bleiben).
' Ein offener Stapel wird auf Rückfrage gespeichert, damit er beim nächsten
' Start wieder erscheint.
'------------------------------------------------------------------------------

' Am Ende von ProduktNachStart: Code-Stand als verborgenen Namen merken
Private Sub CodeStandMerken()
    Dim gespeichert As Boolean
    On Error Resume Next
    If mMappeErgaenzt Then Exit Sub         ' ohne Merker bleibt die Speicherfrage
    gespeichert = ThisWorkbook.Saved
    ThisWorkbook.Names.Add Name:=NAME_CODESTAND, RefersTo:="=""" & CodeStand() & """", Visible:=False
    mCodeStandGemerkt = True
    ThisWorkbook.Saved = gespeichert
End Sub

' Nach bewussten Änderungen an der Mappe (Einrichten): Speicherfrage behalten
Public Sub SpeicherfrageBehalten()
    On Error Resume Next
    ThisWorkbook.Names(NAME_CODESTAND).Delete
End Sub

' Aus Workbook_BeforeClose (als Letztes)
Public Sub SpeicherfrageVermeiden()
    Dim gemerkt As String, aktuell As String, offen As Long, grund As String
    SpaltenbreitenMerken                ' Spaltenbreiten in die Registry, auch wenn nicht gespeichert wird (modSpalten)
    On Error GoTo Ende
    If ThisWorkbook.Saved Then Exit Sub
    grund = "kein Backend eingetragen (Einzelplatz)"
    If Not DatenAktiv() Then GoTo Bleibt
    grund = "Mappe beim Start ergänzt oder Einrichten ausgeführt"
    gemerkt = ""
    On Error Resume Next
    gemerkt = ThisWorkbook.Names(NAME_CODESTAND).RefersTo
    On Error GoTo Ende
    If Len(gemerkt) = 0 Then GoTo Bleibt
    aktuell = CodeStand()
    If Len(aktuell) > 0 Then
        ' Zugriff auf das VBA-Projekt: die Prüfsumme entscheidet allein (ein
        ' zurückgesetztes Projekt, z. B. durch ein Steuerelement, ist dann egal)
        grund = "VBA-Code seit dem Start geändert"
        If gemerkt <> "=""" & aktuell & """" Then GoTo Bleibt
    Else
        grund = "VBA-Projekt seit dem Start zurückgesetzt (ohne Zugriff auf das VBA-Projekt nicht unterscheidbar von einem Code-Import)"
        If Not mCodeStandGemerkt Then GoTo Bleibt
    End If
    offen = StapelOffen()
    If offen > 0 Then
        If MsgBox("Im Stapel sind noch " & offen & " Rechnung(en) ohne E-Rechnung." & vbLf & vbLf & _
                  "Stapel für den nächsten Start behalten (Mappe speichern)?", _
                  vbYesNo + vbQuestion, TOOL_NAME) = vbYes Then
            ThisWorkbook.Save
            Exit Sub                                            ' Speichern fehlgeschlagen: Excel fragt selbst
        End If
    End If
    ThisWorkbook.Saved = True
    Exit Sub
Bleibt:
    ' Grund sichtbar, ohne die Mappe zu ändern (Statusleiste hinter der Excel-Frage)
    Application.StatusBar = TOOL_NAME & ": Speicherfrage bleibt, weil " & grund & "."
Ende:
End Sub

' Prüfsumme über den VBA-Code aller Module; "" ohne Zugriff auf das VBA-Projekt
' Code-Stand = Programmversion (ab PDF2E 1.64.15 / XL2E 1.56.14 / TXT2E 1.36.15).
' Vorher eine Prüfsumme über den Quelltext aller Module (VBProject.VBComponents,
' CodeModule.Lines). Das löste bei Frank (Excel 32 Bit, 28.12.2026) bei jedem Start
' die Meldung 'Nicht genügend Speicher' aus; ohne 'Zugriff auf das
' VBA-Projektobjektmodell vertrauen' kam sie nicht. Ein Code-Import mit neuer
' Version ändert TOOL_VERSION, die Speicherfrage bleibt dann. Ein zurückgesetztes
' Projekt (Steuerelement, Programmabbruch) mit gleicher Version zählt nicht.
Private Function CodeStand() As String
    CodeStand = TOOL_NAME & " " & TOOL_VERSION
End Function

' Doppelklick (Workbook_SheetBeforeDoubleClick): Steht die Zelle im Feld
' f_Quelldatei oder f_Ausgabedatei des Blatts Rechnung, wird die Datei mit dem
' zugehörigen Programm geöffnet (z. B. PDF-Anzeige). True = Doppelklick erledigt,
' Excel soll die Zelle nicht bearbeiten.
Public Function DateifeldOeffnen(ByVal Sh As Object, ByVal Target As Range) As Boolean
    Dim feldName As Variant, r As Range, pfad As String
    On Error GoTo Ende
    If Sh.Name <> BLATT_RECHNUNG Then Exit Function
    For Each feldName In Array("f_Quelldatei", "f_Ausgabedatei")
        Set r = Nothing
        On Error Resume Next
        Set r = Feld(CStr(feldName))
        On Error GoTo Ende
        If Not r Is Nothing Then
            If Not Intersect(r, Target) Is Nothing Then
                DateifeldOeffnen = True
                pfad = PfadBereinigt(CStr(r.Cells(1, 1).Value))
                If Len(pfad) = 0 Then Exit Function
                If Not DateiVorhanden(pfad) Then
                    MsgBox "Datei nicht gefunden:" & vbLf & pfad & vbLf & vbLf & _
                           "Wurde sie verschoben, umbenannt oder gelöscht, oder ist das Laufwerk nicht erreichbar?", vbExclamation, TOOL_NAME
                Else
                    CreateObject("Shell.Application").ShellExecute pfad, "", "", "open", 1
                End If
                Exit Function
            End If
        End If
    Next feldName
Ende:
End Function

' Makro des Produkts ausführen, falls es dort existiert (XL2E hat kein modAblage).
' Fehler werden bewusst ignoriert: Erweiterungen dürfen den Ablauf nie stören.
Public Sub ProduktAufruf(ByVal makro As String)
    On Error Resume Next
    Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & makro
End Sub

Public Sub SplashSchliessen()
    Dim f As Object
    On Error Resume Next
    For Each f In VBA.UserForms
        If f.Name = "frmInfo" Then
            If f.AlsSplash Then Unload f
        End If
    Next f
End Sub

' Makro für die Schaltfläche "Info"
Public Sub InfoAnzeigen()
    On Error GoTo Fehler
    SplashSchliessen
    frmInfo.Anzeigen False
    Exit Sub
Fehler:
    EreignisFehler "Info"
End Sub

' Makro für die Schaltfläche "Prüfen"
Public Sub PruefenStarten()
    If Not AktionBeginnen("Prüfen") Then Exit Sub
    On Error GoTo Fehler
    PruefenStartenAblauf
    ExcelZuruecksetzen
    AktionBeenden
    Exit Sub
Fehler:
    AktionFehler "Prüfen"
End Sub

Private Sub PruefenStartenAblauf()
    Dim ok As Boolean
    ok = RechnungPruefen()
    ProduktAufruf "StapelGeprueft"          ' TXT2E: Stapelfenster nachführen (sonst ohne Wirkung)
    If ok Then
        If OhneERechnung() Then
            MsgBox "Prüfung ohne Fehler. Interner Beleg (Einstellung 'Kundennummern ohne E-Rechnung'): keine E-Rechnung und keine E-Mail nötig.", _
                   vbInformation, TOOL_NAME
        ElseIf BelegOhneBetrag() Then
            MsgBox "Prüfung ohne Fehler. Beleg ohne berechnete Positionen mit Rechnungsbetrag 0,00 " & _
                   "(z. B. nur Rücknahme von Leihgeräten): keine E-Rechnung nötig.", vbInformation, TOOL_NAME
        ElseIf KleinbetragOhneKaeufer() Then
            MsgBox "Prüfung ohne Fehler, aber bei dieser Barrechnung fehlen die Angaben zum Käufer. Wenn diese ergänzt werden " & _
                   "(Name, Straße, PLZ, Ort im Blatt Rechnung), kann eine E-Rechnung erzeugt werden." & vbLf & vbLf & _
                   "Nötig ist sie nicht: Kleinbetragsrechnung bis " & KLEINBETRAG_GRENZE & " EUR.", vbInformation, TOOL_NAME
        Else
            If PerEDI() Then
                MsgBox "Prüfung ohne Fehler. Dieser Empfänger bekommt die Rechnung per EDIFACT aus BSI, " & _
                       "eine ZUGFeRD-Datei ist nicht nötig.", vbInformation, TOOL_NAME
            Else
                MsgBox "Prüfung ohne Fehler. Die E-Rechnung kann erzeugt werden.", vbInformation, TOOL_NAME
            End If
        End If
    Else
        MsgBox "Die Prüfung meldet Fehler. Details im Blatt 'Protokoll'.", vbExclamation, TOOL_NAME
        ThisWorkbook.Worksheets(BLATT_PROTOKOLL).Activate
    End If
End Sub

' Lizenznehmer = Name der Brauerei aus den Stammdaten (Backend, beim Start geladen).
' Die Programmmappe selbst enthält keine Kundendaten.
Public Function LizenzText() As String
    LizenzText = StammOderLeer("Name")
    If Len(LizenzText) = 0 Then LizenzText = "(Stammdaten nicht verfügbar)"
End Function

Public Function VersionText() As String
    VersionText = "Version " & TOOL_VERSION & "  |  Stand " & TOOL_STAND
End Function

' Systemangaben für Support-Anfragen
Public Function SystemText() As String
    Dim bit As String
    #If Win64 Then
        bit = "64-Bit"
    #Else
        bit = "32-Bit"
    #End If
    SystemText = "Excel " & Application.Version & " (" & bit & ")  |  Adapter: " & EinstellungOderLeer("E-Rechnung-Adapter") & _
                 "  |  Arbeitsplatz: " & Environ$("COMPUTERNAME")
End Function

' Versionszeile im Blatt "Start" aus TOOL_VERSION nachführen (nur bei Abweichung,
' damit die Mappe nicht bei jedem Öffnen als geändert gilt)
Private Sub StartblattAktualisieren()
    Dim c As Range, soll As String
    soll = TOOL_UNTERTITEL & "  |  Version " & TOOL_VERSION
    Set c = ThisWorkbook.Worksheets("Start").UsedRange.Find(What:="|  Version", LookIn:=xlValues, LookAt:=xlPart)
    If Not c Is Nothing Then
        If CStr(c.Value) <> soll Then c.Value = soll
    End If
    VersionszelleSchreiben
End Sub

' Blatt "Versionshistorie" aus modProdukt.Versionen nachführen. Nur wenn die
' oberste Zeile nicht zur Programmversion passt (z. B. nach einem Update),
' damit die Mappe nicht bei jedem Öffnen als geändert gilt.
Public Sub VersionshistorieAktualisieren()
    Dim ws As Worksheet, v As Variant, z As Long, t() As String, zeit As String
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Versionshistorie")
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    If CStr(ws.Range("A2").Value) = TOOL_VERSION And IsDate(ws.Range("B2").Value) Then Exit Sub
    If LetzteZeile(ws, 1) > 1 Then ws.Range("A2:D" & LetzteZeile(ws, 1)).ClearContents
    z = 2
    For Each v In Versionen()
        t = Split(Left$(Trim$(CStr(v(1))), 10), ".")
        zeit = Trim$(Mid$(Trim$(CStr(v(1))), 11))                                  ' ab 1.64.2 auch Uhrzeit ("27.12.2026 22:40")
        ws.Cells(z, 1).NumberFormat = "@"
        ws.Cells(z, 1).Value = v(0)
        If Len(zeit) > 0 And IsDate(zeit) Then
            ws.Cells(z, 2).NumberFormat = "dd.mm.yyyy hh:mm"
            ws.Cells(z, 2).Value = DateSerial(CInt(t(2)), CInt(t(1)), CInt(t(0))) + TimeValue(zeit)
        Else
            ws.Cells(z, 2).NumberFormat = "dd.mm.yyyy"
            ws.Cells(z, 2).Value = DateSerial(CInt(t(2)), CInt(t(1)), CInt(t(0)))  ' echtes Datum, kein Text
        End If
        ws.Cells(z, 3).Value = v(2)
        ws.Cells(z, 4).Value = v(3)
        z = z + 1
    Next v
End Sub

' Version für die Starter-Mappe in die feste Zelle Start!Z1 (VERSION_ZELLE).
' Die Starter-Mappe liest sie aus der geschlossenen Datei. Aufruf auch aus
' Workbook_BeforeSave, damit Code und Zelle nie auseinanderlaufen.
Public Sub VersionszelleSchreiben()
    With ThisWorkbook.Worksheets("Start").Range(VERSION_ZELLE)
        If CStr(.Value) <> TOOL_VERSION Then
            .NumberFormat = "@"
            .Value = TOOL_VERSION
            .Font.Color = RGB(255, 255, 255)        ' unauffällig
        End If
    End With
End Sub

Public Function EinstellungOderLeer(ByVal schluessel As String) As String
    On Error Resume Next
    EinstellungOderLeer = Einstellung(schluessel)
End Function

'------------------------------------------------------------------------------
' Einmalig ausführen (über PDF2E_Einrichten bzw. XL2E_Einrichten): legt die
' Schaltflächen auf den Blättern "Start" und "Rechnung" an (vorhandene werden ersetzt).
'------------------------------------------------------------------------------
Public Sub Einrichten()
    On Error GoTo Fehler
    SchaltflaechenAnlegen ThisWorkbook.Worksheets("Start"), "B2"
    SchaltflaechenAnlegen ThisWorkbook.Worksheets(BLATT_RECHNUNG), "E2"
    EinrichtungSchaltflaeche
    StartblattAktualisieren
    MailvorlageSicherstellen
    SchaltflaechenZustand
    SpeicherfrageBehalten
    MsgBox "Schaltflächen angelegt.", vbInformation, TOOL_NAME
    Exit Sub
Fehler:
    EreignisFehler "Einrichten"
End Sub

' Schaltflächen als abgerundete Formen statt Formularsteuerelementen: Diese werden
' in neueren Excel-Versionen teils als "Das Bild kann nicht angezeigt werden" dargestellt.
Private Sub SchaltflaechenAnlegen(ByVal ws As Worksheet, ByVal startZelle As String)
    Dim beschriftung As Variant, makro As Variant, i As Long
    Dim l As Double, t As Double, shp As Shape
    beschriftung = Array(QUELLE_SCHALTFLAECHE, "Prüfen", "E-Rechnung erzeugen", "E-Rechnung anzeigen", "E-Mail erstellen", "Info")
    makro = Array("RechnungEinlesen", "PruefenStarten", "ZugferdErzeugen", "ERechnungAnzeigen", "EMailErstellen", "InfoAnzeigen")

    ' Vorhandene Schaltflächen entfernen (auch die Formularsteuerelemente von PDF2E bis 1.0.1)
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, Len(TOOL_NAME) + 1) = TOOL_NAME & "_" Then ws.Shapes(i).Delete
    Next i

    l = ws.Range(startZelle).Left
    t = ws.Range(startZelle).Top
    For i = 0 To UBound(beschriftung)
        Set shp = ws.Shapes.AddShape(5, l, t + i * 32, 160, 26)     ' 5 = msoShapeRoundedRectangle
        With shp
            .Name = TOOL_NAME & "_" & makro(i)
            .OnAction = makro(i)
            .Placement = xlFreeFloating
            .Fill.ForeColor.RGB = RGB(122, 74, 18)                  ' Braun wie die Tabellenköpfe
            .Line.Visible = msoFalse
            With .TextFrame2
                .VerticalAnchor = 3                                 ' msoAnchorMiddle
                .TextRange.Text = beschriftung(i)
                .TextRange.ParagraphFormat.Alignment = 2            ' msoAlignCenter
                .TextRange.Font.Size = 10
                .TextRange.Font.Bold = msoTrue
                .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            End With
        End With
    Next i
End Sub
