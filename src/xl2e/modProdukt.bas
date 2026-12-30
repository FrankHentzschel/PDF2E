Attribute VB_Name = "modProdukt"
'==============================================================================
' XL2E - Produktangaben und Datenquelle (Excel-Rechnungen aus der BSI-Software)
'
' Gegenstück in PDF2E: src/pdf2e/modProdukt.bas. Der gemeinsame Code in src/kern
' ruft nur die hier definierten Konstanten und Prozeduren auf.
'
' Die Excel-Rechnung hat keinen Briefkopf (gedacht für vorgedrucktes Papier).
' Für die E-Rechnung erzeugt XL2E deshalb ein PDF und legt das Briefpapier dazu:
' - mit Einstellung "Briefpapier-Vorlage" (Excel-Vorlage .xltx, ab 1.7.0): neue
'   Mappe aus der Vorlage, Inhalt der Rechnung hinein. Die Vorlage trägt das
'   Briefpapier als Kopfzeilen-Grafik (Seite 1 und Folgeseiten, "Erste Seite
'   anders"), von Hand eingerichtet: Excel übernimmt das Bild der ersten Seite
'   per VBA nicht (Test 27.11.2026), von Hand eingefügt aber schon.
' - sonst: Kopie des Rechnungsblatts, Absender, Logo, Registerangaben und Bank
'   aus den Stammdaten als Text in Kopf- und Fußzeile.
' Die Originaldatei bleibt unverändert.
'==============================================================================
Option Explicit

Public Const TOOL_NAME As String = "XL2E"
Public Const TOOL_VERSION As String = "1.57.2"
Public Const TOOL_STAND As String = "30.12.2026"
Public Const TOOL_UNTERTITEL As String = "Excel-Rechnungen als E-Rechnung (ZUGFeRD)"
Public Const QUELLE_SCHALTFLAECHE As String = "Excel einlesen"
' Ablagefenster (modAblage, gemeinsam mit PDF2E)
Public Const ABLAGE_DATEIART As String = "Excel"
Public Const ABLAGE_ENDUNGEN As String = ".xlsx;.xlsm;.xls"
Public Const ABLAGE_EINSTELLUNG As String = "Excel-Ablagefeld"

Private mPdfBriefpapier As Boolean      ' PDF entsteht ohne Vorlage, Briefpapier per qpdf (ab 1.30.0)

Public Sub XL2E_Start()
    AnwendungStart
End Sub

Public Sub XL2E_Einrichten()
    Einrichten
    StapelSchaltflaeche
End Sub

' Stapelfenster wieder anzeigen (Schaltfläche "Stapel anzeigen", ab 1.32.0)
Public Sub XL2E_Stapel()
    StapelAnzeigen
End Sub

' Nach dem Start (modAnwendung.ProduktNachStart): Schaltfläche "Stapel anzeigen"
' ergänzen (ältere Mappen) und einen offenen Stapel wieder anzeigen
Public Sub ProduktStart()
    On Error Resume Next
    StapelSchaltflaeche
    StapelNachStart
End Sub

' Ablage- und Stapelfenster: gemerkte Position/Größe löschen (Alt+F8)
' Gemerkte Spaltenbreiten löschen (modSpalten), ab dem nächsten Start Standardbreiten
Public Sub XL2E_SpaltenZuruecksetzen()
    SpaltenZuruecksetzen
End Sub

Public Sub XL2E_FensterZuruecksetzen()
    FensterZuruecksetzen                    ' Ablage- und Stapelfenster wieder an die Standardposition (modFenster)
End Sub

' Ablagefenster fehlt? Prüft Einstellung, Registrierung, Verweis (modAblage)
Public Sub XL2E_AblageDiagnose()
    AblageDiagnose
End Sub

' Einrichtung prüfen (modEinrichtung), Ergebnis im Blatt Einrichtung
Public Sub XL2E_DiagnoseExportieren()
    DiagnoseExportieren
End Sub

' Neuerungen seit einer wählbaren Version anzeigen (wie nach einem Update)
Public Sub XL2E_Neuerungen()
    NeuerungenSeitVersion
End Sub

Public Sub XL2E_Selbsttest()
    Selbsttest
End Sub

Public Sub XL2E_EmpfaengerImportieren()
    EmpfaengerImportieren
End Sub

Public Sub XL2E_EinrichtungPruefen()
    EinrichtungPruefen
End Sub

' Produktteil der Einrichtungsprüfung (Aufruf aus modEinrichtung)
Public Sub EinrichtungProdukt()
    Dim blatt As String
    EinrichtungBriefpapierPdf             ' Briefpapier als PDF und qpdf (modBriefpapierPdf, ab 1.30.0)
    EinrichtungDatei "PDF-Ausgabe", "Briefpapier-Vorlage", False, "Briefpapier (Excel-Vorlage .xltx)"
    If Len(PfadEinstellung("Briefpapier-Vorlage")) = 0 And UCase$(EinstellungOderLeer("Briefkopf")) <> "NEIN" Then
        If Len(PfadEinstellung("Briefkopf-Logo")) > 0 Then EinrichtungDatei "PDF-Ausgabe", "Briefkopf-Logo", False, "Logo im Text-Briefkopf"
    End If
    blatt = EinstellungOderLeer("Quellblatt")
    If Len(blatt) = 0 Then blatt = "PA400_00"
    EinrichtungZeile "Excel lesen", "Quellblatt", "Hinweis", blatt, "Blatt der BSI-Excel-Rechnung; fehlt es, gilt das erste Blatt."
End Sub

Public Sub XL2E_Exportieren()
    Quellcode_Exportieren
End Sub

' Dateiauswahl für "Excel einlesen". Wurde eine Excel-Datei ins Ablagefenster
' gezogen (modAblage), wird sie ohne Dateiauswahl übernommen.
Public Function QuelleAuswaehlen() As String
    Dim ordner As String, stapel As Collection, hinweis As String
    ' Reihenfolge: Rechnung aus dem Stapelfenster, mehrere abgelegte Dateien (neuer
    ' Stapel, ab PDF2E 1.41.0 / XL2E 1.32.0), eine abgelegte Datei, sonst Dateiauswahl
    QuelleAuswaehlen = StapelVorgabeHolen()
    If Len(QuelleAuswaehlen) > 0 Then Exit Function
    ' Sammeldateien (mehrere Rechnungen in einer Excel-Datei, ab 1.51.0) werden dabei
    ' in eine Datei je Rechnung aufgeteilt (modSammel)
    Set stapel = AblageStapelHolen(hinweis)
    If Not stapel Is Nothing Then
        QuelleAuswaehlen = StapelAusSammlung(stapel, hinweis)
        Exit Function
    End If
    QuelleAuswaehlen = AblageVorgabeHolen()
    If Len(QuelleAuswaehlen) > 0 Then GoTo Sammel
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "Excel-Rechnung auswählen"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel-Dateien", "*.xlsx;*.xlsm;*.xls"
        ordner = DateiauswahlStartordner()  ' zuletzt benutzter Ordner, sonst Eingangsordner (modHilfen, ab 1.61.8)
        If Len(ordner) > 0 Then .InitialFileName = ordner
        If .Show = -1 Then QuelleAuswaehlen = .SelectedItems(1)
        If Len(QuelleAuswaehlen) > 0 Then DateiauswahlOrdnerMerken QuelleAuswaehlen
        ' Filter umgangen (Dateiname "*.*" eingetippt): falsche Dateiart gleich melden (ab 1.61.6 / 1.53.5)
        If Len(QuelleAuswaehlen) > 0 Then
            If Not IstQuellDatei(QuelleAuswaehlen) Then
                MsgBox "Die gewählte Datei kann nicht eingelesen werden:" & vbLf & QuelleAuswaehlen & vbLf & vbLf & _
                       "Erwartet wird eine " & ABLAGE_DATEIART & "-Datei (" & EndungenText() & ").", vbExclamation, TOOL_NAME
                QuelleAuswaehlen = ""
                Exit Function
            End If
        End If
    End With
Sammel:
    If Len(QuelleAuswaehlen) = 0 Then Exit Function
    If IstSammelDatei(QuelleAuswaehlen) Then
        Set stapel = New Collection
        stapel.Add QuelleAuswaehlen
        QuelleAuswaehlen = StapelAusSammlung(stapel, "")
    Else
        ' Eine Datei: bei offenem Stapelfenster anhängen, sonst Stapel mit einer Zeile
        ' ohne Fenster (modStapel, ab 1.53.0)
        QuelleAuswaehlen = StapelEinzelDatei(QuelleAuswaehlen)
    End If
End Function

' Rechnung auslesen und in die Blätter "Rechnung" und "Positionen" schreiben
Public Sub QuelleEinlesen(ByVal pfad As String)
    Dim wb As Workbook
    Set wb = QuelleOeffnen(pfad)
    On Error GoTo Fehler
    ParseXL QuellBlatt(wb)
    wb.Close SaveChanges:=False
    Exit Sub
Fehler:
    Dim nr As Long, txt As String
    nr = Err.Number: txt = Err.Description
    wb.Close SaveChanges:=False
    Err.Raise nr, , txt
End Sub

' PDF der Rechnung mit Briefpapier (Vorlage) oder Briefkopf aus den Stammdaten erzeugen
Public Sub QuellPdfErstellen(ByVal quelle As String, ByVal ziel As String)
    Dim wbQ As Workbook, wbN As Workbook, ws As Worksheet
    Dim nr As Long, txt As String, vorlage As String, bp As Variant, vorher As String

    bp = BriefpapierPdf()                   ' Array(qpdf, Seite 1, Folgeseiten) oder Empty (ab 1.30.0)
    mPdfBriefpapier = Not IsEmpty(bp)
    Application.ScreenUpdating = False
    Set wbQ = QuelleOeffnen(quelle)
    On Error GoTo Fehler
    If Not mPdfBriefpapier Then vorlage = BriefpapierVorlage()
    If mPdfBriefpapier Then
        ' Briefpapier kommt danach per qpdf: leere Mappe, Rechnung wie bei der Vorlage ausrichten,
        ' Export über "Microsoft Print to PDF" (gleiche Lage auf jedem PC)
        vorher = PdfDruckerSetzen()
        Set wbN = Workbooks.Add(xlWBATWorksheet)
        Set ws = wbN.Worksheets(1)
        InhaltUebertragen QuellBlatt(wbQ), ws
    ElseIf Len(vorlage) > 0 Then
        Set wbN = Workbooks.Add(Template:=vorlage)   ' neue Mappe mit dem Briefpapier der Vorlage
        NormalAnsicht wbN
        Set ws = wbN.Worksheets(1)
        InhaltUebertragen QuellBlatt(wbQ), ws
    Else
        QuellBlatt(wbQ).Copy                     ' Kopie in eine neue, ungespeicherte Mappe
        Set wbN = ActiveWorkbook
        Set ws = wbN.Worksheets(1)
        If UCase$(EinstellungOderLeer("Briefkopf")) <> "NEIN" Then BriefkopfSetzen ws
        HinweiseAnfuegen ws
    End If
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=ziel, Quality:=xlQualityStandard, _
                           IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=False
    wbN.Close SaveChanges:=False
    Set wbN = Nothing
    wbQ.Close SaveChanges:=False
    DruckerZurueck vorher
    vorher = vbNullString
    If mPdfBriefpapier Then BriefpapierUnterlegen ziel, CStr(bp(0)), CStr(bp(1)), CStr(bp(2))
    Application.ScreenUpdating = True
    Exit Sub

Fehler:
    nr = Err.Number: txt = Err.Description
    On Error Resume Next
    If Not wbN Is Nothing Then wbN.Close SaveChanges:=False
    wbQ.Close SaveChanges:=False
    Application.CutCopyMode = False
    DruckerZurueck vorher
    Application.ScreenUpdating = True
    Err.Raise nr, , "PDF aus der Excel-Rechnung (" & ziel & "): " & txt
End Sub

' Pfad der Briefpapier-Vorlage (.xltx) aus der Einstellung, leer = keine oder
' nicht gefunden (dann Briefkopf als Text, mit Warnung im Protokoll)
Private Function BriefpapierVorlage() As String
    Dim pfad As String
    pfad = PfadEinstellung("Briefpapier-Vorlage")
    If Len(pfad) = 0 Then Exit Function
    If Not DateiVorhanden(pfad) Then
        Protokoll "Warnung", "Briefpapier-Vorlage nicht gefunden: " & pfad
        Application.ScreenUpdating = True
        If MsgBox("Die Briefpapier-Vorlage wurde nicht gefunden oder ist nicht erreichbar:" & vbLf & pfad & vbLf & vbLf & _
                  "OK: ohne Briefpapier weiter (Briefkopf als Text)." & vbLf & _
                  "Abbrechen: abbrechen und die Zeile 'Briefpapier-Vorlage' im Blatt 'Einstellungen' prüfen.", _
                  vbOKCancel + vbExclamation, TOOL_NAME) <> vbOK Then
            Err.Raise vbObjectError + 44, , "Abgebrochen: Briefpapier-Vorlage nicht gefunden: " & pfad
        End If
        Protokoll "Warnung", "Briefkopf wird als Text gesetzt (Briefpapier-Vorlage fehlt)."
        Exit Function
    End If
    BriefpapierVorlage = pfad
End Function

' Inhalt des BSI-Rechnungsblatts in das Blatt aus der Briefpapier-Vorlage übertragen:
' Werte, Formate, Spaltenbreiten, Zeilenhöhen, Druckbereich, manuelle Seitenumbrüche
' und Druckbereich. Kopf-/Fußzeile (Briefpapier) kommt aus der Vorlage, Ränder,
' Größe und Lage der Rechnung setzt BriefpapierLayout. Keine Application.PrintCommunication = False: darunter übernimmt Excel
' Kopfzeilen-Grafiken nicht zuverlässig.
Private Sub InhaltUebertragen(ByVal q As Worksheet, ByVal z As Worksheet)
    Dim i As Long
    ' Spaltenbreiten gelten in Zeichen der Standardschrift der Mappe. Die BSI-Datei
    ' hat Arial 10, eine neue Excel-Vorlage meist Aptos/Calibri 11: ohne Angleichen
    ' werden alle Spalten breiter und die letzte (€) rutscht auf eine 2. Seite (ab 1.20.3)
    ' Standardformat über eine unbenutzte Zelle holen: der Name "Normal" heißt in
    ' deutschem Excel "Standard" (ab 1.21.0)
    On Error Resume Next
    With z.Cells(z.Rows.Count, z.Columns.Count).Style.Font
        .Name = q.Cells(q.Rows.Count, q.Columns.Count).Style.Font.Name
        .Size = q.Cells(q.Rows.Count, q.Columns.Count).Style.Font.Size
    End With
    On Error GoTo 0
    q.Cells.Copy Destination:=z.Cells(1, 1)       ' ganzes Blatt: auch Spaltenbreiten und Zeilenhöhen
    Application.CutCopyMode = False
    NachlassZusatzLeeren z
    For i = 1 To q.UsedRange.Column + q.UsedRange.Columns.Count     ' Sicherheitsnetz Spaltenbreiten
        z.Columns(i).ColumnWidth = q.Columns(i).ColumnWidth
    Next i
    z.DisplayPageBreaks = False
    On Error Resume Next                          ' Seitenumbrüche/Skalierung: Fehler hier dürfen das PDF nicht verhindern
    If Len(q.PageSetup.PrintArea) > 0 Then z.PageSetup.PrintArea = q.PageSetup.PrintArea
    z.ResetAllPageBreaks
    For i = 1 To q.HPageBreaks.Count
        If q.HPageBreaks(i).Type = xlPageBreakManual Then z.HPageBreaks.Add Before:=z.Rows(q.HPageBreaks(i).Location.Row)
    Next i
    BriefpapierLayout q, z, HinweiseAnfuegen(z)
    On Error GoTo 0
End Sub

' Rechnung auf dem Briefpapier ausrichten (ab 1.21.0). Werte in mm aus den
' Einstellungen, leer = Vorgabe für das Briefpapier-Muster (Text ab 25 mm links,
' Fußzeilenlinie bei 270 mm, Rücksendezeile bei 49 mm; Excel setzt das Bild im
' PDF rund 4 mm tiefer, daher Anschrift ab 57 mm):
'   "Briefpapier-Ränder (mm)"       links;rechts;oben;unten  Vorgabe 25;20;30;29
'   "Briefpapier-Anschrift ab (mm)" Oberkante der ersten Anschriftzeile, Vorgabe 57
' Leere Randspalten (BSI: Spalte A) ragen in den linken Rand. Die Breite wird
' auf den Platz zwischen den Rändern verkleinert (nie vergrößert), Zeile 1 so
' hoch gesetzt, dass die Anschrift im Fenster des Umschlags steht.
Private Sub BriefpapierLayout(ByVal q As Worksheet, ByVal z As Worksheet, Optional ByVal hinweisBis As Long = 0)
    Dim r() As String, li As Double, re As Double, ob As Double, un As Double, ans As Double
    Dim c As Range, ersteSp As Long, letzteSp As Long, ersteZe As Long, letzteZe As Long
    Dim i As Long, breite As Double, vorne As Double, platz As Double, zoom As Long
    Dim ueber As Double, soll As Double, adrSp As Long
    Dim umbruch() As Long, nU As Long, s As Long, e As Long, k As Long, j As Long
    Dim hoehe As Double, verfuegbar As Double, zoomH As Long, inhaltBis As Long

    r = Split(EinstellungOderLeer("Briefpapier-Ränder (mm)") & ";;;;", ";")
    li = MmWert(r(0), 25): re = MmWert(r(1), 20): ob = MmWert(r(2), 30): un = MmWert(r(3), 29)
    ' Briefpapier als PDF liegt exakt (kein Versatz des Kopfzeilenbilds): Vorgabe 53 statt 57 (ab 1.30.0)
    ans = MmWert(EinstellungOderLeer("Briefpapier-Anschrift ab (mm)"), IIf(mPdfBriefpapier, 53, 57))

    ' sichtbarer Inhalt: erste/letzte Spalte und Zeile mit Text (" " zählt nicht)
    ersteSp = 0: letzteSp = 0: ersteZe = 0: letzteZe = 0
    For Each c In q.UsedRange.Cells
        If Len(Trim$(CStr(c.Text))) > 0 Then
            If ersteSp = 0 Or c.Column < ersteSp Then ersteSp = c.Column
            If c.Column > letzteSp Then letzteSp = c.Column
            If ersteZe = 0 Or c.Row < ersteZe Then ersteZe = c.Row
            If c.Row > letzteZe Then letzteZe = c.Row
        End If
    Next c
    If letzteSp = 0 Then Exit Sub
    inhaltBis = letzteZe
    If hinweisBis > letzteZe Then letzteZe = hinweisBis      ' Rechnungshinweise unter der Rechnung (ab 1.29.0)

    For i = 1 To ersteSp - 1
        vorne = vorne + z.Columns(i).Width
    Next i
    For i = ersteSp To letzteSp
        breite = breite + z.Columns(i).Width
    Next i
    platz = Application.CentimetersToPoints((210 - li - re) / 10)
    ' 3 % Reserve: Excel druckt Spalten etwas breiter als Columns().Width angibt,
    ' bei genau passender Breite rutschte Spalte M (€) sonst auf Seite 2 (1.21.1)
    zoom = 100
    If breite > platz * 0.97 Then zoom = Int(platz * 0.97 / breite * 100)
    If zoom < 10 Then zoom = 10

    ' Seiten der BSI-Datei (manuelle Umbrüche, dazwischen ÜBERTRAG) müssen je auf
    ' eine Seite passen, sonst bricht Excel zusätzlich um und der Übertrag steht
    ' allein auf einer Seite (1.22.0). Auf Folgeseiten wiederholt BSI Anschrift und
    ' "RECHNUNG": diese Zeilen ausblenden, "Blatt", Kun-Nr-Kasten und Spaltenköpfe bleiben.
    ReDim umbruch(0 To 0)
    On Error Resume Next
    For i = 1 To q.HPageBreaks.Count
        ' Umbruch hinter dem Rechnungsende (BSI) zählt nicht, sonst stünden die Hinweise allein auf einer Seite (1.30.1)
        If q.HPageBreaks(i).Type = xlPageBreakManual And q.HPageBreaks(i).Location.Row <= inhaltBis Then
            nU = nU + 1
            ReDim Preserve umbruch(0 To nU)
            umbruch(nU) = q.HPageBreaks(i).Location.Row
        End If
    Next i
    On Error GoTo 0
    For k = 1 To nU
        s = umbruch(k)
        For e = s To s + 20                       ' Zeile mit dem Kun-Nr-Kasten suchen
            If InStr(1, ZeilenText(z, e, letzteSp), "Kun-Nr", vbTextCompare) > 0 Then Exit For
        Next e
        If e <= s + 20 Then
            For j = s To e - 1
                If InStr(1, ZeilenText(z, j, letzteSp), "Blatt", vbTextCompare) = 0 Then z.Rows(j).Hidden = True
            Next j
        End If
    Next k
    ' Höhe je BSI-Seite; Seite 1 erst ab der Anschrift (darüber fest "ans" mm)
    verfuegbar = Application.CentimetersToPoints((297 - ob - un) / 10)
    zoomH = 100
    For k = 0 To nU
        If k = 0 Then s = IIf(ersteZe > 1, ersteZe, 1) Else s = umbruch(k)
        If k < nU Then e = umbruch(k + 1) - 1 Else e = letzteZe
        hoehe = 0
        For j = s To e
            If Not z.Rows(j).Hidden Then hoehe = hoehe + z.Rows(j).RowHeight
        Next j
        If k = 0 And ersteZe > 1 Then
            soll = Application.CentimetersToPoints((297 - ans - un) / 10)
        Else
            soll = verfuegbar
        End If
        ' nur bei vorgegebenen Seiten einpassen; ohne Umbrüche bricht Excel selbst um
        If nU > 0 And hoehe > 0 Then
            If hoehe > soll * 0.98 Then
                If Int(soll * 0.98 / hoehe * 100) < zoomH Then zoomH = Int(soll * 0.98 / hoehe * 100)
            End If
        End If
    Next k
    If zoomH < 50 Then
        Protokoll "Warnung", "Briefpapier: Eine Seite der BSI-Datei passt erst bei " & zoomH & _
                  " % auf eine Seite. Bitte Ränder prüfen (Einstellung 'Briefpapier-Ränder (mm)')."
        zoomH = 50
    End If
    If zoomH < zoom Then zoom = zoomH

    On Error Resume Next
    If Len(q.PageSetup.PrintArea) = 0 Then
        z.PageSetup.PrintArea = z.Range(z.Cells(1, 1), z.Cells(letzteZe, letzteSp)).Address
    End If
    With z.PageSetup
        .Orientation = xlPortrait
        .PaperSize = xlPaperA4
        .Zoom = zoom
        .LeftMargin = Application.CentimetersToPoints(li / 10) - vorne * zoom / 100
        If .LeftMargin < 0 Then .LeftMargin = 0
        .RightMargin = Application.CentimetersToPoints(re / 10)
        .TopMargin = Application.CentimetersToPoints(ob / 10)
        .BottomMargin = Application.CentimetersToPoints(un / 10)
        .CenterHorizontally = False
        ' Briefpapier-Grafik nicht mit der Rechnung verkleinern, nicht an den Rändern ausrichten
        .ScaleWithDocHeaderFooter = False
        .AlignMarginsHeaderFooter = False
        ' Grafik der Folgeseiten genau auf A4 (Seite 1 bleibt, wie in der Vorlage gesetzt:
        ' per Code gesetzte Bilder der ersten Seite zeigt Excel nicht an)
        If InStr(1, .CenterHeader, "&G", vbTextCompare) > 0 Then
            .CenterHeaderPicture.LockAspectRatio = msoFalse
            .CenterHeaderPicture.Height = Application.CentimetersToPoints(29.7)
            .CenterHeaderPicture.Width = Application.CentimetersToPoints(21)
        End If
    End With

    ' Nachprüfen, ob wirklich alle Spalten auf eine Seitenbreite passen (ab XL2E 1.50.2,
    ' Fiedler RE 2602716: Spalte M mit "€" kam allein auf eine 2. Seite). Excel druckt
    ' Spalten je nach PC (Bildschirmskalierung, Drucker) breiter als Columns().Width
    ' angibt, die 3 % Reserve reichten dort nicht.
    zoom = BreiteEinpassen(z, zoom, Application.CentimetersToPoints(li / 10), vorne)

    ' Anschrift an den linken Textrand: BSI schreibt sie in Spalte D (eingerückt unter
    ' "Bezeichnung"), das Briefpapier beginnt links mit der ersten Inhaltsspalte (1.21.1)
    If ersteZe > 0 Then
        For adrSp = 1 To letzteSp
            If Len(Trim$(CStr(z.Cells(ersteZe, adrSp).Text))) > 0 Then Exit For
        Next adrSp
        If adrSp > ersteSp And adrSp <= letzteSp Then
            ' bis 6 Zeilen ab der ersten Anschriftzeile, Leerzeilen dazwischen erlaubt
            For i = ersteZe To ersteZe + 5
                If Len(Trim$(CStr(z.Cells(i, adrSp).Text))) > 0 And Len(Trim$(CStr(z.Cells(i, ersteSp).Text))) = 0 Then
                    z.Cells(i, adrSp).Cut Destination:=z.Cells(i, ersteSp)
                    z.Cells(i, ersteSp).HorizontalAlignment = xlLeft
                    z.Cells(i, ersteSp).WrapText = False
                End If
            Next i
        End If
    End If

    ' Zeile 1 so hoch, dass die erste Anschriftzeile bei "ans" mm beginnt
    If ersteZe > 1 Then
        soll = Application.CentimetersToPoints((ans - ob) / 10) / (zoom / 100)
        For i = 2 To ersteZe - 1
            ueber = ueber + z.Rows(i).RowHeight
        Next i
        If soll - ueber > 0 And soll - ueber <= 409 Then
            z.Rows(1).RowHeight = soll - ueber
        Else
            Protokoll "Info", "Briefpapier: Anschrift lässt sich nicht auf " & ans & " mm setzen (Zeilen 1-" & ersteZe - 1 & " zu hoch)."
        End If
    End If
    If zoom < 100 Then Protokoll "Info", "Briefpapier: Rechnung auf " & zoom & " % verkleinert (Breite " & _
        Format$(breite / 28.35, "0.0") & " cm, Platz " & Format$(platz / 28.35, "0.0") & " cm)."
    On Error GoTo 0
End Sub

' Verkleinert die Rechnung schrittweise, bis Excel keinen senkrechten Seitenumbruch
' mehr in den Druckbereich setzt (alle Spalten auf einer Seitenbreite). Excel zählt
' VPageBreaks nur in der Umbruchvorschau zuverlässig, daher kurz umschalten.
' Ohne Drucker oder bei Fehlern bleibt der Zoom unverändert. Rückgabe: neuer Zoom.
Private Function BreiteEinpassen(ByVal z As Worksheet, ByVal zoom As Long, ByVal linksPt As Double, ByVal vorne As Double) As Long
    Dim wnd As Window, ansicht As Long, n As Long, versuch As Long, start As Long
    BreiteEinpassen = zoom
    start = zoom
    On Error Resume Next
    Set wnd = z.Parent.Windows(1)
    If Not wnd Is Nothing Then
        ansicht = wnd.View
        wnd.View = xlPageBreakPreview
    End If
    For versuch = 1 To 20
        n = -1
        n = z.VPageBreaks.Count
        If n <= 0 Then Exit For                    ' passt, oder Excel kann es nicht sagen
        If zoom - 2 < 10 Then Exit For
        zoom = zoom - 2
        With z.PageSetup
            .Zoom = zoom
            .LeftMargin = linksPt - vorne * zoom / 100
            If .LeftMargin < 0 Then .LeftMargin = 0
        End With
    Next versuch
    If n > 0 Then
        Protokoll "Warnung", "Briefpapier: Die Rechnung passt auch bei " & zoom & _
                  " % nicht auf eine Seitenbreite. Bitte Ränder prüfen (Einstellung 'Briefpapier-Ränder (mm)')."
    ElseIf zoom < start Then
        Protokoll "Info", "Briefpapier: Rechnung von " & start & " auf " & zoom & _
                  " % verkleinert, damit alle Spalten auf eine Seitenbreite passen."
    End If
    If Not wnd Is Nothing Then wnd.View = ansicht
    On Error GoTo 0
    BreiteEinpassen = zoom
End Function

' Rechnungshinweise unter die Rechnung schreiben (ab 1.29.0, Fiedler 07.12.2026:
' Eigentumsvorbehalt und Leergut-Hinweis). Text aus der Einstellung
' "Rechnungshinweise": "|" trennt Zeilen, **fett** markiert fett gesetzte Wörter, z. B.
'   Die gelieferte Ware bleibt bis zur vollständigen Bezahlung unser Eigentum.|Leergut
'   bleibt **unveräußerlich** und wird bei Verlust zum Wiederbeschaffungswert berechnet!
' Zwei Zeilen unter dem letzten Text, ab der ersten Inhaltsspalte, 8 pt. Ein
' Druckbereich wird nach unten verlängert. Rückgabe: letzte Hinweiszeile, 0 = keine.
Private Function HinweiseAnfuegen(ByVal ws As Worksheet) As Long
    Dim text As String, zeilen() As String, c As Range, ersteSp As Long, letzteZe As Long
    Dim i As Long, z As Long, roh As String, klar As String, fett As Collection, p As Long, a As Long
    Dim f As Variant, pa As Range

    text = Trim$(EinstellungOderLeer("Rechnungshinweise"))
    If Len(text) = 0 Then Exit Function
    For Each c In ws.UsedRange.Cells
        If Len(Trim$(CStr(c.Text))) > 0 Then
            If ersteSp = 0 Or c.Column < ersteSp Then ersteSp = c.Column
            If c.Row > letzteZe Then letzteZe = c.Row
        End If
    Next c
    If ersteSp = 0 Then Exit Function

    On Error Resume Next                          ' Hinweise dürfen das PDF nicht verhindern
    ' Manuelle Umbrüche hinter dem Rechnungsende entfernen, sonst kommen die Hinweise
    ' allein auf eine eigene Seite (RE 2602562, 1.30.1)
    For i = ws.HPageBreaks.Count To 1 Step -1
        If ws.HPageBreaks(i).Type = xlPageBreakManual Then
            If ws.HPageBreaks(i).Location.Row > letzteZe Then ws.HPageBreaks(i).Delete
        End If
    Next i
    zeilen = Split(text, "|")
    z = letzteZe + 1
    For i = 0 To UBound(zeilen)
        z = z + 1
        ' **...** entfernen und die Stellen für Fettdruck merken
        roh = Trim$(zeilen(i)): klar = "": Set fett = New Collection
        Do
            p = InStr(roh, "**")
            If p = 0 Then klar = klar & roh: Exit Do
            klar = klar & Left$(roh, p - 1)
            roh = Mid$(roh, p + 2)
            p = InStr(roh, "**")
            If p = 0 Then klar = klar & roh: Exit Do
            fett.Add Array(Len(klar) + 1, p - 1)
            klar = klar & Left$(roh, p - 1)
            roh = Mid$(roh, p + 2)
        Loop
        With ws.Cells(z, ersteSp)
            .NumberFormat = "@"
            .Value = klar
            .WrapText = False
            .HorizontalAlignment = xlLeft
            .Font.Size = 8
            .Font.Bold = False
            For Each f In fett
                .Characters(f(0), f(1)).Font.Bold = True
            Next f
        End With
    Next i
    If Len(ws.PageSetup.PrintArea) > 0 Then
        Set pa = ws.Range(ws.PageSetup.PrintArea)
        If Not pa Is Nothing Then
            If pa.Row + pa.Rows.Count - 1 < z Then
                ws.PageSetup.PrintArea = ws.Range(pa.Cells(1, 1), ws.Cells(z, pa.Column + pa.Columns.Count - 1)).Address
            End If
        End If
    End If
    On Error GoTo 0
    HinweiseAnfuegen = z
End Function

' Text einer Zeile (Spalten 1 bis bisSp) zum Suchen von Kennwörtern
' Zusatz in Spalte F einer Nachlasszeile unter dem WARENWERT (z. B. "Selbstabholer |
' Vergütungssortiment | 75,08 | EU | 2,00 | -1,50") erscheint nicht im PDF, wie schon
' nicht in der E-Rechnung (Fiedler 15.12.2026: "Selbstabholer auch in der PDF"; ab XL2E 1.46.4).
' Nachlasszeile = Text in D, Satz in K und Betrag in L; Suche endet am Leergut-Block.
Private Sub NachlassZusatzLeeren(ByVal z As Worksheet)
    Dim r As Long, letzte As Long, ab As Boolean, d As String
    letzte = z.UsedRange.Row + z.UsedRange.Rows.Count - 1
    For r = 1 To letzte
        d = Trim$(CStr(z.Cells(r, 4).Text))
        If Not ab Then
            If d = "WARENWERT:" Then ab = True
        Else
            If InStr(1, CStr(z.Cells(r, 2).Text), "LEERGUT", vbTextCompare) > 0 Then Exit For
            If InStr(1, CStr(z.Cells(r, 7).Text), "Zwischensumme", vbTextCompare) > 0 Then Exit For
            If Len(d) > 0 And Len(Trim$(CStr(z.Cells(r, 11).Text))) > 0 And Len(Trim$(CStr(z.Cells(r, 12).Text))) > 0 _
               And Len(Trim$(CStr(z.Cells(r, 6).Text))) > 0 Then
                Protokoll "Info", "PDF: Zusatz '" & Trim$(CStr(z.Cells(r, 6).Text)) & "' bei '" & d & "' ausgeblendet."
                z.Cells(r, 6).ClearContents
            End If
        End If
    Next r
End Sub

Private Function ZeilenText(ByVal ws As Worksheet, ByVal zeile As Long, ByVal bisSp As Long) As String
    Dim i As Long
    For i = 1 To bisSp
        ZeilenText = ZeilenText & " " & CStr(ws.Cells(zeile, i).Text)
    Next i
End Function

' Zahl in mm aus einer Einstellung, Komma oder Punkt; leer/ungültig = Vorgabe
Private Function MmWert(ByVal s As String, ByVal vorgabe As Double) As Double
    s = Trim$(Replace(s, ",", "."))
    If Len(s) = 0 Or Not IsNumeric(Replace(s, ".", "")) Then MmWert = vorgabe: Exit Function
    MmWert = Val(s)
    If MmWert < 0 Or MmWert > 297 Then MmWert = vorgabe
End Function

Public Function QuelleOeffnen(ByVal pfad As String) As Workbook
    Dim wb As Workbook, datei As String
    pfad = PfadBereinigt(pfad)
    If Not DateiVorhanden(pfad) Then Err.Raise vbObjectError + 43, , "Datei nicht gefunden: " & pfad & vbLf & _
        "Wurde sie verschoben oder umbenannt, oder ist das Laufwerk nicht erreichbar?"
    ' Excel kann keine zweite Mappe mit gleichem Namen öffnen (Fehler 1004)
    datei = Mid$(pfad, InStrRev(pfad, "\") + 1)
    For Each wb In Application.Workbooks
        If StrComp(wb.Name, datei, vbTextCompare) = 0 Then
            Err.Raise vbObjectError + 45, , "Die Mappe '" & datei & "' ist in Excel bereits geöffnet" & _
                IIf(StrComp(wb.FullName, pfad, vbTextCompare) = 0, "", " (" & wb.FullName & ")") & "." & vbLf & _
                "Bitte schließen und erneut versuchen."
        End If
    Next wb
    ' Keine Excel-Mappe, beschädigt oder mit Kennwort: verständliche Meldung statt
    ' Excel-Fehler 1004 (ab XL2E 1.53.5)
    Dim nr As Long, txt As String, alarme As Boolean
    alarme = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    Set QuelleOeffnen = Workbooks.Open(Filename:=pfad, ReadOnly:=True, UpdateLinks:=0, AddToMru:=False, Password:="")
    nr = Err.Number: txt = Err.Description
    On Error GoTo 0
    Application.DisplayAlerts = alarme
    If nr <> 0 Or QuelleOeffnen Is Nothing Then
        Err.Raise vbObjectError + 44, , "Die Datei lässt sich nicht als Excel-Mappe öffnen:" & vbLf & pfad & vbLf & vbLf & _
            "Mögliche Ursachen: keine Excel-Datei (nur umbenannt), beschädigt, mit Kennwort geschützt oder gerade " & _
            "von einem anderen Programm gesperrt." & IIf(Len(txt) > 0, vbLf & "(Excel meldet: " & txt & ")", "")
    End If
End Function

' Blatt aus Einstellung "Quellblatt" (Standard PA400_00), sonst das erste Blatt
Public Function QuellBlatt(ByVal wb As Workbook) As Worksheet
    Dim name As String
    name = EinstellungOderLeer("Quellblatt")
    If Len(name) = 0 Then name = "PA400_00"
    On Error Resume Next
    Set QuellBlatt = wb.Worksheets(name)
    On Error GoTo 0
    If QuellBlatt Is Nothing Then Set QuellBlatt = wb.Worksheets(1)
End Function

' Absender und Logo in die Kopfzeile, Register, Steuer und Bank in die Fußzeile.
' Excel erlaubt je Abschnitt nur rund 255 Zeichen. Formatcodes ohne Schriftnamen
' (&B fett, &8 Größe), damit sie in jeder Excel-Sprache gelten.
Private Sub BriefkopfSetzen(ByVal ws As Worksheet)
    Dim logo As String, bz As Long, kontakt As String, bank As String, gf As String

    kontakt = "Tel. " & StammOderLeer("Telefon")
    If Len(StammOderLeer("E-Mail")) > 0 Then kontakt = kontakt & "  " & ChrW(183) & "  " & StammOderLeer("E-Mail")
    If Len(StammOderLeer("Internet")) > 0 Then kontakt = kontakt & "  " & ChrW(183) & "  " & StammOderLeer("Internet")

    bz = TabellenZeile("Bankkonten", CStr(Feld("f_Konto").Value))
    If bz > 0 Then
        With ThisWorkbook.Worksheets("Bankkonten")
            bank = .Cells(bz, 1).Value & vbLf & "IBAN " & IbanLesbar(CStr(.Cells(bz, 3).Value))
            If Len(.Cells(bz, 4).Value) > 0 Then bank = bank & vbLf & "BIC " & .Cells(bz, 4).Value
        End With
    End If
    gf = StammOderLeer("Geschäftsführer")
    If Len(gf) > 0 Then gf = "Geschäftsführer: " & gf & vbLf

    Application.PrintCommunication = False
    With ws.PageSetup
        .CenterHeader = ""          ' BSI-Datei hat dort den Blattnamen (&A = "PA400_00")
        .LeftHeader = "&B&12" & Stamm("Name") & "&B" & vbLf & _
                      "&8" & Stamm("Straße") & ", " & Stamm("PLZ") & " " & Stamm("Ort") & vbLf & kontakt
        logo = PfadEinstellung("Briefkopf-Logo")
        If Len(logo) > 0 And DateiVorhanden(logo) Then
            .RightHeaderPicture.Filename = logo
            .RightHeaderPicture.LockAspectRatio = msoTrue
            .RightHeaderPicture.Height = Application.CentimetersToPoints(2.2)
            .RightHeader = "&G"
        ElseIf Len(logo) > 0 Then
            Protokoll "Warnung", "Briefkopf-Logo nicht gefunden: " & logo
        End If
        .LeftFooter = "&7" & Stamm("Name") & vbLf & gf & StammOderLeer("Registernummer")
        .CenterFooter = "&7" & "USt-IdNr. " & Stamm("USt-IdNr") & _
                        IIf(Len(StammOderLeer("Steuernummer")) > 0, vbLf & "Steuernummer " & StammOderLeer("Steuernummer"), "") & _
                        vbLf & "Seite &P von &N"
        .RightFooter = "&7" & bank
        .HeaderMargin = Application.CentimetersToPoints(0.8)
        .TopMargin = Application.CentimetersToPoints(3.6)
        .FooterMargin = Application.CentimetersToPoints(0.8)
        .BottomMargin = Application.CentimetersToPoints(2.4)
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    Application.PrintCommunication = True
End Sub

Private Function IbanLesbar(ByVal iban As String) As String
    Dim i As Long
    iban = Replace(iban, " ", "")
    For i = 1 To Len(iban) Step 4
        IbanLesbar = IbanLesbar & IIf(i > 1, " ", "") & Mid$(iban, i, 4)
    Next i
End Function

' Versionshistorie, neueste zuerst. Wird beim Start ins Blatt "Versionshistorie"
' geschrieben (modAnwendung.VersionshistorieAktualisieren). Bei jeder neuen Version
' oben eine Zeile ergänzen und TOOL_VERSION anpassen.
Public Function Versionen() As Collection
    Dim c As New Collection
    c.Add Array("1.57.2", "30.12.2026 15:20", "Korrektur", "Serie 'E-Rechnung erzeugen (n)' im Stapelfenster (Frank-Test XL2E 30.12.2026): schon erzeugte markierte Rechnungen wurden still übersprungen ('Für keine der 3 ...'). Neu: eine gemeinsame Rückfrage für alle schon erzeugten mit Liste, Hinweis auf erstellte E-Mail und anderen Platz (Verarbeitungsprotokoll): Ja = erneut erzeugen, vorhandene Datei ersetzen (ZugferdErzeugenSerie Parameter ersetzen, die Regel 'Rückfrage bei erzeugter Rechnung' greift dann nicht), Nein = nur die übrigen, Abbrechen. Danach keine zweite Bestätigung, außer für Warnungen. Mappen-Änderungen: keine.")
    c.Add Array("1.57.1", "30.12.2026 14:20", "Korrektur", "Umschalt+Klick im Stapelfenster markierte oft ab Zeile 1 (Frank-Test 30.12.2026, TXT2E 1.37.0, 39 Rechnungen): Ein Klick lädt die Rechnung, danach baut ListeFuellen die Liste neu auf (ListItems.Clear). Dabei verliert die ListView ihren Ausgangspunkt für Umschalt+Klick (Windows 'selection mark'), Umschalt+Klick nahm dann Zeile 1. Es klappte nur, wenn zwischen den Klicks kein Neuaufbau lief. Neu: modFenster.ListViewMarke/ListViewMarkeSetzen (LVM_GET/SETSELECTIONMARK, 32/64 Bit); ListeFuellen setzt den Punkt nach jedem Neuaufbau auf die geladene Rechnung, bei Mehrfachauswahl auf die vorherige Zeile. Mappen-Änderungen: keine.")
    c.Add Array("1.57.0", "30.12.2026 15:00", "Funktion", "Mehrfachauswahl im Stapelfenster (Frank 30.12.2026): Strg+Klick und Umschalt+Klick markieren mehrere Zeilen (ListView MultiSelect), ohne zu laden. Ab zwei markierten heißen die Knöpfe 'Prüfen (n)' und 'E-Rechnung erzeugen (n)'. Prüfen liest die markierten neu ein und prüft sie (modStapel.ZeilenPruefen, gemeinsam mit der Vorprüfung), Übersicht OK/Warnung/Fehler. Erzeugen: vorab weggelassen werden schon erzeugte, Fehler, zurückgestellte, 'keine E-Rechnung nötig'; eine Rückfrage mit Anzahl und Hinweis auf Handänderungen, bei Warnungen Ja = mit, Nein = ohne Warnung; dann je Rechnung einlesen, prüfen, modZugferd.ZugferdErzeugenSerie (keine Meldungen, Gründe gesammelt; EDI und Überschreiben mit Rückfrage = übersprungen), Excel gesperrt wie bei der Vorprüfung, am Ende Übersicht (Meldung + Protokoll). E-Mail bleibt einzeln. modHilfen.AktionAuffrischen gegen die 10-Minuten-Sperre. Mappen-Änderungen: keine.")
    c.Add Array("1.56.18", "30.12.2026 12:10", "Korrektur", "Anschrift mit vierstelliger PLZ (Frank 30.12.2026, wie PDF2E 1.64.19 nach Saalfeld RE 2627539): AnschriftLesen (modParserXL) verlangte eine Zeile 'PLZ Ort' mit 5 Ziffern und brach sonst mit Fehler 42 ab. Neu: Ohne fünfstellige PLZ gilt die letzte Anschriftszeile mit 4 Ziffern + Ort als PLZ/Ort (alte PLZ vor 1993 oder fehlende führende Null, z. B. 9212 statt 09212), Anschrift wie gedruckt, Warnung. Interne Belege (Kundennummern ohne E-Rechnung) unverändert. Test tests/xl_parser_test.py (test_anschrift). Mappen-Änderungen: keine.")
    c.Add Array("1.56.17", "28.12.2026 14:51", "Korrektur", "Spaltenbreiten beim Blattwechsel (Frank 28.12.2026: auch Speichern hilft nicht, Breiten gehen schon beim Wechsel auf ein anderes Blatt und zurück verloren): BlattLaden (modDaten) setzte bei jedem Aktivieren eines Stammdatenblatts die Breite 16 für jede Spalte, deren Überschrift gleich dem Feldnamen ist (Bedingung 'leer oder = Feldname' war dort immer wahr), z. B. Empfaenger Bemerkung/Vorgaben, Einstellungen Wert/Hinweis/Arbeitsplatz, Bankkonten Kontoinhaber/IBAN/BIC. Neu: UeberschriftNachziehen, Überschrift nur bei leer oder echter Änderung, Breite 16 nur für eine neue (leere) Spalte. Wiederherstellen der gemerkten Breiten jetzt nach der Einrichtungsprüfung, Blätter Einrichtung und Selbsttest nach dem Neuaufbau ebenso. Registry-Bereich neu 'Spaltenbreiten', der alte Bereich 'Spalten' aus 1.56.16 (konnte 16er-Breiten enthalten) wird beim Start gelöscht. Test tests/spaltenbreite_test.py. Mappen-Änderungen: keine.")
    c.Add Array("1.56.16", "28.12.2026 14:38", "Korrektur", "Spaltenbreiten je Arbeitsplatz (Frank 28.12.2026: 'die Spaltenbreite geht immer verloren'): Mit Backend wird die Mappe beim Schließen nicht gespeichert, ein Update ersetzt sie, geänderte Spaltenbreiten waren beim nächsten Start weg. Neues gemeinsames Modul modSpalten: Breiten aller Blätter in der Registry (HKCU\Software\VB and VBA Program Settings\<Tool>\Spalten, ein Wert je Blatt), Zuordnung über die Überschrift in Zeile 1 (sonst Spaltennummer), ausgeblendete Spalten unberührt. Merken beim Verlassen eines Blatts und beim Schließen, Wiederherstellen einmal am Anfang von ProduktNachStart (Mappe bleibt ungeändert). Neues Makro XL2E_SpaltenZuruecksetzen. Mappen-Änderungen: keine (neues Modul kommt mit 'Alle importieren').")
    c.Add Array("1.56.15", "28.12.2026 14:20", "Korrektur", "Stapelprüfung bedienbar (Frank 28.12.2026): Während 'Alle neu prüfen' bzw. der Vorprüfung eines neuen Stapels gibt das Programm Windows höchstens alle 0,1 s Zeit (DoEvents), Stapel- und Ablagefenster lassen sich verschieben und in der Größe ändern (die Prüfung wartet, solange gezogen wird). Excel ist dabei gesperrt (Application.Interactive = False), Knöpfe im Stapelfenster grau, Klicks in der Liste, X und Ablegen werden ignoriert, Mauszeiger Pfeil mit Sanduhr. Das Blatt wird bis zum Ende nicht neu gezeichnet. Die Sperre löst sich am Ende, nach jedem Fehler (AktionBeenden/ExcelZuruecksetzen) und nach einem Abbruch im VBA-Editor über einen Wächter (OnTime alle 5 s). Mappen-Änderungen: keine.")
    c.Add Array("1.56.14", "28.12.2026 14:05", "Korrektur", "Meldung 'Nicht genügend Speicher' beim Start behoben (Frank 28.12.2026, Excel 32 Bit): Ursache war das Lesen des gesamten VBA-Quelltexts über das VBA-Projekt (CodeStand für die Speicherfrage); ohne 'Zugriff auf das VBA-Projektobjektmodell vertrauen' kam die Meldung nicht. Der Code-Stand ist jetzt die Programmversion: Nach einem Code-Import mit neuer Version bleibt die Speicherfrage, sonst entfällt sie wie bisher. Startprotokoll in Fenster.log bleibt. Mappen-Änderungen: keine.")
    c.Add Array("1.56.13", "28.12.2026 13:50", "Korrektur", "Spur für die Meldung 'Nicht genügend Speicher' beim Start (Frank 28.12.2026, kommt etwa 4 s nach dem Öffnen auf dem Blatt Start, auch ohne 'Bei Bedarf kompilieren', Einrichtung dabei vollständig): Protokollzeilen in %TEMP%\<Tool>\Fenster.log vor/nach jedem Schritt von ProduktNachStart (Einrichtungsprüfung je Prüfschritt, AblageStart, ProduktStart, SchaltflaechenZustand, CodeStandMerken) und in CodeStand je VBA-Komponente. Verdacht CodeStand (liest per VBProject den Quelltext aller Module), nicht belegt. Mappen-Änderungen: keine.")
    c.Add Array("1.56.12", "28.12.2026 13:35", "Korrektur", "Start (Frank 28.12.2026): Meldung 'Nicht genügend Speicher' beim Wechsel Start -> Rechnung, auch mit 1.36.7, Statusleiste dabei 'Einrichtung wird geprüft'. Ablage- und Stapelfenster entstehen jetzt erst nach der Einrichtungsprüfung (ProduktNachStart), nicht schon beim frühen Blattwechsel (modAnwendung.StartLaeuft, höchstens 30 s). Vermutete Ursache: Anlegen der ListView (ActiveX) setzt das VBA-Projekt zurück, die anschließende Prüfung (Application.Run) übersetzt neu. Mappen-Änderungen: keine.")
    c.Add Array("1.56.11", "28.12.2026 13:20", "Korrektur", "Ablage-/Stapelfenster (Frank 28.12.2026): Lage wird je Bildschirm in echten Pixeln relativ zur Excel-Ecke gemerkt, ohne Umrechnung (die an Excel gemessene Skalierung speicherte falsche Lagen, z. B. Ablagefenster immer am rechten Rand). Gespeichert wird schon beim Verschieben bzw. Ändern der Größe (Sekundentakt), nicht erst beim Schließen. Alte Einträge liefern nur noch die Größe, die Lage gilt dann als Standard. Spur in %TEMP%\XL2E\Fenster.log (Merken, Wiederherstellen, Gründe fürs Nicht-Speichern, Laden der Fenster zur Eingrenzung der Speichermeldung). Mappen-Änderungen: keine.")
    c.Add Array("1.56.10", "28.12.2026 13:05", "Korrektur", "Intern: Versionshistorie auf zwei Prozeduren verteilt (Versionen und VersionenAelter), weil VBA eine Prozedur auf 64 KB begrenzt und Versionen in PDF2E kurz davor war. Neuer Test tests/prozedur_groesse_test.py warnt ab 32.000 und bricht ab 40.000 Zeichen je Prozedur ab. Anzeige im Blatt Versionshistorie unverändert. Mappen-Änderungen: keine.")
    c.Add Array("1.56.9", "28.12.2026 12:55", "Korrektur", "Ablage-/Stapelfenster (Frank 28.12.2026): Lage und Größe gingen nach einem Update verloren. Gespeichert wird jetzt nur noch, was der Anwender in der Sitzung verändert hat (verschoben oder Größe geändert); eine vom Programm gesetzte Standardlage überschreibt nie mehr die gemerkte. Die gemerkte Größe gilt auch, wenn die Lage beim Öffnen (Excel noch minimiert/unsichtbar) nicht bestimmbar ist. Mappen-Änderungen: keine.")
    c.Add Array("1.56.8", "28.12.2026 12:38", "Korrektur", "Neuerungen-Fenster (Frank 28.12.2026): Größe mit der Maus änderbar (Rand/Ecke ziehen, WS_THICKFRAME über modFenster.FensterRandEin). Textfeld wächst mit, OK bleibt unten rechts, Band/Überschrift/Einleitung werden breiter. Bisherige Größe ist Standard- und Mindestgröße, Größe wird nicht gemerkt. Mappen-Änderungen: keine. Starter unverändert 1.4.3.")
    c.Add Array("1.56.7", "28.12.2026 12:45", "Korrektur", "Stapelfenster (Frank 28.12.2026): Klick auf eine Spaltenüberschrift sortiert die Liste nach dieser Spalte, nochmal klicken dreht die Richtung um, Marke ^ bzw. v an der Überschrift. Zahlen (Nr, RE-Nr, Kd-Nr, Betrag) numerisch, Geprüft nach OK/Warnung/Fehler, E-Rechnung/E-Mail nach Zeitpunkt, leere Werte immer unten. Nur die Anzeige wird sortiert, 'Nächste Rechnung' folgt der angezeigten Reihenfolge. Gilt bis Excel geschlossen wird. Ohne ListView (ListBox-Ersatz) kein Sortieren. Mappen-Änderungen: keine. Starter unverändert 1.4.3.")
    c.Add Array("1.56.6", "28.12.2026 13:00", "Korrektur", "Filter beim Neuladen der Stammdaten (Franks Test 28.12.2026, TXT2E 1.36.6): Bei gesetztem AutoFilter schrieb BlattLaden die Daten-Arrays nicht zeilengleich, in der sichtbaren Zeile standen Schlüssel anderer Datensätze nebeneinander und in ID/Rev Datumswerte. Jetzt hebt BlattLaden den Filter vorher auf (FilterAufheben) und setzt ihn danach wieder (FilterWiederherstellen, modHilfen), ebenso Stapel leeren und Rechnung leeren. ZeileSpeichern speichert nur noch, wenn ID/Rev ganze Zahlen sind und der Schlüssel der Zeile zum Datensatz mit dieser ID passt (außer der Anwender hat die erste Spalte geändert); sonst Meldung, Protokoll, Neuladen. Starter unverändert 1.4.3.")
    c.Add Array("1.56.5", "28.12.2026 12:15", "Korrektur", "Stammdaten mit gesetztem Filter (Krug 28.12.2026: Empfänger Ziegler weg nach Bearbeiten der REWE-Zeilen mit Filter): Die letzte Zeile wurde mit End(xlUp) bestimmt, das vom Filter ausgeblendete Zeilen überspringt. Neue Empfänger, Lieferorte, Pfandartikel, Zahlungskonditionen und Protokollzeilen konnten so in einer ausgeblendeten Zeile landen und deren Datensatz im Backend überschreiben, die Suche fand ausgeblendete Empfänger nicht. Jetzt LetzteZeile und ZeileMitSchluessel (modHilfen) unabhängig vom Filter an allen Stellen, auch statt Range.Find in Brauerei, Einstellungen, Arbeitsplatz, Mailvorlage. BlattLaden schreibt alte Zeilen leer statt ClearContents und wendet den Filter danach neu an. Einfügen in gefilterte Liste: geänderte ausgeblendete Zeilen werden nicht gespeichert, Meldung und Neuladen. Starter unverändert 1.4.3.")
    c.Add Array("1.56.4", "28.12.2026 11:45", "Korrektur", "Spaltenüberschriften im Blatt Empfaenger (Frank 28.12.2026, Krug): Nach dem Laden aus der Datenbank standen in neuen Spalten die internen Feldnamen (KIBAN, StNr, GSMail, ggf. ZRNummer, WEGLN, KGLN), umbenannt wurde erst beim Einlesen. Jetzt setzt BlattLaden lesbare Überschriften mit Hinweis (Kunden-IBAN, Steuernummer, E-Mail Gutschrift usw.) und benennt vorhandene Feldnamen um, Lieferorte 'Strasse' -> 'Straße'. Folge vorher: Empfänger-Import ordnete eine Listenspalte 'Kunden-IBAN' nicht zu, solange im Blatt 'KIBAN' stand. Vorlage mit den Spalten L-N. Starter unverändert 1.4.3.")
    c.Add Array("1.56.3", "27.12.2026 23:30", "Korrektur", "Einrichtung prüfen: Bankkonten und Zahlungskonditionen werden vor der Prüfung aus der Datenbank geladen. Nach einem Update meldete die Prüfung sonst 'Standard-Bankkonto: keins' bzw. die Zahlungskondition der leeren Mappe, obwohl in der Datenbank ein Standard mit x steht (Franks Test 1.64.2). Rechnungen waren nicht betroffen, das Einlesen lädt alle Stammdaten.")
    c.Add Array("1.56.2", "27.12.2026 22:32", "Änderung", "Versionsliste mit Uhrzeit (Frank 27.12.2026): Datum einer Version darf die Uhrzeit enthalten ('27.12.2026 22:40'), ab dieser Version Pflicht (tests/neuerungen_test.py). Fenster Neuerungen zeigt sie ('vom 27.12.2026, 22:40 Uhr'), Blatt Versionshistorie mit Datum und Uhrzeit. Ältere Versionen ohne bekannte Uhrzeit nur mit Datum; 1.56.0 und 1.56.1 nachgetragen aus dem Zeitpunkt der Pakete. Starter unverändert 1.4.3.")
    c.Add Array("1.56.1", "27.12.2026 22:31", "Änderung", "Fenster Neuerungen (Franks Test 27.12.2026): Überschrift und bisherige Version mit Datum aus der Versionsliste (z. B. TXT2E 1.36.1 vom 27.12.2026, bisherige Version 1.35.8 vom 27.12.2026); die Sätze stehen bei einem Sprung über mehrere Versionen unter einer Zwischenüberschrift je Version mit Datum, neueste zuerst, Versionen ohne Anwendertext entfallen, gleiche Sätze nur bei der neuesten Version. Uhrzeiten führt die Versionsliste nicht. Starter unverändert 1.4.3.")
    c.Add Array("1.56.0", "27.12.2026 14:48", "Neue Funktion", "Neuerungen nach einem Update: Der Starter (ab 1.4.3) ruft nach einem Update auf eine höhere Version NeuerungenZeigen(bisher, neu) auf; ein Fenster listet die Anwendertexte aller Versionen dazwischen (neue Funktion Neuerungen in modProdukt, ein kurzer Satz je Version, leer = intern). Ersetzt die Meldung des Starters. Neues Makro XL2E_Neuerungen (Alt+F8) zeigt die Neuerungen seit einer wählbaren Version.")
    c.Add Array("1.55.11", "27.12.2026", "Fehlerbehebung", "Paket für die Kunden-Installationen (Frank 27.12.2026): Enthält jetzt auch die Saalfeld-Korrekturen, die bisher nur einzeln ausgeliefert waren (siehe 1.53.8 und 1.53.9: Sammelkunden im Stapel ohne wiederholte Meldung, Lieferort mit mehrzeiligem Namen, Leergut-Konto ohne Saldo-Spalten, Beleg ohne Betrag). Dazu Starter 1.4.2, einziges Bankkonto als Standard und Zahlungsziel mit Wörtern vor der Tageszahl.")
    c.Add Array("1.55.10", "27.12.2026", "Fehlerbehebung", "Skonto-Angabe in der E-Rechnung: Zahlungsbedingungen mit Wörtern vor der Tageszahl (z. B. 'Zahlungsziel: Monatsrechnung 30 Tage, 3 % Skonto') werden als Skonto erkannt (gemeinsamer Teil mit PDF2E/TXT2E).")
    c.Add Array("1.55.9", "27.12.2026", "Fehlerbehebung", "Bankkonto: Steht im Blatt 'Bankkonten' nur ein Konto, gilt es automatisch als Standard, auch ohne x. Bisher blieb das Konto der Rechnung dann leer und 'Einrichtung prüfen' warnte. Bei mehreren Konten ohne x bleibt die Warnung.")
    c.Add Array("1.55.8", "27.12.2026", "Fehlerbehebung", "Briefpapier als PDF: qpdf.exe wird jetzt direkt gestartet statt über die Eingabeaufforderung (cmd.exe). Malwarebytes hatte den bisherigen Start aus Excel als Exploit blockiert, dadurch fielen die Prüfung beim Start und das Unterlegen des Briefpapiers aus. Lehnt der Virenschutz den Start trotzdem ab, kommt eine verständliche Meldung. Paket mit Starter 1.4.2.")
    c.Add Array("1.55.7", "26.12.2026", "Fehlerbehebung", "Paket mit Starter 1.4.1: öffentlicher Schlüssel für das signierte Internet-Update eingetragen. Programm unverändert.")
    c.Add Array("1.55.6", "24.12.2026", "Funktion", "Paket mit Starter 1.4.0: Internet-Update nur noch mit Signatur (Schlüsselpaar, privater Schlüssel nur beim Betreuer) und mit eigenem Kanal je Kunde. Update-URL leer = kein Internet-Update. Programm unverändert.")
    c.Add Array("1.55.5", "24.12.2026", "Fehlerbehebung", "Paket mit Starter 1.3.3: Internet-Update über https://office-dev.de (ohne www, die www-Adresse leitet um und der Abruf folgte dem nicht). Programm unverändert.")
    c.Add Array("1.55.4", "23.12.2026", "Fehlerbehebung", "Paket mit Starter 1.3.2 (Version und Produkt im Blatt Starter sichtbar). Programm unverändert gegenüber der Vorversion.")
    c.Add Array("1.55.3", "23.12.2026", "Fehlerbehebung", "Fehlerbehebung (Frank 23.12.2026): Ein Pfad mit unsichtbarem Zeichen am Anfang (Tabulator, geschütztes Leerzeichen, Zeilenumbruch, z. B. beim Kopieren mitgekommen) wurde nicht als Pfad mit Laufwerk erkannt. PfadBereinigt entfernt solche Zeichen und typografische Anführungszeichen jetzt (gemeinsam mit Starter 1.3.1).")
    c.Add Array("1.55.2", "23.12.2026", "Fehlerbehebung", "Fehlerbehebung (Frank 23.12.2026): Von großem auf kleineren Bildschirm stand das Ablagefenster noch über den Schaltflächen. Der Abstand zu Excel wird jetzt mit der Skalierung umgerechnet, mit der Excel tatsächlich zeichnet (gemessen an der Tabelle).")
    c.Add Array("1.55.1", "23.12.2026", "Fehlerbehebung", "Fehlerbehebung (Frank 23.12.2026): Beim Verschieben von Excel auf einen Bildschirm mit anderer Auflösung/Skalierung stand das Stapelfenster falsch (ganz oben). Lage jetzt in Pixeln mit der Skalierung des Bildschirms von Excel; eine nur wegen Platzmangel verschobene Lage wird nicht gespeichert, zurück auf dem alten Bildschirm stimmt sie wieder.")
    c.Add Array("1.55.0", "23.12.2026", "Neu", "Ablage- und Stapelfenster merken sich ihre Lage relativ zur linken oberen Ecke des Excel-Fensters und ziehen mit, wenn Excel verschoben wird (auch auf einen anderen Bildschirm). Wird Excel minimiert, verschwinden sie und kommen mit Excel wieder.")
    c.Add Array("1.54.0", "23.12.2026", "Neue Funktion", "Pfand-Artikelnummer: neue Einstellung Pfand-Artikelnummer Basis (z. B. 99000). Gesetzt = Pfandpositionen tragen in der E-Rechnung (BT-155) die lange BSI-Nummer (Leergut-Nr. 22 -> 99022), passend zur Artikeltabelle bei REWE. Leer = wie bisher")
    c.Add Array("1.53.9", "22.12.2026", "Fehlerbehebung", "Saalfeld 22.12.2026: Beleg ohne berechnete Positionen mit Rechnungsbetrag 0,00 (z. B. nur Leihgeräte zurückgenommen): keine Fehler mehr, Status 'OK - keine E-Rechnung nötig (Beleg ohne Betrag)'. Gemeinsame Module mit PDF2E 1.61.11 abgeglichen.")
    c.Add Array("1.53.8", "22.12.2026", "Fehlerbehebung", "Sammelkundennummern im Stapel (Saalfeld 22.12.2026): Beim Prüfen mehrerer Rechnungen kam bei jeder Rechnung eines Sammelkunden die Meldung 'Die Änderung wurde NICHT gespeichert: <Kundennr. / Name / PLZ> gibt es schon'. Ursache: Der Empfänger wurde im Blatt Empfaenger nicht wiedergefunden (Suche verglich Leerzeichen am Ende und Platzhalter anders als die Datenbank) und deshalb jedes Mal neu angelegt. Jetzt wird er wie in der Datenbank gefunden (ohne Leerzeichen am Rand, ohne Groß-/Kleinschreibung, auch in ausgeblendeten Zeilen). Sollte beim Prüfen eines Stapels trotzdem eine Stammdaten-Änderung nicht gespeichert werden können, kommt nur noch eine gemeinsame Meldung am Ende, Einzelheiten im Protokoll.")
    c.Add Array("1.53.7", "21.12.2026", "Fehlerbehebung", "Ablagefenster unter Office 2024 / Microsoft 365 (Saalfeld 21.12.2026, 64 Bit): Office sperrt dort ActiveX-Steuerelemente ab Werk, das Fenster kam nicht (Fehler -2146762748 'nicht vertrauenswürdig'). Protokoll, Einrichtung prüfen und Ablage-Diagnose nennen jetzt den Grund und die Abhilfe im Trust Center; kein erneuter Versuch bei jedem Blattwechsel. " & _
        "Dateiauswahl beim Einlesen (Frank 21.12.2026): startet im Ordner der zuletzt gewählten Datei (je PC und Windows-Benutzer), erst wenn es den nicht mehr gibt, im Eingangsordner.")
    c.Add Array("1.53.5", "17.12.2026", "Fehlerbehebung", "Robustheit (Frank 17.12.2026): ungültige Eingaben, Dateien, Pfade und Einstellungen führen nicht mehr zu VBA-Debugger oder unverständlichen Excel-Meldungen. Knöpfe im Stapelfenster, Mappen-Ereignisse, Info und Einrichten fangen Fehler ab (EreignisFehler). Fehlertexte mit Hinweis auch für Typen unverträglich, Index außerhalb, Überlauf, Excel-Fehler 1004 u. a. Prüfen meldet Text " & _
        "statt Zahl in den Positionen, #WERT!-Felder, ungültiges Datum, Rechnungsart, Leistungszeitraum, unbekannte Einheit, ungültige IBAN der Brauerei und unbekannte Zahlungskondition. Falsche Datei: klare Meldung, wenn keine Rechnung erkannt wird. Einrichtung prüfen zeigt ungültige Einstellungswerte (Ja/Nein, Auswahl, Zahlen, Einheiten). E-Rechnung-Adapter wird vor dem Erzeugen " & _
        "geprüft. XL2E: Fehlerbehebung Einheit Tonne (TNE, Treber seit 1.46.4) fehlte im Smart-Tools-Adapter, E-Rechnung erzeugen brach ab. Datei, die keine Excel-Mappe ist oder ein Kennwort hat, wird verständlich gemeldet; Dateiauswahl prüft die Endung.")
    c.Add Array("1.53.4", "16.12.2026", "Fehlerbehebung", "Fehlerbehebung (Frank 16.12.2026): Beim E-Mail-Erstellen kam mit Backend der Hinweis 'Zeilen und Spalten bitte nicht mit Excel löschen oder einfügen'. Ursache: die fehlende Zeile 'Betreff REWE' im Blatt Mailvorlage wurde per Zeile einfügen ergänzt und danach wieder verworfen. Jetzt wird sie unten angefügt und im Backend gespeichert.")
    c.Add Array("1.53.3", "16.12.2026", "Fehlerbehebung", "Fehlerbehebung (Frank 16.12.2026): 'E-Rechnung anzeigen' ist auf Start, Rechnung und im Stapelfenster nur noch aktiv, wenn die Datei der E-Rechnung tatsächlich vorhanden ist (vorher genügte ein Eintrag im Verarbeitungsprotokoll). 'E-Mail erstellen' braucht ebenfalls die vorhandene Datei.")
    c.Add Array("1.53.2", "16.12.2026", "Änderung", "Stapelfenster: Schaltfläche 'Ausgewählte laden' entfällt (Klick in der Liste lädt die Rechnung), wieder fünf Schaltflächen je Reihe. Nur wenn die Liste auf einem PC keine Klicks meldet, erscheint sie als Ersatz.")
    c.Add Array("1.53.1", "16.12.2026", "Korrektur", "Stapelfenster: 'Zurückstellen' ist bei erledigten Rechnungen (E-Rechnung erzeugt oder nicht nötig) grau; erledigte zeigen in der Spalte Hinweis kein 'zurückgestellt' mehr, die Marke wird beim Erledigen entfernt (auch bei früher erzeugten aus dem Verarbeitungsprotokoll).")
    c.Add Array("1.53.0", "16.12.2026", "Neue Funktion", "Stapelfenster (Frank 16.12.2026): Ist es offen, wird eine einzelne abgelegte oder eingelesene Datei unten angehängt und gleich geladen (schon enthaltene: ihre Zeile wird geladen). Mehrere abgelegte Dateien ergeben weiter einen neuen Stapel. Eine Datei mit mehreren Rechnungen wird angehängt, wenn sie höchstens 'Stapel anhängen bis' Rechnungen enthält (neue Einstellung, Standard 5), sonst neuer Stapel. Neue Schaltfläche 'Stapel leeren' (alle oder nur erledigte entfernen, Fenster bleibt offen); sechs Schaltflächen je Reihe. Bei geschlossenem Fenster wird eine einzelne Excel-Datei ein Stapel mit einer Zeile, den 'Stapel anzeigen' zeigt. Gilt auch für Sammeldateien.")
    c.Add Array("1.52.3", "16.12.2026", "Korrektur", "Korrektur: Bei der Mindesthöhe zeigte das Stapelfenster nur etwa 4,5 Zeilen (Scrollbalken und Bildschirmskalierung nicht berücksichtigt). Die Mindesthöhe wird jetzt aus der tatsächlichen Zeilenhöhe, der Kopfzeile und dem Scrollbalken gemessen, es sind immer 5 ganze Zeilen zu sehen. Kopfzeile bei Sammeldateien: Anzahl Rechnungen stand doppelt (n abgelegte Dateien, n Rechnungen: n Rechnungen, …), jetzt nur einmal.")
    c.Add Array("1.52.2", "16.12.2026", "Korrektur", "Korrektur: Beim Schließen der Mappe blinkten Ablage- und Stapelfenster ohne Ende und Excel schloss nicht (seit 1.52.0). Ab dem Schließen zeigt das Programm einige Sekunden lang kein Fenster mehr an und ändert nichts mehr an ihnen; die Größe wird nur noch korrigiert, wenn das Fenster sichtbar und nicht minimiert ist, und nie öfter als 15-mal in 2 Sekunden. Der Rand wird ohne Aktivieren des Fensters eingeschaltet.")
    c.Add Array("1.52.1", "16.12.2026", "Korrektur", "Stapelfenster: Grau markiert ist jetzt immer die geladene Rechnung (wie > und Fettschrift). Bisher blieb nach einem Klick die erste Zeile grau markiert, weil die Liste nach dem Neuaufbau von sich aus die erste Zeile markiert. Sammeldatei: Dateiname und Anzahl stehen nur noch einmal in der Kopfzeile")
    c.Add Array("1.52.0", "16.12.2026", "Neue Funktion", "Ablage- und Stapelfenster: Größe mit der Maus änderbar (Rand ziehen), Position und Größe merkt sich das Programm je Arbeitsplatz und Windows-Benutzer (Registry) und stellt sie beim nächsten Öffnen wieder her. Stapelfenster: kleiner = weniger Zeilen mit Scrollbalken, breiter = breitere Spalte Hinweis; Mindestgröße: alle Schaltflächen sichtbar und 5 Zeilen. Liegt die gemerkte Position auf keinem Bildschirm mehr (z. B. zweiter Monitor fehlt), gilt die Standardposition. Neues Makro XL2E_FensterZuruecksetzen (Alt+F8).")
    c.Add Array("1.51.0", "16.12.2026", "Neue Funktion", "Sammeldatei: Eine Excel-Datei mit mehreren Rechnungen (BSI-Druck für einen Zeitraum oder einen Nummernbereich, Fiedler) wird beim Einlesen oder Ablegen erkannt und in eine Datei je Rechnung aufgeteilt (%TEMP%\XL2E\<Dateiname>\RE_<Nr>.xlsx); alle Rechnungen kommen ins Stapelfenster. Mehrseitige Rechnungen bleiben zusammen, Kopien (Vermerk Duplikat/Kopie oder gleiche Rechnung noch einmal) werden übersprungen, Rechnungen und Gutschriften ohne Nummer bleiben als eigene Zeile. Sammeldateien zusammen mit anderen Excel-Dateien abgelegt ergeben einen gemeinsamen Stapel. Neue Einstellung „Stapel max. Rechnungen“ (ersetzt „Stapel max. Dateien“): zählt die Zeilen im Stapel; bei mehr Rechnungen Rückfrage statt Abschneiden.")
    c.Add Array("1.50.2", "16.12.2026", "Korrektur", "PDF mit Briefpapier: Die letzte Spalte der Rechnung (€) kam bei Fiedler (RE 2602716) allein auf eine zusätzliche Seite, weil Excel die Spalten auf diesem PC breiter druckt als berechnet. XL2E prüft jetzt nach dem Einrichten der Seite, ob Excel einen senkrechten Seitenumbruch setzen würde, und verkleinert die Rechnung dann schrittweise, bis alle Spalten auf eine Seitenbreite passen (Protokoll-Info mit dem neuen Zoom).")
    c.Add Array("1.50.1", "16.12.2026", "Korrektur", "Stapelfenster: Nach dem Klick auf eine Schaltfläche (z. B. Prüfen) oder beim Zurückwechseln ins Fenster sprang die Auswahl auf die erste Rechnung und lud sie. Ursache: Die Liste behielt den Fokus ohne markierte Zeile, Windows markierte beim erneuten Aktivieren die erste Zeile und meldete das als Klick. Der Fokus geht jetzt nach jedem Klick in der Liste auf die Schaltflächen, die Liste ist kein Tab-Ziel mehr, und ein solcher Klick wird beim Drücken einer Schaltfläche verworfen.")
    c.Add Array("1.50.0", "16.12.2026", "Neue Funktion", "Neue Spalte E-Mail Gutschrift im Blatt Empfaenger (wird automatisch angelegt, Backend Schema 9): Gutschriften (Typ 389 und 381) gehen an diese Adresse, wenn sie gefüllt ist, sonst wie bisher an E-Mail Rechnung (Frank 16.12.2026, z. B. Gessner: Rechnungen an Händler und GES, Gutschriften nur an den Händler). G5-Empfänger bekommen weiter die zentrale G5-Adresse. Der Empfänger-Import füllt die Spalte ebenfalls")
    c.Add Array("1.49.5", "16.12.2026", "Korrektur", "Blatt Einstellungen: Spalte Wert nach dem Laden in allen Zeilen gelb (Eingabefeld) wie in der Vorlage")
    c.Add Array("1.49.4", "16.12.2026", "Korrektur", "Blatt Einstellungen: leere Hinweistexte (z. B. Einheit Pfand, Briefpapier-PDFs, qpdf-Pfad) werden aus dem Programm nachgetragen, Werte bleiben. Hinweisspalte nach dem sortierten Laden einheitlich grau und kursiv")
    c.Add Array("1.49.3", "16.12.2026", "Korrektur", "Auslieferung: ZIP enthält wieder den Ordner logo (in 1.49.2 fehlte er). Code unverändert")
    c.Add Array("1.49.2", "16.12.2026", "Korrektur", "Fehlende Einstellungen werden auch ohne Neustart angelegt: beim Aktivieren des Blatts Einstellungen und vor jedem Einlesen (vorher nur beim Öffnen der Mappe, nach einem Modulimport fehlten die Zeilen bis zum Neustart). Vor jedem Einlesen werden sie außerdem vor der Übernahme aus der Programmmappe angelegt, damit keine Werte der Mappe ins Backend gelangen")
    c.Add Array("1.49.1", "16.12.2026", "Korrektur", "Zusammenführung: enthält 1.48.7 (fehlende Einstellungen werden automatisch angelegt) und die alphabetische Sortierung der Einstellungen")
    c.Add Array("1.49.0", "16.12.2026", "Neue Funktion", "Gemeinsamer Teil: Blatt Einstellungen wird alphabetisch nach Einstellung aus der Datenbank geladen (gleiche Einstellung: zuerst die Zeile für alle Plätze, dann nach Arbeitsplatz), ausgeblendete Zeilen werden eingeblendet. Neue Einstellung Einstellungen sortieren nach (Standard Einstellung; Eingabe = wie bisher), Zeile legt das Programm selbst an")
    c.Add Array("1.48.7", "16.12.2026", "Neue Funktion", "Fehlende Einstellungen werden beim Start automatisch angelegt: alle Einstellungen, die das Programm kennt (z. B. REWE Kreditorennummer, Kundennummern ohne E-Rechnung, G5 Skonto, Kunden-IBAN bei Lastschrift), erscheinen mit Vorgabewert (meist leer) und Hinweis im Blatt Einstellungen und im Backend. Sie werden vor der Übernahme aus der Programmmappe angelegt, damit keine Werte einer anderen Installation ins Backend gelangen")
    c.Add Array("1.48.6", "15.12.2026", "Korrektur", "Stapelfenster: Fehler- und Warnfarben auch in der Zeile der geladenen Rechnung sichtbar (keine Systemmarkierung mehr, geladene Rechnung an > und Fettschrift erkennbar); Hinweis unter der Liste größer, Fehler in Rot, sonst Orange")
    c.Add Array("1.48.5", "15.12.2026", "Korrektur", "Stapelfenster: Beleg ohne Rechnungsnummer zeigt in der Spalte RE-Nr nach dem Einlesen nichts mehr statt des Dateinamens")
    c.Add Array("1.48.4", "15.12.2026", "Korrektur", "Prüfen sucht bei Gutschriften (TXT2E) den Händler im Blatt Empfaenger erneut, wenn die Kundennummer noch fehlt")
    c.Add Array("1.48.3", "15.12.2026", "Korrektur", "Gutschrift (Typ 389, TXT2E): Kundennummer des Händlers als Verkäuferkennung BT-29 (BR-CO-26)")
    c.Add Array("1.48.2", "15.12.2026", "Korrektur", "Prüfen bleibt frei, wenn eine Rechnung eingelesen ist, aber die Rechnungsnummer fehlt (Nummer von Hand eintragen, dann Prüfen)")
    c.Add Array("1.48.1", "15.12.2026", "Korrektur", "Stapelfenster: Stapel aus einer einzelnen Datei zeigt deren Namen; Zeile wird auch ohne Rechnungsnummer nachgeführt (gemeinsamer Teil für TXT2E-Gutschriften)")
    c.Add Array("1.48.0", "15.12.2026", "Neue Funktion", "Gemeinsamer Teil: Blätter Empfaenger, Pfandartikel und Zahlungskonditionen werden sortiert aus der Datenbank geladen. Neue Einstellungen Empfänger sortieren nach (Standard Kundennummer, reine Ziffern als Zahl; Name = Name, dann Kundennummer; Eingabe = wie bisher) und Pfandartikel sortieren nach (Standard Leergutnummer; Bezeichnung; Eingabe) und Zahlungskonditionen sortieren nach (Standard Zahlungsziel, dann Bezeichnung; Bezeichnung; Eingabe). Die Zeilen legt das Programm beim Start selbst im Blatt Einstellungen und im Backend an")
    c.Add Array("1.47.2", "15.12.2026", "Korrektur", "Gemeinsamer Teil: Prüfung der Gutschrift (Typ 389, TXT2E) meldet fehlende Kundennummer des Händlers als Fehler")
    c.Add Array("1.47.1", "15.12.2026", "Korrektur", "Gutschrift ohne Kunden-IBAN im Blatt Empfaenger: Zahlungsart Verrechnung (97) mit Hinweis, nur Info statt Warnung (Händler, die Gutschriften mit Rechnungen der Brauerei verrechnen)")
    c.Add Array("1.47.0", "15.12.2026", "Neue Funktion", "Gemeinsamer Teil für Gutschriften nach § 14 Abs. 2 Satz 2 UStG (Typ 389, Abrechnung durch die Brauerei als Leistungsempfängerin, in TXT2E): Rollentausch Verkäufer/Käufer in der E-Rechnung, neue Spalte Steuernummer im Blatt Empfaenger (Backend-Schema 8, legt das Programm selbst an), Feld Leistungszeitraum (BT-73/74), eigener Mailtext für Gutschriften. Normale Rechnungen bleiben unverändert")
    c.Add Array("1.46.4", "15.12.2026", "Änderung", "Fiedler-Antworten 15.12.: Zusatz einer Nachlasszeile (z. B. Vergütungssortiment bei Selbstabholer) erscheint auch im PDF nicht mehr; Treber-Positionen mit Einheit Tonne (TNE) statt Stück")
    c.Add Array("1.46.3", "15.12.2026", "Änderung", "Fehlende Kunden-IBAN bei Lastschrift ist jetzt standardmäßig nur eine Info (E-Rechnung bleibt gültig). Einstellung Kunden-IBAN bei Lastschrift = Warnung macht wieder eine Warnung daraus")
    c.Add Array("1.46.2", "15.12.2026", "Neue Funktion", "Einstellung Kunden-IBAN bei Lastschrift: Info stuft die Meldung 'IBAN des Kunden fehlt' von Warnung auf Info herab (z. B. Einzug über eigenes System), leer = Warnung")
    c.Add Array("1.46.1", "15.12.2026", "Fehlerbehebung", "Rechnung mit früher erzeugter E-Rechnung: Feld Ausgabedatei (Blatt Rechnung) zeigt deren Pfad aus dem Verarbeitungsprotokoll, wenn die Datei vorhanden ist")
    c.Add Array("1.46.0", "15.12.2026", "Neue Funktion", "Schaltflächen ohne sinnvolle Funktion sind grau (Start, Rechnung, Stapelfenster): Prüfen nur mit Rechnung, E-Rechnung erzeugen nicht bei Fehlern/internen Belegen/Barrechnung ohne Käufer, E-Rechnung anzeigen nur wenn vorhanden, E-Mail nur mit E-Rechnung (Barrechnung: Original-PDF); E-Mail auch mit früher erzeugter E-Rechnung")
    c.Add Array("1.45.1", "15.12.2026", "Fehlerbehebung", "Interne Belege (Kundennummern ohne E-Rechnung): Prüfen bricht nach den Rechnungsangaben ab, keine Fehler mehr wegen fehlender Positionen (0,00-Belege) oder Teilmengen (Barverkauf-Tagesbeleg)")
    c.Add Array("1.45.0", "14.12.2026", "Neue Funktion", "Blatt Lieferorte mit Anschriftspalten Straße, PLZ, Ort, Land (Code legt sie an, Backend Schema 7): beim Anlegen aus der Rechnung gefüllt, gepflegte Werte gelten für weitere Rechnungen; Lieferorte ohne PLZ werden immer angelegt, Prüfen warnt bei fehlender PLZ")
    c.Add Array("1.44.1", "14.12.2026", "Fehlerbehebung", "Anwenderhilfe und Installationsanleitung: Hinweis Kunden-IBAN bei SEPA-Lastschrift (kein Code geändert außer Versionsnummer)")
    c.Add Array("1.44.0", "14.12.2026", "Neue Funktion", "Neue Spalte Kunden-IBAN im Blatt Empfaenger (BT-91, wird automatisch angelegt, Backend Schema 6): bei SEPA-Lastschrift geht sie in die E-Rechnung, damit schreibt Smart Tools die Zahlungsart 59 (BG-16); Prüfen warnt, wenn sie bei einem Lastschrift-Kunden fehlt, und meldet einen Fehler bei ungültiger IBAN")
    c.Add Array("1.43.2", "14.12.2026", "Fehlerbehebung", "Lastschrift: Zahlungsart als Text (BT-82) übergeben, damit Smart Tools den Block Zahlungsanweisungen BG-16 mit Code 59 schreibt (fehlte bei Fiedler RE 2602571, Mustang BR-DE-1)")
    c.Add Array("1.43.1", "14.12.2026", "Fehlerbehebung", "Syntaxfehler in modParserXL (LieferortZeile, überzählige Klammer) behoben")
    c.Add Array("1.43.0", "14.12.2026", "Neue Funktion", "Fiedler Teil 2: Lieferort-Textzeilen mit GLN/ILN, PLZ und ohne Komma erkannt (Warenempfänger-GLN BT-71 aus dem Text); Transportkosten je Kasten (Menge x Satz) als Position; Zusatz wie Vergütungssortiment nicht mehr in der Positionsbezeichnung; Positionen mit Menge in Spalte Liter (Lauge, Treber) oder Flaschen (Glas-Bruch) ohne Warnung")
    c.Add Array("1.42.0", "14.12.2026", "Neue Funktion", "Fiedler 14.12.2026: neue Einstellung Kundennummern ohne E-Rechnung (z. B. 1-5; 10000) für interne Belege wie Abfüllung, Haustrunk, Vernichtung, Barverkauf-Tagesbeleg: keine E-Rechnung, keine E-Mail, im Stapel erledigt; Leitweg-ID öffentlicher Auftraggeber in Spalte ZR-Nummer wird erkannt, Prüfziffer geprüft und als Käuferreferenz BT-10 übergeben; XL2E: Auftragsnummer der Sofortrechnung (Spalte B) im Lieferschein-Freitext, SEPA-Basislastschrift nach n Tagen setzt Einzug n Tage nach Rechnungsdatum, interne Belege ohne Anschrift brechen nicht mehr ab")
    VersionenAelter c                       ' ab 1.41.0 abwärts: eigene Prozedur (64-KB-Grenze je Prozedur)
    Set Versionen = c
End Function

' Ältere Einträge der Versionshistorie. Eigene Prozedur, weil VBA eine Prozedur auf
' 64 KB begrenzt (tests/prozedur_groesse_test.py, ab PDF2E 1.64.11 / XL2E 1.56.10 / TXT2E 1.36.11).
Private Sub VersionenAelter(ByVal c As Collection)
    c.Add Array("1.41.0", "14.12.2026", "Neue Funktion", "G5 (Krug-Rückmeldung 14.12.2026): Käuferkennung ram:ID = Debitorennummer (Kundennummer) statt Käufer-GLN, da EN16931 nur eine Käuferkennung erlaubt; Skonto im G5-Format #SKONTO#TAGE=n#PROZENT=n.nn#BASISBETRAG=...# in BT-20 aus neuer Einstellung G5 Skonto (z. B. 14 Tage, 2 %), sofern die Rechnung keinen eigenen Skontotext hat; Prüfen warnt bei fehlender Kundennummer und fehlender oder unlesbarer Einstellung G5 Skonto")
    c.Add Array("1.40.0", "10.12.2026", "Neue Funktion", "REWE (e-documents@rewe-group.com): Betreff aus neuer Mailvorlage-Zeile Betreff REWE (Standard ZR-Buchungsbelege;{Kreditorennummer};, Einstellung REWE Kreditorennummer, zehnstellig), Dateiname der E-Rechnung beginnt mit Dokument_")
    c.Add Array("1.39.2", "10.12.2026", "Fehlerbehebung", "Stapelfenster: schon erzeugte Rechnungen zeigen Datum und Uhrzeit aus dem Verarbeitungsprotokoll statt früher; Hinweis nur, wenn an einem anderen Platz erzeugt")
    c.Add Array("1.39.1", "10.12.2026", "Fehlerbehebung", "Speicherfrage beim Schließen: läuft jetzt auch ohne zusätzliche Zeile in DieseArbeitsmappe; mit Zugriff auf das VBA-Projekt entscheidet nur die Code-Prüfsumme; bleibt die Frage, steht der Grund in der Statusleiste")
    c.Add Array("1.39.0", "10.12.2026", "Neue Funktion", "Sanduhr als Mauszeiger über Stapel- und Ablagefenster, solange eine Aktion läuft (Einlesen, Prüfen, E-Rechnung erzeugen, E-Mail)")
    c.Add Array("1.38.1", "10.12.2026", "Fehlerbehebung", "Nach dem automatischen Einfügen der Schaltfläche E-Rechnung anzeigen fragt Excel beim Schließen nach dem Speichern, damit sie erhalten bleibt")
    c.Add Array("1.38.0", "10.12.2026", "Neue Funktion", "Schaltfläche E-Rechnung anzeigen auf Start und Rechnung (vor E-Mail erstellen); ältere Mappen bekommen sie beim Start automatisch, die Schaltflächen darunter rücken nach unten")
    c.Add Array("1.37.0", "09.12.2026", "Neue Funktion", "Einzelne Datei ins Ablagefenster, während ein Stapel besteht: Rückfrage Ja = Stapel schließen und Datei einlesen, Nein = Datei einlesen und Stapel behalten, Abbrechen; abgelegte Datei steht im Protokoll")
    c.Add Array("1.36.1", "09.12.2026", "Fehlerbehebung", "Ablagefenster blinkt beim Einlesen und Erzeugen nicht mehr (wie Stapelfenster: während einer Aktion nicht aus- und einblenden)")
    c.Add Array("1.36.0", "09.12.2026", "Neue Funktion", "Stapelfenster: neue Schaltfläche E-Rechnung anzeigen (zwischen E-Rechnung erzeugen und E-Mail erstellen) öffnet die erzeugte E-Rechnung der markierten Zeile, auch früher erzeugte (Pfad aus dem Verarbeitungsprotokoll)")
    c.Add Array("1.35.0", "09.12.2026", "Neue Funktion", "Keine Meldung mehr nach E-Rechnung erzeugen (Dateiname in Statusleiste und Protokoll); Meldung nur mit neuer Einstellung Meldung nach E-Rechnung erzeugen = Ja. Testlauf (STUB) meldet sich weiterhin")
    c.Add Array("1.34.0", "09.12.2026", "Neue Funktion", "Stapelfenster ruhiger: bei neuem Stapel erscheint zuerst die Liste, die Zeilen werden dann nacheinander geprüft und sofort aktualisiert; während Einlesen, Prüfen, E-Rechnung erzeugen und E-Mail wird das Fenster nicht mehr aus- und eingeblendet (auch beim Klick auf eine andere Zeile)")
    c.Add Array("1.33.0", "09.12.2026", "Neue Funktion", "Keine Speicherfrage beim Schließen, wenn ein Backend eingetragen ist (Daten stehen in der Datenbank). Die Frage bleibt ohne Backend, nach einem Code-Import (Code-Stand seit Start geändert) und nach <Produkt>_Einrichten. Offener Stapel: Rückfrage, ob er für den nächsten Start gespeichert wird")
    c.Add Array("1.32.0", "09.12.2026", "Neue Funktion", "Stapelfenster wie in TXT2E: werden mehrere Excel-Dateien auf einmal ins Ablagefenster gezogen, öffnet sich das Stapelfenster mit einer Zeile je Datei (Prüfen, Erzeugen, E-Mail für alle). Fehler einer Datei stehen in ihrer Zeile, der Stapel läuft weiter; falsche Dateitypen und doppelte Dateien werden übersprungen. Höchstzahl über Einstellung „Stapel max. Dateien“ (leer = 50)")
    c.Add Array("1.31.0", "09.12.2026", "Neue Funktion", "Für Starter 1.3.0 (Update über das Internet, PR #26 zusammengeführt): Rückkehr zu einer Vorversion möglich, auch wenn eine neuere Version das Backend schon umgestellt hat (Systeminfo SchemaMinLesen, nur ergänzende Umstellungen gelten als verträglich); Makro VersionsdateiSchreiben (modEntwicklung) schreibt <Produkt>.version.txt für den Update-Ordner")
    c.Add Array("1.30.1", "09.12.2026", "Fehlerbehebung", "Rechnungshinweise standen bei mehrseitigen Rechnungen allein auf einer eigenen Seite: Seitenumbruch der BSI-Datei hinter dem Rechnungsende wird entfernt bzw. nicht mitgezählt")
    c.Add Array("1.30.0", "09.12.2026", "Neue Funktion", "Briefpapier als PDF wie in TXT2E: Einstellungen Briefpapier Seite 1 (PDF), Briefpapier Folgeseiten (PDF), qpdf-Pfad. Gesetzt = Rechnung ohne Vorlage über Microsoft Print to PDF, danach legt qpdf das Briefpapier darunter (Vorrang vor Briefpapier-Vorlage), Anschrift-Vorgabe dann 53 mm; Einrichtung prüfen testet PDFs und qpdf (gemeinsames Modul modBriefpapierPdf)")
    c.Add Array("1.29.1", "09.12.2026", "Verbesserung", "Gemeinsamer Kern: SEPA-Lastschrift: Prüfen schreibt eine Info ins Protokoll, dass die IBAN des Kunden (BT-91) nicht in der E-Rechnung steht (nach EN 16931 optional, nur XRechnung-Pflicht BR-DE-31); keine Warnung, nicht im Stapelfenster")
    c.Add Array("1.29.0", "07.12.2026", "Neue Funktion", "Fiedler: alle Lieferscheine mit Liefertag in die E-Rechnung, Hinweis ""Es bestehen Vereinbarungen ... Minderungen des Entgeltes"" als AAK-Freitext, Rechnungshinweise (Einstellung ""Rechnungshinweise"", z. B. Eigentumsvorbehalt und Leergut, **fett**) unter der Rechnung im PDF. Gemeinsamer Kern: SEPA-Lastschrift ohne Mandat auf der Rechnung: mit Einstellung Mandatsreferenz aus Kundennummer = Ja wird die Kundennummer Mandatsreferenz (BT-89), Einzugsdatum = Rechnungsdatum + Lastschrift Einzug nach (Tagen) (Vorgabe 5, längeres Zahlungsziel der Kondition hat Vorrang), Gläubiger-ID aus dem Blatt Brauerei; mehrere Lieferscheine (Feld f_Lieferscheine) als Freitext BT-22 mit Nummer und Datum; Prüfung meldet fehlende Gläubiger-ID mit Hinweis auf das Blatt Brauerei")
    c.Add Array("1.28.1", "07.12.2026", "Fehlerbehebung", "Vorgabe EDI: ""E-Mail erstellen"" legt nie einen Mailentwurf an, auch wenn die E-Rechnung mit ""Trotzdem erzeugen"" erstellt wurde")
    c.Add Array("1.28.0", "07.12.2026", "Neue Funktion", "Empfänger importieren (Makro XL2E_EmpfaengerImportieren): Excel-Liste mit Spaltenköpfen wie im Blatt Empfaenger (mind. Kundennr.) einlesen; neue Kunden werden angefügt, bei vorhandenen nur leere Felder gefüllt, abweichende Werte als Warnung im Protokoll, nichts überschrieben; bei Mehrplatz direkt im Backend")
    c.Add Array("1.27.1", "07.12.2026", "Fehlerbehebung", "Gemeinsamer Kern: Skonto-Angabe ""Zahlungsziel: 25 Tage 2 % Skonto"" auch ohne Komma erkannt")
    c.Add Array("1.27.0", "07.12.2026", "Neue Funktion", "Gemeinsamer Kern: Bestellnummer (BT-13) und Hinweis Entgeltminderung (AAK) als neue Felder, Vorgaben EDI und GUTSCHRIFT, Skonto-Zahlungsbedingung, Nullbelege mit 19 %")
    c.Add Array("1.25.1", "06.12.2026", "Fehlerbehebung", "Briefpapier-Vorlage in der Seitenlayout-Ansicht gespeichert: Die PDF-Mappe wird auf die Ansicht Normal umgeschaltet, keine Excel-Rückfrage zur Spaltenbreite")
    c.Add Array("1.25.0", "06.12.2026", "Neue Funktion", "Neue Einstellung „Rückfrage bei erzeugter Rechnung“ (leer/Nein = keine Rückfrage, nur Info im Protokoll; Ja = immer; Andere Plätze = nur wenn an einem anderen Rechner erzeugt). Gilt beim Einlesen und beim Überschreiben einer vorhandenen E-Rechnung")
    c.Add Array("1.24.6", "06.12.2026", "Verbesserung", "Rechnung schon erzeugt: Nach bestätigter Rückfrage beim Einlesen steht der Hinweis als Info im Protokoll statt als Warnung (die Daten sind unverändert, Prüfen zeigt OK)")
    c.Add Array("1.24.5", "06.12.2026", "Fehlerbehebung", "Nicht zugeordnete Zeilen: ein Prozentsatz (z. B. 'Zahlungsziel: 30 Tage, 4,45 % Skonto') gilt nicht mehr als Betrag, keine Warnung mehr dafür")
    c.Add Array("1.24.4", "06.12.2026", "Wartung", "Gemeinsamer Code mit TXT2E 1.2.2: Lage der Schaltflächen als eigene Funktion (SchaltflaechenBereich), Ablagefenster unverändert")
    c.Add Array("1.24.3", "06.12.2026", "Wartung", "Gemeinsamer Code mit TXT2E 1.2.0 (DieseArbeitsmappe ruft das Stapelfenster beim Blattwechsel auf, in XL2E ohne Wirkung)")
    c.Add Array("1.24.2", "06.12.2026", "Wartung", "Gemeinsamer Code mit TXT2E 1.1.0: nach Prüfen Aufruf für das Stapelfenster (in XL2E ohne Wirkung)")
    c.Add Array("1.24.1", "06.12.2026", "Fehlerbehebung", "Backend-Pfad: Steht dort nur ein Ordner, gilt <Ordner>\XL2E_Daten.accdb; fehlt die Endung, wird .accdb angehängt (Hinweis im Protokoll). Bisher legte Access die Datei mit Endung an und das Programm wollte danach den Ordner öffnen (Fehler 3051 beim Anlegen des Backends)")
    c.Add Array("1.24.0", "06.12.2026", "Wartung", "Gemeinsame Module aus PDF2E 1.33.0 (Kern für das neue Produkt TXT2E: Aufrufpunkte für das Stapelfenster, Ablage und Selbsttest für Dateien ohne Endung). Für XL2E keine Änderung im Ablauf")
    c.Add Array("1.23.0", "05.12.2026", "Neue Funktion", "Diagnose exportieren (Schaltfläche im Blatt Start, Makro XL2E_DiagnoseExportieren): Version, Excel, Rechner, Einrichtung, Einstellungen, Verweise, letzte Rechnung und Protokoll in eine Textdatei für den Betreuer. Selbsttest (Makro XL2E_Selbsttest): alle Rechnungen im Musterrechnungen-Ordner einlesen und prüfen, Vergleich mit Erwartung.csv. Einrichtung prüfen meldet Internet-Markierung (Mark of the Web), Backend-Sperre durch Access mit klarer Meldung")
    c.Add Array("1.22.0", "05.12.2026", "Funktion", "Briefpapier: mehrseitige BSI-Rechnungen behalten ihre Seiten (ÜBERTRAG), jede Seite wird passend verkleinert; auf Folgeseiten entfallen die wiederholte Anschrift und RECHNUNG. Ränder-Vorgabe 25;20;30;29")
    c.Add Array("1.21.1", "05.12.2026", "Fehlerbehebung", "Briefpapier: Anschrift beginnt am linken Textrand und 57 mm von oben (unter der Rücksendezeile), Euro-Spalte passt mit 3 % Reserve auf Seite 1")
    c.Add Array("1.21.0", "05.12.2026", "Funktion", "Briefpapier-Vorlage: Rechnung wird auf dem Briefpapier ausgerichtet (Ränder, Anschrift im Fensterbereich, Breite passend inkl. Euro-Spalte). Neue Einstellungen 'Briefpapier-Ränder (mm)' und 'Briefpapier-Anschrift ab (mm)' (leer = Vorgabe). Grafik der Folgeseiten wird genau auf A4 gesetzt, nicht mehr mit der Rechnung skaliert")
    c.Add Array("1.20.3", "05.12.2026", "Fehlerbehebung", "Briefpapier-Vorlage: Standardschrift der neuen Mappe wird an die BSI-Datei angeglichen (Arial 10), sonst waren alle Spalten breiter und die Euro-Spalte rutschte auf eine zweite Seite. Passt die Breite trotzdem nicht, wird auf eine Seite Breite verkleinert")
    c.Add Array("1.20.2", "05.12.2026", "Fehlerbehebung", "PDF ohne Briefpapier-Vorlage (Briefkopf als Text): mittlere Kopfzeile der BSI-Datei mit dem Blattnamen PA400_00 wird geleert")
    c.Add Array("1.20.1", "05.12.2026", "Fehlerbehebung", "Prüfen: Steht die Lastschrift im Rechnungstext (z. B. 'Betrag wird durch SEPA-Basislastschrift erhoben'), ist der Hinweis zur Lastschrift-Kondition nur noch Info statt Warnung. Warnung bleibt, wenn die Lastschrift nur aus der hinterlegten Kondition kommt")
    c.Add Array("1.20.0", "05.12.2026", "Neue Funktion", "Robustheit: Zeilen der Rechnung, die nicht zugeordnet werden konnten, werden nach dem Einlesen gezählt; enthält eine davon einen Betrag, wird sie als Warnung markiert und am Ende zusammengefasst. Der Prüfstatus zeigt die Anzahl der Warnungen seit dem Einlesen (OK - bereit zum Erzeugen (n Warnungen im Protokoll)). XL2E: Beträge in Leergut-, CO2- und Summenzeilen, die keiner Regel entsprechen, werden nicht mehr still übergangen")
    c.Add Array("1.19.0", "05.12.2026", "Neue Funktion", "Robustheit: Schaltflächen (Einlesen, Prüfen, E-Rechnung erzeugen, E-Mail erstellen, Einrichtung prüfen) laufen in einer Hülle. Ein zweiter Start während des Laufs (Doppelklick, Ablagefenster) wird mit Hinweis abgewiesen; nach einem unerwarteten Fehler wird Excel zurückgesetzt (Bildschirmaktualisierung, Ereignisse, Berechnung, Statusleiste) und es kommt eine Meldung statt des Debuggers. E-Rechnung wird zuerst als ~<Name>_in_Arbeit.pdf erzeugt und erst nach erfolgreicher Prüfung umbenannt; bei Abbruch bleibt keine halbfertige Datei unter dem richtigen Namen, eine fertige wird bei späteren Fehlern nicht mehr gelöscht")
    c.Add Array("1.18.0", "05.12.2026", "Neue Funktion", "Einrichtung prüfen: neue Schaltfläche im Blatt Start (wird bei älteren Mappen beim Start ergänzt) und Makro XL2E_EinrichtungPruefen. Prüft Ordner (erreichbar, beschreibbar), Backend und Access-Engine, fehlende VBA-Verweise, Smart-Tools-Lizenz, Outlook, Ablagefenster, Logos, Stammdaten, Briefpapier-Vorlage. Ergebnis im neuen Blatt Einrichtung mit Abhilfe je Zeile. Beim Start läuft die Prüfung still mit und meldet sich nur bei Fehlern (Einstellung Einrichtung beim Start prüfen, leer = Ja)")
    c.Add Array("1.17.0", "05.12.2026", "Neue Funktion", "Robuste Pfadprüfung in allen Datei- und Ordnerzugriffen: Ausgabeordner wird vor dem Erzeugen geprüft (fehlt: Rückfrage und Anlegen; Laufwerk/Netzwerkfreigabe nicht erreichbar, ungültiger Pfad oder keine Schreibrechte: eigene Meldung). Eingelesene Rechnung, Eingangsordner, Briefpapier-Vorlage (OK/Abbrechen), Backend, Sicherung, Smart-Tools-Ordner, E-Mail-Anhang und Doppelklick-Dateien werden geprüft; Pfade ohne Anführungszeichen und Backslash am Ende; unzulässige Zeichen im Dateinamen werden ersetzt; Meldungen zu Dateifehlern mit Klartext (Fehler 52, 53, 68, 70, 75, 76 usw.); Excel-Rechnung, die in Excel schon geöffnet ist, wird gemeldet")
    c.Add Array("1.16.9", "05.12.2026", "Fehlerbehebung", "Ausgabeordner mit Backslash am Ende ergab einen doppelten Backslash im Dateinamen, Excel meldete beim PDF-Export Das Dokument wurde nicht gespeichert")
    c.Add Array("1.16.8", "05.12.2026", "Fehlerbehebung", "E-Rechnung erzeugen: fehlt der Ausgabeordner, Rückfrage und Anlegen statt der Excel-Meldung Das Dokument wurde nicht gespeichert; Fehlermeldung des PDF-Exports nennt den Zielpfad")
    c.Add Array("1.16.7", "05.12.2026", "Fehlerbehebung", "Excel-Rechnung (Fiedler RE 2602572): Position mit Preis und Betrag direkt nach einem Block Leergutrückgabe wurde nicht gelesen")
    c.Add Array("1.16.6", "05.12.2026", "Neue Funktion", "Excel-Rechnung (Fiedler RE 2602571): CO2-Mietabrechnung als Position (Tage x Satz, Einheit Tag), zählt wie in PDF2E zum Warenwert; Nachlass mit Zusatz (Vergütungssortiment) auf Teil der Ware nur noch als Info")
    c.Add Array("1.16.5", "05.12.2026", "Fehlerbehebung", "Excel-Rechnung (Fiedler RE 2602562): mehrseitige Rechnung mit ÜBERTRAG (Folgeseite überspringt Anschrift und Kopf, Empfänger bleibt richtig), Rabattzeile ./. 2,00% Rabatt unter einer Position als Nachlass; neue Lastschrift-Kondition heißt SEPA-Lastschrift")
    c.Add Array("1.16.4", "05.12.2026", "Fehlerbehebung", "Excel-Rechnung (Fiedler RE 2602561): Positionen eines weiteren Lieferscheins nach einem Block Leergutrückgabe wurden nicht gelesen; Rückware (negativer Betrag) mit negativer Menge; Hinweis SEPA-Basislastschrift ergibt eine Zahlungskondition mit Lastschrift (Zahlungsart 59)")
    c.Add Array("1.16.3", "05.12.2026", "Neue Funktion", "Excel-Rechnung: Lieferort ohne Kennwort (Zeile wie GW 77 Eibenstock, Schneeberger Str. 13c unter WARENWERT) wird als Lieferort übernommen; Ort aus dem letzten Wort des Namens, PLZ steht nicht auf der Rechnung")
    c.Add Array("1.16.2", "05.12.2026", "Neue Funktion", "Excel-Rechnung (Fiedler RE 2602557): Skonto-/Nachlasszeile unter WARENWERT als Nachlass auf Belegebene, NETTOWERT als Warenwert für den Abgleich, Zahlungsfrist (Zahlbar innerhalb n Tagen / sofort / nach n Tagen fällig) ergibt die Zahlungskondition wie in PDF2E")
    c.Add Array("1.16.1", "05.12.2026", "Fehlerbehebung", "Excel-Rechnung (Fiedler RE 2602556): Steht Art-Nr direkt unter der Zeile mit Kundennummer/Rechnungsnummer, wurden keine Positionen gelesen; die erste Zeile des Leergutkontos fehlte immer. Gutschrift (G U T - S C H R I F T) und negativer Pfand in der Zwischensumme werden erkannt")
    c.Add Array("1.16.0", "05.12.2026", "Neue Funktion", "Ablagefenster wie in PDF2E: Excel-Rechnung (.xlsx, .xlsm, .xls) aus dem Explorer in das Fenster XL2E - Excel ablegen ziehen, dann einlesen und prüfen wie mit Excel einlesen. Braucht einmal den Verweis Microsoft Windows Common Controls 6.0 (SP6); abschaltbar mit Einstellung Excel-Ablagefeld = Nein. Diagnose: Makro XL2E_AblageDiagnose")
    c.Add Array("1.15.0", "05.12.2026", "Neu", "Auslieferungsmappe kundenneutral (keine Stammdaten), Starter 1.1.0 nimmt auch relative Pfade")
    c.Add Array("1.14.4", "05.12.2026", "Wartung", "Anwenderhilfe: Abschnitt Noch offen (Klärungen mit Kunden) entfernt")
    c.Add Array("1.14.3", "05.12.2026", "Wartung", "Anwenderhilfe: Einstellung E-Rechnung-Adapter (nur für Entwicklung und Test) nicht mehr aufgeführt")
    c.Add Array("1.14.2", "05.12.2026", "Wartung", "Anwenderhilfe: Getränke Ziegler gehört zur G5, Vorgaben G5 und ZR-Nummer werden über die Mitgliedsnummer automatisch gesetzt")
    c.Add Array("1.14.1", "05.12.2026", "Wartung", "Gemeinsamer Code wie PDF2E 1.26.1 (Gläubiger-ID von der Rechnung ins Blatt Brauerei)")
    c.Add Array("1.14.0", "05.12.2026", "Neue Funktion", "Gemeinsamer Code aus PDF2E 1.26.0: Zahlungskondition mit 'Lastschrift' ergibt Zahlungsart 59 (SEPA-Lastschrift) statt 58 (Überweisung), Gläubiger-ID optional aus Blatt Brauerei; Warnung bei Lastschrift ohne Mandat")
    c.Add Array("1.13.0", "04.12.2026", "Neue Funktion", "Gemeinsamer Code aus PDF2E 1.25.0: Warnung bei fehlendem Leistungsdatum für G5-Kunden; Mitgliedsnummer aus der Anschrift (Mitgl. Nr: ...) als ZR-Nummer ins Blatt Empfaenger, nicht mehr im Käufernamen; bei G5-Nummer und leerer Spalte Vorgaben wird G5 gesetzt")
    c.Add Array("1.12.3", "04.12.2026", "Fehlerbehebung", "G5: Lieferantennummer (BT-29, ram:ID) wird vor der GLN angelegt. Vorher lag ram:ID hinter ram:GlobalID, die Smart-Tools-Prüfung meldete einen xsd-Schema-Fehler bei SellerTradeParty und erzeugte keine Datei")
    c.Add Array("1.12.2", "03.12.2026", "Fehlerbehebung", "E-Mail erstellen: auch eine ungültige E-Mail-Adresse gilt als fehlend (Meldung mit Rückfrage)")
    c.Add Array("1.12.1", "03.12.2026", "Wartung", "Gemeinsamer Code wie PDF2E 1.24.1, in XL2E ohne Wirkung")
    c.Add Array("1.12.0", "03.12.2026", "Neue Funktion", "E-Mail erstellen: fehlt die E-Mail-Adresse, Hinweis und Rückfrage, ob der Entwurf trotzdem erstellt wird; leere Angaben wie 'Lieferung an:' entfallen im Mailtext")
    c.Add Array("1.11.2", "03.12.2026", "Wartung", "Gemeinsamer Code wie PDF2E 1.23.6, in XL2E ohne Wirkung")
    c.Add Array("1.11.1", "03.12.2026", "Wartung", "Gemeinsamer Code wie PDF2E 1.23.3, in XL2E ohne Wirkung")
    c.Add Array("1.11.0", "03.12.2026", "Wartung", "Gemeinsamer Code wie PDF2E 1.23.0 (Aufrufe des PDF2E-Ablagefensters, in XL2E ohne Wirkung)")
    c.Add Array("1.10.1", "03.12.2026", "Wartung", "Gemeinsamer Code wie PDF2E 1.22.1, in XL2E ohne Wirkung")
    c.Add Array("1.10.0", "03.12.2026", "Wartung", "Gemeinsamer Code wie PDF2E 1.22.0 (Kleinbetrag ohne Käufer gilt nur für PDF-Quellen, in XL2E ohne Wirkung). Sonst unverändert.")
    c.Add Array("1.9.1", "03.12.2026", "Fehlerbehebung", "USt-IdNr. des Empfängers von der Rechnung ins Blatt Empfaenger übernommen, wenn sie dort fehlt (Warnung bei Abweichung)")
    c.Add Array("1.9.0", "03.12.2026", "Neue Funktion", "Doppelklick auf Quelldatei oder Ausgabedatei im Blatt Rechnung öffnet die Datei")
    c.Add Array("1.8.4", "03.12.2026", "Fehlerbehebung", "Gemeinsamer Rahmen wie PDF2E 1.20.0 (Aufruf des PDF2E-Ablagefelds; in XL2E ohne Wirkung). Sonst unverändert.")
    c.Add Array("1.8.3", "03.12.2026", "Fehlerbehebung", "Gemeinsamer Adapter wie PDF2E 1.18.0: Einheit DAY (Tag) bekannt. Sonst unverändert.")
    c.Add Array("1.8.2", "30.11.2026", "Dokumentation", "Anwenderhilfe wie PDF2E 1.16.2. Programm unverändert.")
    c.Add Array("1.8.1", "30.11.2026", "Dokumentation", "Anwenderhilfe als PDF (Anwenderhilfe_XL2E_<Version>.pdf im ZIP), wie PDF2E 1.16.1. Programm unverändert.")
    c.Add Array("1.8.0", "30.11.2026", "Neue Funktion", "Wie PDF2E 1.16.0 (gemeinsame Module): Käufer-GLN aus Spalte Käufer-GLN im Blatt Empfaenger (BT-46), Adresszusatz BT-51, Name des Warenempfängers aus dem Blatt Lieferorte, Warnung bei GLN-Kunden ohne Käufer-GLN; Backend Schema-Version 5")
    c.Add Array("1.7.0", "27.11.2026", "Neue Funktion", "Briefpapier als Excel-Vorlage: neue Einstellung Briefpapier-Vorlage (Pfad zu einer .xltx mit dem Briefpapier als Kopfzeilen-Grafik, erste Seite und Folgeseiten verschieden). Ist sie gesetzt, entsteht das PDF aus einer neuen Mappe nach dieser Vorlage mit dem Inhalt der BSI-Rechnung; ohne Vorlage wie bisher Briefkopf als Text. Fehlt die Datei, Warnung im Protokoll und Briefkopf als Text")
    c.Add Array("1.6.7", "27.11.2026", "Fehlerbehebung", "Wie PDF2E 1.15.2: vorhandene E-Rechnung wird vor dem Überschreiben umbenannt und dann gelöscht, damit eine noch offene alte Datei den Namen nicht blockiert")
    c.Add Array("1.6.6", "27.11.2026", "Fehlerbehebung", "Wie PDF2E 1.15.1: E-Rechnung verschwand auf dem Netzlaufwerk (Krug, F:): die PDF/A-Korrektur schrieb eine Hilfsdatei, löschte das Original und benannte um; hielt ein anderes Programm (Virenscanner, Explorer-Vorschau) die Datei offen, scheiterte das Umbenennen (Fehler 75) und beide Dateien waren weg. Jetzt wird direkt in die Datei geschrieben, ohne Löschen und Umbenennen, mit Wiederholung bei Sperre. Kontrolle, dass die Datei nach dem Speichern noch da ist; Überschreiben wartet, bis die alte Datei wirklich gelöscht ist; verständliche Meldung statt Laufzeitfehler bei gesperrter Datei")
    c.Add Array("1.6.1", "26.11.2026", "Fehlerbehebung", "Wie PDF2E 1.14.1: Kompilierfehler in modPdfA (Variable mId verdeckte die VBA-Funktion Mid)")
    c.Add Array("1.6.0", "26.11.2026", "Neue Funktion", "Gemeinsame Module aus PDF2E 1.14.0: PDF/A-Korrektur nach dem Speichern (neues Modul modPdfA: Überdrucken-Modus 0, CMYK-Farbprofil als DefaultCMYK, abschaltbar mit Einstellung PDF/A-Korrektur = Nein); Registerangaben der Brauerei (Sitz, Handelsregister, Geschäftsführer) als Freitext mit Code REG (BT-22)")
    c.Add Array("1.5.0", "26.11.2026", "Neue Funktion", "Gemeinsame Module aus PDF2E 1.13.0: Warenempfänger-GLN zusätzlich als Standard je Kunde (neue Spalte Warenempfänger-GLN im Blatt Empfaenger), Vorrang hat die GLN im Blatt Lieferorte; GLN nur bei Kunden, die sie verlangen (Vorgaben GLN, REWE, EDEKA oder Warenempfänger-GLN gepflegt): nur für sie werden Lieferorte angelegt und GLN-Hinweise gemeldet; Backend Schema-Version 4")
    c.Add Array("1.4.0", "26.11.2026", "Neue Funktion", "Gemeinsame Module aus PDF2E 1.12.0: Warenempfänger-GLN je Lieferort: neues Blatt Lieferorte (wird beim Einlesen automatisch gefüllt, GLN einmal eintragen, Prüfen übernimmt sie auch nachträglich), Lieferort-GLN als BT-71; Hinweis bei fehlender Lieferort-GLN und fehlender eigener GLN der Brauerei (BT-29, Blatt Brauerei); Backend Schema-Version 3. (Nummer 1.3.0 übersprungen: ein am 26.11. kurz bereitgestelltes ZIP 1.3.0 beruhte auf einem veralteten Stand und wurde zurückgezogen.)")
    c.Add Array("1.2.3", "25.11.2026", "Fehlerbehebung", "Gemeinsame Module aus PDF2E 1.11.7: Prüfung übernimmt Angaben, die nach dem Einlesen im Blatt Empfaenger nachgetragen wurden (USt-IdNr., E-Mail, Konto, Kondition), in leere Felder des Blatts Rechnung; bisher war neues Einlesen nötig")
    c.Add Array("1.2.2", "25.11.2026", "Fehlerbehebung", "Gemeinsame Module aus PDF2E 1.11.1: Einlesen nach Import neuer Module ohne Neustart der Mappe brach mit „Element in dieser Auflistung nicht gefunden“ ab (Backend noch auf altem Schema, Spalte ZRNummer fehlte). Schema-Prüfung/Migration und neue Einstellungen jetzt auch vor jedem Laden der Stammdaten")
    c.Add Array("1.2.1", "25.11.2026", "Fehlerbehebung", "Gemeinsame Module aus PDF2E 1.11.0: Feld Rundungsbetrag (BT-114), Zahlbetrag in E-Mail und Verarbeitungsprotokoll (Rechnungsbetrag dort bisher ohne Cent)")
    c.Add Array("1.2.0", "25.11.2026", "Neue Funktion", "Gemeinsame Module aus PDF2E 1.10.0: G5-Zentralregulierung (SGH Service): Vorgabe G5 je Empfänger, ZR-Nummer des Händlers als Käuferreferenz (BT-10, neue Spalte ZR-Nummer im Blatt Empfaenger), G5-Lieferantennummer der Brauerei als Verkäuferkennung (BT-29, Einstellung G5 Lieferantennummer), E-Mail an die zentrale Adresse (Einstellung G5 E-Mail), Prüfung beider Nummern; Backend Schema-Version 2")
    c.Add Array("1.1.7", "23.11.2026", "Wartung", "Gemeinsame Module aus PDF2E 1.9.0 (USt-Kategorie K mit Befreiungsgrund, weitere Ländercodes, Prüfung innergemeinschaftliche Lieferung)")
    c.Add Array("1.1.6", "23.11.2026", "Fehlerbehebung", "Kompilierfehler: Konstante UST_PRAEFIXE in modHilfen in den Deklarationsteil verschoben (wie PDF2E 1.8.3)")
    c.Add Array("1.1.5", "23.11.2026", "Fehlerbehebung", "Wie PDF2E 1.8.2: Kundenname in der Spalte USt-IdNr. wird erkannt und geleert; Prüfung der Feldnamen im Blatt Rechnung")
    c.Add Array("1.1.4", "23.11.2026", "Fehlerbehebung", "USt-IdNr. wird bereinigt und auf Länderkennzeichen geprüft (wie PDF2E 1.8.1), auch bei der Eingabe im Blatt Empfaenger")
    c.Add Array("1.1.3", "23.11.2026", "Wartung", "Gemeinsame Module aus PDF2E 1.8.0 (SEPA-Lastschrift, Nachlass auf Belegebene); für XL2E keine Änderung im Ablauf")
    c.Add Array("1.1.2", "19.11.2026", "Fehlerbehebung", "Blatt Versionshistorie wird beim Start aus dem Programm nachgeführt (wie PDF2E 1.7.2)")
    c.Add Array("1.1.1", "19.11.2026", "Fehlerbehebung", "Speichern geänderter Zeilen (wie PDF2E 1.7.1)")
    c.Add Array("1.1.0", "19.11.2026", "Neue Funktion", "Mehrplatzbetrieb wie PDF2E 1.7.0 (gemeinsame Module, in XL2E noch nicht getestet)")
    c.Add Array("1.0.0", "17.11.2026", "Erstversion", "BSI-Excel-Rechnung (Blatt PA400_00) einlesen, PDF mit Briefkopf aus den Stammdaten, ZUGFeRD EN16931 mit Smart Tools, Fassbier je hl, Pfand getrennt, Sammelkundennummern; gemeinsamer Kern mit PDF2E 1.6.0")
End Sub

'------------------------------------------------------------------------------
' Neuerungen für Anwender (Fenster nach einem Update, modNeuerungen). Je Version
' ein kurzer Satz ohne Fachbegriffe aus der Programmierung; "" = nur intern,
' erscheint nicht. Jede neue Version in Versionen braucht hier eine Zeile
' (tests/neuerungen_test.py). Ältere Versionen fehlen bewusst: das Fenster
' verweist dafür auf das Blatt Versionshistorie.
'------------------------------------------------------------------------------
Public Function Neuerungen() As Collection
    Dim c As New Collection
    c.Add Array("1.57.2", "Sind im Stapelfenster schon erzeugte Rechnungen markiert, fragt 'E-Rechnung erzeugen' jetzt, ob sie erneut erzeugt werden sollen, statt sie auszulassen.")
    c.Add Array("1.57.1", "Im Stapelfenster markiert Umschalt+Klick jetzt zuverlässig ab der zuletzt angeklickten Rechnung, nicht mehr manchmal ab der ersten Zeile.")
    c.Add Array("1.57.0", "Im Stapelfenster lassen sich mit Strg+Klick oder Umschalt+Klick mehrere Rechnungen markieren. 'Prüfen' prüft dann alle markierten, 'E-Rechnung erzeugen' erzeugt nach einer Rückfrage die E-Rechnungen für alle markierten, bei denen das möglich ist. Am Ende kommt eine Übersicht.")
    c.Add Array("1.56.18", "Steht auf einer Rechnung eine Postleitzahl mit nur vier Ziffern (z. B. '9212 Limbach' ohne führende Null), liest das Programm die Anschrift trotzdem ein und weist mit einer Warnung darauf hin. Die Postleitzahl bitte im Kundenstamm der Warenwirtschaft berichtigen.")
    c.Add Array("1.56.17", "Die Spaltenbreiten in den Blättern (z. B. Empfaenger, Einstellungen, Bankkonten) bleiben jetzt auch beim Wechsel zwischen den Blättern erhalten.")
    c.Add Array("1.56.16", "Geänderte Spaltenbreiten in den Blättern (z. B. Empfaenger) merkt sich das Programm jetzt je PC und Windows-Benutzer. Sie bleiben nach dem Schließen und nach einem Update erhalten.")
    c.Add Array("1.56.15", "Während alle Rechnungen eines Stapels geprüft werden, lassen sich Stapel- und Ablagefenster schon verschieben und in der Größe ändern. Excel selbst ist dabei kurz gesperrt, bis die Prüfung fertig ist.")
    c.Add Array("1.56.14", "Beim Programmstart kommt die Meldung 'Nicht genügend Speicher' nicht mehr.")
    c.Add Array("1.56.13", "Technische Spur, um eine Meldung beim Programmstart einzugrenzen. Für die Bedienung ändert sich nichts.")
    c.Add Array("1.56.12", "Beim Programmstart erscheinen Ablage- und Stapelfenster erst, wenn die Prüfung der Einrichtung fertig ist. Das soll die Meldung 'Nicht genügend Speicher' verhindern.")
    c.Add Array("1.56.11", "Ablage- und Stapelfenster merken sich ihre Lage jetzt je Bildschirm genau und sofort beim Verschieben. Einmal neu anordnen, dann bleibt die Lage.")
    c.Add Array("1.56.10", "Technische Vorsorge, damit das Programm auch mit weiteren Versionen sicher startet. Für die Bedienung ändert sich nichts.")
    c.Add Array("1.56.9", "Ablage- und Stapelfenster behalten ihre Lage und Größe jetzt auch nach einem Update.")
    c.Add Array("1.56.8", "Das Fenster mit den Neuerungen nach einem Update lässt sich jetzt größer ziehen, an der rechten oder unteren Kante oder an der Ecke. Der Text passt sich an, so ist er bei vielen Neuerungen besser zu lesen.")
    c.Add Array("1.56.7", "Im Stapelfenster lässt sich die Liste sortieren: einfach auf eine Spaltenüberschrift klicken, z. B. Name oder Betrag. Ein zweiter Klick dreht die Reihenfolge um. „Nächste Rechnung“ geht dann in dieser Reihenfolge weiter.")
    c.Add Array("1.56.6", "Beim Arbeiten mit dem Excel-Filter in den Stammdaten bleibt die Anzeige jetzt immer richtig, und eine verrutschte Zeile kann nicht mehr gespeichert werden.")
    c.Add Array("1.56.5", "Wer in den Stammdaten-Blättern (z. B. Empfaenger) mit dem Excel-Filter arbeitet, kann dabei keine anderen Einträge mehr versehentlich überschreiben. Neue Empfänger werden auch bei gesetztem Filter richtig unten angefügt, und der Filter bleibt nach dem Neuladen stimmig.")
    c.Add Array("1.56.4", "Im Blatt Empfaenger heißen die Spalten jetzt immer verständlich „Kunden-IBAN“, „Steuernummer“ und „E-Mail Gutschrift“ statt mit Kürzeln wie KIBAN oder StNr.")
    c.Add Array("1.56.3", "Einrichtung prüfen zeigt das Standard-Bankkonto und die Standard-Zahlungskondition jetzt auch direkt nach einem Update richtig an.")
    c.Add Array("1.56.2", "Im Fenster Neuerungen und im Blatt Versionshistorie steht bei neuen Versionen zusätzlich die Uhrzeit.")
    c.Add Array("1.56.1", "Im Fenster Neuerungen stehen die Änderungen jetzt nach Version und Datum gegliedert.")
    c.Add Array("1.56.0", "Nach einem Update zeigt das Programm einmal dieses Fenster mit den Neuerungen seit Ihrer bisherigen Version.")
    c.Add Array("1.55.11", "Sammelkunden im Stapel ohne wiederholte Meldung 'Die Änderung wurde NICHT gespeichert'. Lieferorte mit mehrzeiligem Namen, Leergut-Konten ohne Saldo-Spalten und Belege ohne Betrag werden richtig gelesen.")
    c.Add Array("1.55.10", "Zahlungsziele wie 'Monatsrechnung 30 Tage, 3 % Skonto' werden jetzt mit dem Skonto richtig erkannt.")
    c.Add Array("1.55.9", "Gibt es im Blatt 'Bankkonten' nur ein Konto, gilt es automatisch als Standard, auch ohne x.")
    c.Add Array("1.55.8", "Das Briefpapier wird nicht mehr vom Virenschutz (z. B. Malwarebytes) blockiert.")
    c.Add Array("1.55.7", "")
    c.Add Array("1.55.6", "Updates können jetzt sicher über das Internet kommen. Der Betreuer muss dafür nicht mehr per Fernwartung kopieren.")
    c.Add Array("1.55.5", "")
    c.Add Array("1.55.4", "")
    c.Add Array("1.55.3", "Pfade mit unsichtbaren Zeichen am Anfang (z. B. beim Kopieren mitgekommen) werden jetzt richtig erkannt.")
    c.Add Array("1.55.2", "Das Ablagefenster überdeckt auf kleineren Bildschirmen nicht mehr die Schaltflächen.")
    c.Add Array("1.55.1", "Das Stapelfenster steht nach dem Wechsel auf einen anderen Bildschirm wieder an der richtigen Stelle.")
    c.Add Array("1.55.0", "Ablage- und Stapelfenster wandern mit, wenn Sie das Excel-Fenster verschieben, und verschwinden mit Excel beim Minimieren.")
    c.Add Array("1.54.0", "Neue Einstellung 'Pfand-Artikelnummer Basis': Pfandpositionen bekommen in der E-Rechnung die lange BSI-Artikelnummer (z. B. für REWE).")
    c.Add Array("1.53.9", "Belege ohne Betrag (z. B. nur Leihgeräte zurück) führen nicht mehr zu Fehlern.")
    c.Add Array("1.53.8", "Sammelkunden: Beim Prüfen eines Stapels kommt die Meldung 'Die Änderung wurde NICHT gespeichert' nicht mehr bei jeder Rechnung.")
    c.Add Array("1.53.7", "Die Dateiauswahl beim Einlesen öffnet den Ordner der zuletzt gewählten Datei. Fehlt das Ablagefenster unter Microsoft 365, nennt 'Einrichtung prüfen' Grund und Abhilfe.")
    c.Add Array("1.53.5", "Falsche Eingaben, Dateien oder Einstellungen führen nicht mehr zu Fehlerfenstern von Excel, sondern zu einer verständlichen Meldung. 'Einrichtung prüfen' zeigt ungültige Einstellungen. Rechnungen mit Treber in Tonnen lassen sich wieder erzeugen.")
    c.Add Array("1.53.4", "Beim E-Mail-Erstellen erscheint nicht mehr der Hinweis, man solle keine Zeilen löschen oder einfügen.")
    c.Add Array("1.53.3", "'E-Rechnung anzeigen' und 'E-Mail erstellen' sind nur noch aktiv, wenn die E-Rechnung als Datei wirklich vorhanden ist.")
    c.Add Array("1.53.2", "Stapelfenster: Ein Klick in die Liste lädt die Rechnung, die Schaltfläche 'Ausgewählte laden' entfällt.")
    c.Add Array("1.53.1", "Stapelfenster: Erledigte Rechnungen lassen sich nicht mehr zurückstellen.")
    c.Add Array("1.53.0", "Stapelfenster: Eine einzelne neue Datei wird an den offenen Stapel angehängt. Neue Schaltfläche 'Stapel leeren'.")
    c.Add Array("1.52.3", "")
    c.Add Array("1.52.2", "Excel lässt sich wieder normal schließen, die Fenster blinken dabei nicht mehr.")
    c.Add Array("1.52.1", "Stapelfenster: Grau markiert ist immer die gerade geladene Rechnung.")
    c.Add Array("1.52.0", "Ablage- und Stapelfenster lassen sich mit der Maus in der Größe ändern und merken sich Größe und Lage.")
    c.Add Array("1.51.0", "Eine Excel-Datei mit mehreren Rechnungen wird automatisch aufgeteilt, alle Rechnungen erscheinen im Stapelfenster.")
    c.Add Array("1.50.2", "Die letzte Spalte der Rechnung rutscht im PDF nicht mehr auf eine eigene Seite.")
    c.Add Array("1.50.1", "Stapelfenster: Die Auswahl springt nach einem Klick auf eine Schaltfläche nicht mehr auf die erste Rechnung.")
    c.Add Array("1.50.0", "Neue Spalte 'E-Mail Gutschrift' im Blatt Empfaenger: Gutschriften können an eine eigene Adresse gehen.")
    c.Add Array("1.49.5", "")
    c.Add Array("1.49.4", "")
    c.Add Array("1.49.3", "")
    c.Add Array("1.49.2", "")
    c.Add Array("1.49.1", "")
    c.Add Array("1.49.0", "Das Blatt Einstellungen ist alphabetisch sortiert.")
    c.Add Array("1.48.7", "Neue Einstellungen erscheinen automatisch im Blatt Einstellungen, mit Hinweis, wofür sie da sind.")
    c.Add Array("1.48.6", "Stapelfenster: Fehler- und Warnfarben sind auch in der Zeile der geladenen Rechnung zu sehen.")
    c.Add Array("1.48.5", "")
    c.Add Array("1.48.4", "")
    c.Add Array("1.48.3", "")
    c.Add Array("1.48.2", "Fehlt die Rechnungsnummer, können Sie sie von Hand eintragen und dann prüfen.")
    c.Add Array("1.48.1", "")
    c.Add Array("1.48.0", "Die Blätter Empfaenger, Pfandartikel und Zahlungskonditionen sind sortiert (z. B. nach Kundennummer). Die Sortierung lässt sich einstellen.")
    Set Neuerungen = c
End Function

' Vorlage in der Seitenlayout-Ansicht gespeichert: Excel fragt sonst beim Setzen
' breiter Spalten "Die von Ihnen ausgewählte Spaltenbreite ist breiter als eine
' Seite ..." (Frank 06.12.2026). Für den Export reicht die Ansicht Normal.
Private Sub NormalAnsicht(ByVal wb As Workbook)
    On Error Resume Next
    wb.Windows(1).View = xlNormalView
End Sub
