Attribute VB_Name = "modProdukt"
'==============================================================================
' TXT2E - Produktangaben und Datenquelle (Druckdateien der BSI-Software, "Spool")
'
' Gegenstücke: src/pdf2e/modProdukt.bas (PDF), src/xl2e/modProdukt.bas (Excel).
' Der gemeinsame Code ruft nur die hier definierten Konstanten und Prozeduren auf.
'
' Quelle ist die Spool-Datei, die die BSI-Software statt auf den Nadeldrucker in
' eine Datei schreibt (z. B. L400_261127_09141191, ohne Dateiendung), mit beliebig
' vielen Rechnungen. modSpool teilt sie in eine Textdatei je Rechnung auf:
' - eine Rechnung: Ablauf wie bei PDF2E/XL2E (einlesen, prüfen, erzeugen, Mail)
' - mehrere: Stapelfenster (modStapel, frmStapel) mit allen Rechnungen; sie werden
'   vorab geprüft und danach einzeln nacheinander bearbeitet
' Gelesen wird mit modParserBSI (gemeinsam mit PDF2E, Layout Flaschen/Liter).
'
' Die Spool-Datei hat keinen Briefkopf (vorgedrucktes Papier). Das PDF entsteht
' aus dem Text der Rechnung in einer neuen Mappe, das Briefpapier kommt (in
' dieser Reihenfolge) aus:
' 1. Briefpapier als PDF (ab 1.10.0, Einstellungen "Briefpapier Seite 1 (PDF)"
'    und "Briefpapier Folgeseiten (PDF)"): Excel erzeugt nur den Text, qpdf.exe
'    legt das Briefpapier-PDF darunter. Lage unabhängig von Drucker, Excel-
'    Version und Bildschirmskalierung.
' 2. Briefpapier-Vorlage (.xltx, Kopfzeilen-Grafik "Erste Seite anders")
' 3. Briefkopf als Text aus den Stammdaten
'
' Zweite Quelle (ab 1.27.0, modGutschrift): Gutschriften der Treueaktion, die der
' Anwender in Excel als Text (Tabstopp-getrennt) speichert. Sie werden an ihrem
' Aufbau erkannt und als Gutschrift nach § 14 Abs. 2 Satz 2 UStG (Typ 389) gelesen.
'==============================================================================
Option Explicit

Public Const TOOL_NAME As String = "TXT2E"
Public Const TOOL_VERSION As String = "1.37.3"
Public Const TOOL_STAND As String = "30.12.2026"
Public Const TOOL_UNTERTITEL As String = "BSI-Druckdateien (Spool) als E-Rechnung (ZUGFeRD)"
Public Const QUELLE_SCHALTFLAECHE As String = "Spool einlesen"
' Ablagefenster (modAblage): Spool-Dateien haben meist keine Endung, "*" = jede Datei
Public Const ABLAGE_DATEIART As String = "Spool"
Public Const ABLAGE_ENDUNGEN As String = "*"
Public Const ABLAGE_EINSTELLUNG As String = "Spool-Ablagefeld"

' Schrift für den Rechnungstext im PDF (feste Zeichenbreite: 0,6 x Schriftgröße)
Private Const PDF_SCHRIFT As String = "Courier New"
Private Const ZEICHENBREITE As Double = 0.6
Private Const ZEICHEN_NORMAL As Long = 96      ' so viele Zeichen je Zeile in normaler Größe
Private Const ZEILENFAKTOR As Double = 1.12    ' Zeilenhöhe = Schriftgröße x Faktor
Private Const VERMERK_EINSTELLUNG As String = "Vermerk PDF per Mail ausblenden"

Public Sub TXT2E_Start()
    AnwendungStart
End Sub

Public Sub TXT2E_Einrichten()
    Einrichten
    StapelSchaltflaeche
End Sub

' Ablage- und Stapelfenster: gemerkte Position/Größe löschen (Alt+F8)
' Gemerkte Spaltenbreiten löschen (modSpalten), ab dem nächsten Start Standardbreiten
Public Sub TXT2E_SpaltenZuruecksetzen()
    SpaltenZuruecksetzen
End Sub

Public Sub TXT2E_FensterZuruecksetzen()
    FensterZuruecksetzen                    ' Ablage- und Stapelfenster wieder an die Standardposition (modFenster)
End Sub

' Ablagefenster fehlt? Prüft Einstellung, Registrierung, Verweis (modAblage)
Public Sub TXT2E_AblageDiagnose()
    AblageDiagnose
End Sub

Public Sub TXT2E_DiagnoseExportieren()
    DiagnoseExportieren
End Sub

' Neuerungen seit einer wählbaren Version anzeigen (wie nach einem Update)
Public Sub TXT2E_Neuerungen()
    NeuerungenSeitVersion
End Sub

Public Sub TXT2E_Selbsttest()
    Selbsttest
End Sub

Public Sub TXT2E_EmpfaengerImportieren()
    EmpfaengerImportieren
End Sub

Public Sub TXT2E_EinrichtungPruefen()
    EinrichtungPruefen
End Sub

' Stapelfenster wieder anzeigen (auch über die Schaltfläche "Stapel anzeigen")
Public Sub TXT2E_Stapel()
    StapelAnzeigen
End Sub

Public Sub TXT2E_Exportieren()
    Quellcode_Exportieren
End Sub

' Nach dem Start (modAnwendung.ProduktNachStart): Schaltfläche "Stapel anzeigen"
' ergänzen (ältere Mappen) und einen offenen Stapel wieder anzeigen
Public Sub ProduktStart()
    On Error Resume Next
    FensterLog "ProduktStart: Schaltfläche Stapel"
    StapelSchaltflaeche
    FensterLog "ProduktStart: Stapel nach Start"
    StapelNachStart
    FensterLog "ProduktStart: fertig"
End Sub

' Produktteil der Einrichtungsprüfung (Aufruf aus modEinrichtung)
Public Sub EinrichtungProdukt()
    Dim ordner As String
    EinrichtungBriefpapierPdf             ' Briefpapier als PDF und qpdf (modBriefpapierPdf)
    EinrichtungDatei "PDF-Ausgabe", "Briefpapier-Vorlage", False, "Briefpapier (Excel-Vorlage .xltx)"
    If Len(PfadEinstellung("Briefpapier-Vorlage")) = 0 And UCase$(EinstellungOderLeer("Briefkopf")) <> "NEIN" Then
        If Len(PfadEinstellung("Briefkopf-Logo")) > 0 Then EinrichtungDatei "PDF-Ausgabe", "Briefkopf-Logo", False, "Logo im Text-Briefkopf"
    End If
    ordner = SpoolArbeitsordner("Probe")
    ordner = Left$(ordner, InStrRev(ordner, "\") - 1)
    If OrdnerVorhanden(ordner) Or OrdnerAnlegen(ordner) Then
        EinrichtungZeile "Spool lesen", "Arbeitsordner", "OK", ordner, "Hier entsteht je Rechnung eine Textdatei (Quelldatei im Blatt Rechnung)."
    Else
        EinrichtungZeile "Spool lesen", "Arbeitsordner", "Fehler", ordner, "Ordner nicht anlegbar. Umgebungsvariable TEMP und Schreibrechte prüfen."
    End If
End Sub

' Dateiauswahl für "Spool einlesen". Reihenfolge: Rechnung aus dem Stapelfenster,
' Datei aus dem Ablagefenster, sonst Dateiauswahl. Eine Spool-Datei wird hier
' aufgeteilt; zurück kommt die Teildatei der Rechnung, die eingelesen wird
' (bei mehreren die erste offene, das Stapelfenster erscheint danach).
Public Function QuelleAuswaehlen() As String
    Dim ordner As String, pfad As String, einzeln As Collection
    pfad = StapelVorgabeHolen()
    If Len(pfad) > 0 Then QuelleAuswaehlen = pfad: Exit Function
    pfad = AblageVorgabeHolen()
    If Len(pfad) = 0 Then
        With Application.FileDialog(msoFileDialogFilePicker)
            .Title = "Spool-Datei der BSI-Software oder Gutschrift (Text) auswählen"
            .AllowMultiSelect = False
            .Filters.Clear
            .Filters.Add "Alle Dateien", "*.*"
            ordner = DateiauswahlStartordner()  ' zuletzt benutzter Ordner, sonst Eingangsordner (modHilfen, ab 1.61.8)
            If Len(ordner) > 0 Then .InitialFileName = ordner
            If .Show = -1 Then pfad = .SelectedItems(1)
            If Len(pfad) > 0 Then DateiauswahlOrdnerMerken pfad
        End With
    End If
    If Len(pfad) = 0 Then Exit Function
    If IstGutschriftText(pfad) Then                     ' Gutschrift (modGutschrift): ersetzt den Stapel (ab 1.28.2)
        Set einzeln = New Collection
        einzeln.Add PfadBereinigt(pfad)
        QuelleAuswaehlen = StapelAusDateien(einzeln, "")
        Exit Function
    End If
    If IstSpoolTeil(pfad) Then QuelleAuswaehlen = pfad: Exit Function
    QuelleAuswaehlen = StapelAusSpool(PfadBereinigt(pfad))
End Function

' Rechnung auslesen und in die Blätter "Rechnung" und "Positionen" schreiben.
' pfad ist normalerweise eine Teildatei (modSpool). Eine ganze Spool-Datei (z. B.
' im Selbsttest) wird aufgeteilt, gelesen wird dann ihre erste Rechnung.
Public Sub QuelleEinlesen(ByVal pfad As String)
    Dim text As String, teile As Collection
    If IstGutschriftText(pfad) Then GutschriftEinlesen pfad: Exit Sub      ' Gutschrift als Text (modGutschrift)
    If Not IstSpoolTeil(pfad) Then
        Set teile = SpoolAufteilen(pfad)
        If teile.Count = 0 Then Err.Raise vbObjectError + 72, , "In der Datei wurde keine BSI-Rechnung erkannt: " & pfad & vbLf & _
            "Erwartet wird die Druckdatei (Spool) der BSI-Software mit Kopf 'Kun-Nr. Rech-Nr. Datum'."
        If teile.Count > 1 Then Protokoll "Warnung", "Die Spool-Datei enthält " & teile.Count & " Rechnungen; eingelesen wird nur die erste. " & _
            "Alle Rechnungen: Schaltfläche '" & QUELLE_SCHALTFLAECHE & "' (Stapelfenster)."
        pfad = teile(1)
        Feld("f_Quelldatei").Value = pfad
    End If
    If Not DateiVorhanden(pfad) Then Err.Raise vbObjectError + 73, , "Textdatei der Rechnung nicht gefunden: " & pfad & vbLf & _
        "Bitte die Spool-Datei erneut einlesen."
    text = SpoolTeilLesen(pfad)
    If Not IstBSIFlaschenLiter(text) Then
        Protokoll "Warnung", "Spaltenkopf 'ARTNR BEZEICHNUNG ... FLASCHEN LITER' nicht gefunden. Bitte Positionen besonders prüfen."
    End If
    ParseBSI text, "STANDARD", RumpfAusLayout(text), True
    ZahlungszielLesen text
End Sub

' PDF der Rechnung: Text der Teildatei auf dem Briefpapier (Vorlage) oder mit
' Briefkopf aus den Stammdaten
Public Sub QuellPdfErstellen(ByVal quelle As String, ByVal ziel As String)
    Dim wbN As Workbook, ws As Worksheet, nr As Long, txt As String, vorlage As String, text As String
    Dim vorher As String, bp As Variant

    If IstGutschriftText(quelle) Then
        text = GutschriftDruckText(quelle)  ' Gutschrift als Text (modGutschrift)
    Else
        text = SpoolTeilLesen(quelle)
    End If
    bp = BriefpapierPdf()                   ' Array(qpdf, Seite 1, Folgeseiten) oder Empty
    Application.ScreenUpdating = False
    vorher = PdfDruckerSetzen()             ' gleiche Lage des Textes auf jedem PC
    On Error GoTo Fehler
    If Not IsEmpty(bp) Then
        Set wbN = Workbooks.Add(xlWBATWorksheet)     ' nur Text, Briefpapier kommt danach per qpdf
    Else
        vorlage = BriefpapierVorlage()
        If Len(vorlage) > 0 Then
            Set wbN = Workbooks.Add(Template:=vorlage)   ' neue Mappe mit dem Briefpapier der Vorlage
            NormalAnsicht wbN
        Else
            Set wbN = Workbooks.Add(xlWBATWorksheet)
        End If
    End If
    Set ws = wbN.Worksheets(1)
    TextSetzen ws, text, (Len(vorlage) > 0) Or Not IsEmpty(bp)
    If IsEmpty(bp) And Len(vorlage) = 0 And UCase$(EinstellungOderLeer("Briefkopf")) <> "NEIN" Then BriefkopfSetzen ws
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=ziel, Quality:=xlQualityStandard, _
                           IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=False
    wbN.Close SaveChanges:=False
    Set wbN = Nothing
    DruckerZurueck vorher
    vorher = vbNullString
    If Not IsEmpty(bp) Then BriefpapierUnterlegen ziel, CStr(bp(0)), CStr(bp(1)), CStr(bp(2))
    Application.ScreenUpdating = True
    Exit Sub

Fehler:
    nr = Err.Number: txt = Err.Description
    On Error Resume Next
    If Not wbN Is Nothing Then wbN.Close SaveChanges:=False
    DruckerZurueck vorher
    Application.ScreenUpdating = True
    Err.Raise nr, , "PDF aus der Spool-Rechnung (" & ziel & "): " & txt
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

' Text der Rechnung zeilenweise in Spalte A (Courier New, feste Zeichenbreite),
' je Seite der Spool-Datei eine Seite im PDF:
' - Leerzeilen am Seitenanfang (Platz für das vorgedruckte Briefpapier) und am
'   Seitenende entfallen; auf Seite 1 setzt eine Abstandszeile die Anschrift auf
'   "Briefpapier-Anschrift ab (mm)" (Vorgabe 55).
' - Folgeseiten: Anschrift und "R E C H N U N G" bis vor die Zeile "Blatt:" entfallen,
'   ebenso der Vermerk "!!! PDF-Format per mail !!!" (Einstellung, siehe VERMERK_EINSTELLUNG).
' - Schriftgröße so, dass ZEICHEN_NORMAL Zeichen in die Breite passen; längere
'   Zeilen (Leergut-Konto mit Spalte STOCK) blockweise kleiner, damit die
'   Spalten untereinander bleiben.
' - Seite zu lang: Zeilenhöhe dieser Seite verkleinert (bis zur Schriftgröße).
' Ränder wie XL2E: "Briefpapier-Ränder (mm)" links;rechts;oben;unten, Vorgabe 14;20;30;45
' (links 14: Text bündig mit der Absenderzeile des Briefpapiers, siehe TextEinzugEntfernen;
' unten 45: Fußzeile des Briefpapiers beginnt bei ca. 254 mm).
Private Sub TextSetzen(ByVal ws As Worksheet, ByVal text As String, ByVal mitVorlage As Boolean)
    Dim seiten() As String, zeilen() As String, p As Long, i As Long, j As Long, z As Long
    Dim r() As String, li As Double, re As Double, ob As Double, un As Double, ans As Double
    Dim platz As Double, hoehe As Double, groesse As Double, s As String
    Dim von As Long, bis As Long, blatt As Long, startZeile() As Long, endZeile() As Long
    Dim laenge As Long, lauf As Long, laufMax As Long, h As Double, summe As Double, faktor As Double
    Dim vermerkWeg As Boolean, kopfBis As Long, artnr As Long, spalte As Long

    r = Split(EinstellungOderLeer("Briefpapier-Ränder (mm)") & ";;;;", ";")
    li = MmWert(r(0), 14): re = MmWert(r(1), 20): ob = MmWert(r(2), 30): un = MmWert(r(3), 45)
    ans = MmWert(EinstellungOderLeer("Briefpapier-Anschrift ab (mm)"), 55)
    If Not mitVorlage Then ob = 36: un = 24     ' Text-Briefkopf braucht oben mehr Platz (BriefkopfSetzen)
    platz = Application.CentimetersToPoints((210 - li - re) / 10)
    hoehe = Application.CentimetersToPoints((297 - ob - un) / 10)
    groesse = Int(platz * 0.98 / (ZEICHEN_NORMAL * ZEICHENBREITE) * 2) / 2      ' auf 0,5 pt abrunden
    If groesse > 10 Then groesse = 10

    ' Vermerk "!!! PDF-Format per mail !!!" (BSI-Hinweis für den Versand) nicht ins PDF (ab 1.11.0);
    ' Einstellung "Vermerk PDF per Mail ausblenden": nur "Nein" zeigt ihn, leer/fehlend = ausblenden
    vermerkWeg = (StrComp(Trim$(EinstellungOderLeer(VERMERK_EINSTELLUNG)), "Nein", vbTextCompare) <> 0)

    seiten = Split(Replace(text, vbCr, ""), Chr$(12))
    TextEinzugEntfernen seiten
    ' BSI-Seitenwechsel mit ÜBERTRAG aufheben, wenn der Rest auf die Seite passt
    ' (Zeilen dürfen dafür bis auf Schriftgröße x 1,05 zusammenrücken)
    SeitenZusammenfassen seiten, _
        Int(hoehe * 0.98 / (groesse * 1.05)) - IIf(ans > ob, Int(Application.CentimetersToPoints((ans - ob) / 10) / (groesse * 1.05)) + 1, 0), _
        Int(hoehe * 0.98 / (groesse * 1.05))

    With ws
        .Cells.NumberFormat = "@"
        .Cells.Font.Name = PDF_SCHRIFT
        .Cells.Font.Size = groesse
        .Cells.VerticalAlignment = xlTop
        .Columns(1).ColumnWidth = 100
        .Columns(1).ColumnWidth = .Columns(1).ColumnWidth * platz / .Columns(1).Width
    End With

    ReDim startZeile(0 To UBound(seiten))
    ReDim endZeile(0 To UBound(seiten))
    z = 1
    If ans > ob Then z = 2                      ' Zeile 1: Abstand bis zur Anschrift
    For p = 0 To UBound(seiten)
        zeilen = Split(seiten(p), vbLf)
        von = 0: bis = UBound(zeilen)
        Do While von <= bis
            If Len(Trim$(zeilen(von))) > 0 Then Exit Do
            von = von + 1
        Loop
        Do While bis >= von
            If Len(Trim$(zeilen(bis))) > 0 Then Exit Do
            bis = bis - 1
        Loop
        If von > bis Then GoTo naechsteSeite
        startZeile(p) = z
        blatt = -1: kopfBis = -1: artnr = -1: spalte = 1
        If p > 0 Then FolgeKopf zeilen, von, bis, blatt, kopfBis, artnr, spalte
        For i = von To bis
            ' Folgeseite: nur Blatt-Zeile und Kunden-/Rechnungsnummer/Datum (rechter Teil ab spalte),
            ' Anschrift davor und Lieferanschrift danach bis "ARTNR" entfallen (ab 1.11.3);
            ' Mail-Vermerk entfällt per Einstellung (ab 1.11.2)
            If blatt >= von And i < blatt Then GoTo naechsteZeile
            If kopfBis >= 0 And i > kopfBis And i < artnr Then GoTo naechsteZeile
            If vermerkWeg Then If IstMailVermerk(zeilen(i)) Then GoTo naechsteZeile
            s = RTrim$(zeilen(i))
            If kopfBis >= 0 And i >= blatt And i <= kopfBis And spalte > 1 Then
                If Len(s) >= spalte Then s = Space$(spalte - 1) & Mid$(s, spalte) Else s = vbNullString
            End If
            ws.Cells(z, 1).Value = s
            ws.Rows(z).RowHeight = groesse * ZEILENFAKTOR
            z = z + 1
naechsteZeile:
        Next i
        If z = startZeile(p) Then startZeile(p) = 0: GoTo naechsteSeite   ' nichts ausgegeben
        endZeile(p) = z - 1
        If p > 0 And startZeile(p) > 1 Then ws.HPageBreaks.Add Before:=ws.Rows(startZeile(p))
naechsteSeite:
    Next p

    ' Zeilen, die breiter als ZEICHEN_NORMAL sind, blockweise verkleinern
    i = 1
    Do While i < z
        laenge = Len(CStr(ws.Cells(i, 1).Value))
        If laenge > ZEICHEN_NORMAL Then
            lauf = i: laufMax = 0
            Do While lauf < z
                If Len(CStr(ws.Cells(lauf, 1).Value)) <= ZEICHEN_NORMAL Then Exit Do
                If Len(CStr(ws.Cells(lauf, 1).Value)) > laufMax Then laufMax = Len(CStr(ws.Cells(lauf, 1).Value))
                lauf = lauf + 1
            Loop
            For j = i To lauf - 1
                ws.Cells(j, 1).Font.Size = Application.WorksheetFunction.Max(5, Int(groesse * ZEICHEN_NORMAL / laufMax * 2) / 2)
            Next j
            i = lauf
        Else
            i = i + 1
        End If
    Loop

    ' Seiten zu lang? Zeilenhöhe der Seite verkleinern
    For p = 0 To UBound(seiten)
        If startZeile(p) > 0 Then
            summe = 0
            For i = startZeile(p) To endZeile(p)
                If Not ws.Rows(i).Hidden Then summe = summe + ws.Rows(i).RowHeight
            Next i
            h = hoehe
            If p = 0 And z > 1 And ans > ob Then h = hoehe - Application.CentimetersToPoints((ans - ob) / 10)
            If summe > h * 0.98 Then
                faktor = h * 0.98 / summe
                If faktor < 1 / ZEILENFAKTOR Then
                    faktor = 1 / ZEILENFAKTOR
                    Protokoll "Warnung", "PDF: Seite " & p + 1 & " der Rechnung ist länger als eine Seite, Excel bricht zusätzlich um. " & _
                              "Ränder prüfen (Einstellung 'Briefpapier-Ränder (mm)')."
                End If
                For i = startZeile(p) To endZeile(p)
                    ws.Rows(i).RowHeight = ws.Rows(i).RowHeight * faktor
                Next i
            End If
        End If
    Next p
    If ans > ob Then ws.Rows(1).RowHeight = Application.CentimetersToPoints((ans - ob) / 10)

    On Error Resume Next                        ' Seiteneinstellungen dürfen das PDF nicht verhindern
    With ws.PageSetup
        .PrintArea = ws.Range(ws.Cells(1, 1), ws.Cells(z - 1, 1)).Address
        .Orientation = xlPortrait
        .PaperSize = xlPaperA4
        .Zoom = 100
        .LeftMargin = Application.CentimetersToPoints(li / 10)
        .RightMargin = Application.CentimetersToPoints(re / 10)
        .TopMargin = Application.CentimetersToPoints(ob / 10)
        .BottomMargin = Application.CentimetersToPoints(un / 10)
        .CenterHorizontally = False
        If mitVorlage Then
            ' Briefpapier-Grafik nicht mitskalieren. Die Bildgrößen kommen aus der Vorlage:
            ' Excel zeichnet Kopfzeilenbilder im PDF um 2,5 % breiter und 5,1 % höher
            ' (gemessen 06.12.2026), daher stehen sie dort auf 20,48 x 28,26 cm statt A4.
            .ScaleWithDocHeaderFooter = False
            .AlignMarginsHeaderFooter = False
        End If
    End With
    On Error GoTo 0
End Sub

' Kopf einer Folgeseite finden (ab 1.11.3): blatt = Zeile mit "Blatt:", kopfBis = Zeile
' mit Kunden-Nr., Rechnungsnummer und Datum, artnr = Spaltenüberschrift "ARTNR",
' spalte = Beginn der Nummern-Überschrift ("Kun..."); links davon steht bei BSI die
' Lieferanschrift ("Wir lieferten an:"). Wird etwas nicht gefunden, bleibt kopfBis = -1
' und nur die Zeilen vor "Blatt:" entfallen.
Private Sub FolgeKopf(zeilen() As String, ByVal von As Long, ByVal bis As Long, ByRef blatt As Long, _
                      ByRef kopfBis As Long, ByRef artnr As Long, ByRef spalte As Long)
    Dim i As Long, re As Object, k As Long
    For i = von To bis
        If InStr(zeilen(i), "Blatt:") > 0 Then blatt = i: Exit For
    Next i
    If blatt < 0 Then Exit Sub
    Set re = NeuesRegex("\d+\s+\d{5,}\s+\d{1,2}\.\d{1,2}\.\d{4}\s*$")
    For i = blatt To bis
        If InStr(zeilen(i), "ARTNR") > 0 Then Exit For
        If k = 0 And InStr(zeilen(i), "Kun") > 0 Then k = InStr(zeilen(i), "Kun")
        If re.Test(zeilen(i)) Then kopfBis = i: Exit For
    Next i
    If kopfBis < 0 Or k = 0 Then kopfBis = -1: Exit Sub
    For i = kopfBis + 1 To bis
        If InStr(zeilen(i), "ARTNR") > 0 Then artnr = i: Exit For
    Next i
    If artnr < 0 Then kopfBis = -1: Exit Sub
    spalte = k
End Sub

' Zeile ist der BSI-Versandvermerk "!!! PDF-Format per mail !!!" (ab 1.11.0)
Private Function IstMailVermerk(ByVal zeile As String) As Boolean
    Dim t As String
    t = LCase$(Replace(Replace(Trim$(zeile), "!", ""), " ", ""))
    IstMailVermerk = (t = "pdf-formatpermail" Or t = "pdf-formatpere-mail")
End Function

' Linken Rand des Spool-Texts an das Briefpapier anpassen (BSI rückt für das
' vorgedruckte Papier ein):
' - gemeinsamer Einzug aller Zeilen entfällt, die Tabelle beginnt am linken Rand;
' - Seite 1: die Anschrift (Zeilen vor "R E C H N U N G") wird bündig nach links
'   gerückt, eine Zeile nur mit "An" und die Leerzeilen dazwischen entfallen.
Private Sub TextEinzugEntfernen(ByRef seiten() As String)
    Dim p As Long, i As Long, zeilen() As String, n As Long, gemeinsam As Long, anschrift As Long
    Dim rechnung As Long, neu As String
    gemeinsam = -1
    For p = 0 To UBound(seiten)
        zeilen = Split(seiten(p), vbLf)
        For i = 0 To UBound(zeilen)
            n = Einzug(zeilen(i))
            If n >= 0 And (gemeinsam < 0 Or n < gemeinsam) Then gemeinsam = n
        Next i
    Next p
    If gemeinsam < 0 Then Exit Sub
    For p = 0 To UBound(seiten)
        zeilen = Split(seiten(p), vbLf)
        rechnung = -1: anschrift = -1
        If p = 0 Then
            For i = 0 To UBound(zeilen)
                If InStr(zeilen(i), "ARTNR") > 0 Then Exit For
                ' Überschrift auch "GUTSCHRIFT" (Spool 261201 RE 2606995, ab 1.7.1)
                If InStr(zeilen(i), "R E C H N U N G") > 0 Or InStr(zeilen(i), "G U T - S C H R I F T") > 0 _
                   Or InStr(zeilen(i), " GUTSCHRIFT ") > 0 Then rechnung = i: Exit For
            Next i
            For i = 0 To rechnung - 1
                If Trim$(zeilen(i)) = "An" Then
                    zeilen(i) = ""
                Else
                    n = Einzug(zeilen(i))
                    If n >= 0 And (anschrift < 0 Or n < anschrift) Then anschrift = n
                End If
            Next i
        End If
        For i = 0 To UBound(zeilen)
            If i < rechnung And anschrift > gemeinsam Then
                zeilen(i) = Mid$(zeilen(i), anschrift + 1)
            Else
                zeilen(i) = Mid$(zeilen(i), gemeinsam + 1)
            End If
        Next i
        If rechnung > 0 Then
            ' Anschrift ohne die Leerzeilen, die BSI zwischen die Zeilen druckt;
            ' eine Leerzeile vor "R E C H N U N G" bleibt
            neu = vbNullString
            For i = 0 To rechnung - 1
                If Len(Trim$(zeilen(i))) > 0 Then neu = neu & zeilen(i) & vbLf
            Next i
            neu = neu & vbLf
            For i = rechnung To UBound(zeilen)
                neu = neu & zeilen(i) & IIf(i < UBound(zeilen), vbLf, "")
            Next i
            seiten(p) = neu
        Else
            seiten(p) = Join(zeilen, vbLf)
        End If
    Next p
End Sub

' Folgeseiten der Spool-Datei an die vorige Seite hängen, wenn die vorige Seite
' mit "ÜBERTRAG:" endet und alles zusammen auf eine PDF-Seite passt. Von der
' Folgeseite bleibt nur, was nach ihrer Zeile "ÜBERTRAG:" steht (wiederholter
' Kopf entfällt); beide Übertrag-Zeilen entfallen. kapErste/kapFolge = Zeilen je Seite.
Private Sub SeitenZusammenfassen(ByRef seiten() As String, ByVal kapErste As Long, ByVal kapFolge As Long)
    Dim p As Long, q As Long, a() As String, b() As String, ia As Long, ib As Long
    Dim neu As String, i As Long, k As Long
    p = 0
    Do While p < UBound(seiten)
        a = Split(seiten(p), vbLf)
        b = Split(seiten(p + 1), vbLf)
        ia = LetzteTextzeile(a)
        ib = -1
        If ia >= 0 Then
            If InStr(a(ia), "BERTRAG:") > 0 Then
                For i = 0 To UBound(b)
                    If InStr(b(i), "BERTRAG:") > 0 Then ib = i: Exit For
                Next i
            End If
        End If
        If ib < 0 Then
            p = p + 1
        Else
            neu = vbNullString
            For i = 0 To ia - 1
                neu = neu & a(i) & vbLf
            Next i
            k = ib + 1
            If ia > 0 And k <= UBound(b) Then           ' doppelte Trennlinie vermeiden
                If IstTrennlinie(a(ia - 1)) And IstTrennlinie(b(k)) Then k = k + 1
            End If
            For i = k To UBound(b)
                neu = neu & b(i) & IIf(i < UBound(b), vbLf, "")
            Next i
            If Textzeilen(neu) > IIf(p = 0, kapErste, kapFolge) Then
                p = p + 1                               ' passt nicht: BSI-Seitenwechsel bleibt
            Else
                seiten(p) = neu
                For q = p + 1 To UBound(seiten) - 1
                    seiten(q) = seiten(q + 1)
                Next q
                ReDim Preserve seiten(0 To UBound(seiten) - 1)
            End If
        End If
    Loop
End Sub

Private Function LetzteTextzeile(z() As String) As Long
    Dim i As Long
    LetzteTextzeile = -1
    For i = UBound(z) To 0 Step -1
        If Len(Trim$(z(i))) > 0 Then LetzteTextzeile = i: Exit Function
    Next i
End Function

' Zeilen von der ersten bis zur letzten nicht leeren Zeile (wie TextSetzen sie setzt)
Private Function Textzeilen(ByVal s As String) As Long
    Dim z() As String, i As Long, von As Long
    z = Split(s, vbLf)
    von = -1
    For i = 0 To UBound(z)
        If Len(Trim$(z(i))) > 0 Then von = i: Exit For
    Next i
    If von >= 0 Then Textzeilen = LetzteTextzeile(z) - von + 1
End Function

Private Function IstTrennlinie(ByVal s As String) As Boolean
    s = Trim$(s)
    IstTrennlinie = Len(s) > 10 And Len(Replace(Replace(s, ChrW$(&H2500), ""), "-", "")) = 0
End Function

' Zahl führender Leerzeichen; -1 bei leerer Zeile
Private Function Einzug(ByVal s As String) As Long
    If Len(Trim$(s)) = 0 Then Einzug = -1 Else Einzug = Len(s) - Len(LTrim$(s))
End Function

' Zahl in mm aus einer Einstellung, Komma oder Punkt; leer/ungültig = Vorgabe
Private Function MmWert(ByVal s As String, ByVal vorgabe As Double) As Double
    s = Trim$(Replace(s, ",", "."))
    If Len(s) = 0 Or Not IsNumeric(Replace(s, ".", "")) Then MmWert = vorgabe: Exit Function
    MmWert = Val(s)
    If MmWert < 0 Or MmWert > 297 Then MmWert = vorgabe
End Function

' Ohne Briefpapier-Vorlage: Absender und Logo in die Kopfzeile, Register, Steuer
' und Bank in die Fußzeile (wie XL2E). Excel erlaubt je Abschnitt nur rund 255 Zeichen.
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

    With ws.PageSetup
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
        .FooterMargin = Application.CentimetersToPoints(0.8)
    End With
End Sub

Private Function IbanLesbar(ByVal iban As String) As String
    Dim i As Long
    iban = Replace(iban, " ", "")
    For i = 1 To Len(iban) Step 4
        IbanLesbar = IbanLesbar & IIf(i > 1, " ", "") & Mid$(iban, i, 4)
    Next i
End Function

'------------------------------------------------------------------------------
' Versionshistorie (Blatt "Versionshistorie" wird daraus nachgeführt)
'------------------------------------------------------------------------------
Public Function Versionen() As Collection
    Dim c As New Collection
    c.Add Array("1.37.3", "30.12.2026 15:20", "Korrektur", "Serie 'E-Rechnung erzeugen (n)' im Stapelfenster (Frank-Test XL2E 30.12.2026): schon erzeugte markierte Rechnungen wurden still übersprungen ('Für keine der 3 ...'). Neu: eine gemeinsame Rückfrage für alle schon erzeugten mit Liste, Hinweis auf erstellte E-Mail und anderen Platz (Verarbeitungsprotokoll): Ja = erneut erzeugen, vorhandene Datei ersetzen (ZugferdErzeugenSerie Parameter ersetzen, die Regel 'Rückfrage bei erzeugter Rechnung' greift dann nicht), Nein = nur die übrigen, Abbrechen. Danach keine zweite Bestätigung, außer für Warnungen. Mappen-Änderungen: keine.")
    c.Add Array("1.37.2", "30.12.2026 14:40", "Korrektur", "Skonto auf Minus-Rechnungen (Krug RE 2604747, Getränke Kiesslinger, 30.12.2026): Die Zeile 'Skonto Gesamtes Vergütung 8,60-EU 2,00 0,17' (Basis mit Minus, Skonto positiv, weil er die Gutschrift verringert) wurde im Standard-Layout nicht erkannt; reNachlass verlangte Basis ohne und Betrag mit Minus. Folge: Warenwert/Netto/MwSt/Rechnungsbetrag wichen um den Skonto ab (Fehler beim Prüfen). Neu: reNachlass liest Basis und Betrag mit Vorzeichen; negativer Betrag bleibt Nachlass auf Belegebene (BG-20), positiver Betrag wird wie im Layout Flaschen/Liter eine Position (BelegAbschlag), da ein Abschlag in der E-Rechnung nur positiv sein kann. Test tests/parser_test.py mit RE 2604747. Mappen-Änderungen: keine.")
    c.Add Array("1.37.1", "30.12.2026 14:20", "Korrektur", "Umschalt+Klick im Stapelfenster markierte oft ab Zeile 1 (Frank-Test 30.12.2026, TXT2E 1.37.0, 39 Rechnungen): Ein Klick lädt die Rechnung, danach baut ListeFuellen die Liste neu auf (ListItems.Clear). Dabei verliert die ListView ihren Ausgangspunkt für Umschalt+Klick (Windows 'selection mark'), Umschalt+Klick nahm dann Zeile 1. Es klappte nur, wenn zwischen den Klicks kein Neuaufbau lief. Neu: modFenster.ListViewMarke/ListViewMarkeSetzen (LVM_GET/SETSELECTIONMARK, 32/64 Bit); ListeFuellen setzt den Punkt nach jedem Neuaufbau auf die geladene Rechnung, bei Mehrfachauswahl auf die vorherige Zeile. Mappen-Änderungen: keine.")
    c.Add Array("1.37.0", "30.12.2026 15:00", "Funktion", "Mehrfachauswahl im Stapelfenster (Frank 30.12.2026): Strg+Klick und Umschalt+Klick markieren mehrere Zeilen (ListView MultiSelect), ohne zu laden. Ab zwei markierten heißen die Knöpfe 'Prüfen (n)' und 'E-Rechnung erzeugen (n)'. Prüfen liest die markierten neu ein und prüft sie (modStapel.ZeilenPruefen, gemeinsam mit der Vorprüfung), Übersicht OK/Warnung/Fehler. Erzeugen: vorab weggelassen werden schon erzeugte, Fehler, zurückgestellte, 'keine E-Rechnung nötig'; eine Rückfrage mit Anzahl und Hinweis auf Handänderungen, bei Warnungen Ja = mit, Nein = ohne Warnung; dann je Rechnung einlesen, prüfen, modZugferd.ZugferdErzeugenSerie (keine Meldungen, Gründe gesammelt; EDI und Überschreiben mit Rückfrage = übersprungen), Excel gesperrt wie bei der Vorprüfung, am Ende Übersicht (Meldung + Protokoll). E-Mail bleibt einzeln. modHilfen.AktionAuffrischen gegen die 10-Minuten-Sperre. Mappen-Änderungen: keine.")
    c.Add Array("1.36.19", "30.12.2026 11:40", "Korrektur", "Anschrift mit vierstelliger alter PLZ (Saalfeld RE 2627539, Kunde 32131: '3502 Melsungen' im BSI-Kundenstamm, richtig 34202): EmpfaengerSetzen fand keine Zeile 'PLZ Ort' (rePLZ verlangt 5 Ziffern ohne Länderkennzeichen) und meldete 'Anschrift des Rechnungsempfängers nicht erkannt', Name/Straße/PLZ/Ort blieben leer. Neu: Findet sich keine fünfstellige PLZ, gilt die letzte Anschriftszeile mit 4 Ziffern + Ort als PLZ/Ort, Anschrift wird übernommen wie gedruckt, Warnung mit Hinweis auf Korrektur im BSI-Kundenstamm. Test tests/parser_test.py mit RE 2627539. Mappen-Änderungen: keine.")
    c.Add Array("1.36.18", "28.12.2026 14:51", "Korrektur", "Spaltenbreiten beim Blattwechsel (Frank 28.12.2026: auch Speichern hilft nicht, Breiten gehen schon beim Wechsel auf ein anderes Blatt und zurück verloren): BlattLaden (modDaten) setzte bei jedem Aktivieren eines Stammdatenblatts die Breite 16 für jede Spalte, deren Überschrift gleich dem Feldnamen ist (Bedingung 'leer oder = Feldname' war dort immer wahr), z. B. Empfaenger Bemerkung/Vorgaben, Einstellungen Wert/Hinweis/Arbeitsplatz, Bankkonten Kontoinhaber/IBAN/BIC. Neu: UeberschriftNachziehen, Überschrift nur bei leer oder echter Änderung, Breite 16 nur für eine neue (leere) Spalte. Wiederherstellen der gemerkten Breiten jetzt nach der Einrichtungsprüfung, Blätter Einrichtung und Selbsttest nach dem Neuaufbau ebenso. Registry-Bereich neu 'Spaltenbreiten', der alte Bereich 'Spalten' aus 1.36.17 (konnte 16er-Breiten enthalten) wird beim Start gelöscht. Test tests/spaltenbreite_test.py. Mappen-Änderungen: keine.")
    c.Add Array("1.36.17", "28.12.2026 14:38", "Korrektur", "Spaltenbreiten je Arbeitsplatz (Frank 28.12.2026: 'die Spaltenbreite geht immer verloren'): Mit Backend wird die Mappe beim Schließen nicht gespeichert, ein Update ersetzt sie, geänderte Spaltenbreiten waren beim nächsten Start weg. Neues gemeinsames Modul modSpalten: Breiten aller Blätter in der Registry (HKCU\Software\VB and VBA Program Settings\<Tool>\Spalten, ein Wert je Blatt), Zuordnung über die Überschrift in Zeile 1 (sonst Spaltennummer), ausgeblendete Spalten unberührt. Merken beim Verlassen eines Blatts und beim Schließen, Wiederherstellen einmal am Anfang von ProduktNachStart (Mappe bleibt ungeändert). Neues Makro TXT2E_SpaltenZuruecksetzen. Mappen-Änderungen: keine (neues Modul kommt mit 'Alle importieren').")
    c.Add Array("1.36.16", "28.12.2026 14:20", "Korrektur", "Stapelprüfung bedienbar (Frank 28.12.2026): Während 'Alle neu prüfen' bzw. der Vorprüfung eines neuen Stapels gibt das Programm Windows höchstens alle 0,1 s Zeit (DoEvents), Stapel- und Ablagefenster lassen sich verschieben und in der Größe ändern (die Prüfung wartet, solange gezogen wird). Excel ist dabei gesperrt (Application.Interactive = False), Knöpfe im Stapelfenster grau, Klicks in der Liste, X und Ablegen werden ignoriert, Mauszeiger Pfeil mit Sanduhr. Das Blatt wird bis zum Ende nicht neu gezeichnet. Die Sperre löst sich am Ende, nach jedem Fehler (AktionBeenden/ExcelZuruecksetzen) und nach einem Abbruch im VBA-Editor über einen Wächter (OnTime alle 5 s). Mappen-Änderungen: keine.")
    c.Add Array("1.36.15", "28.12.2026 14:05", "Korrektur", "Meldung 'Nicht genügend Speicher' beim Start behoben (Frank 28.12.2026, Excel 32 Bit): Ursache war das Lesen des gesamten VBA-Quelltexts über das VBA-Projekt (CodeStand für die Speicherfrage); ohne 'Zugriff auf das VBA-Projektobjektmodell vertrauen' kam die Meldung nicht. Der Code-Stand ist jetzt die Programmversion: Nach einem Code-Import mit neuer Version bleibt die Speicherfrage, sonst entfällt sie wie bisher. Startprotokoll in Fenster.log bleibt. Mappen-Änderungen: keine.")
    c.Add Array("1.36.14", "28.12.2026 13:50", "Korrektur", "Spur für die Meldung 'Nicht genügend Speicher' beim Start (Frank 28.12.2026, kommt etwa 4 s nach dem Öffnen auf dem Blatt Start, auch ohne 'Bei Bedarf kompilieren', Einrichtung dabei vollständig): Protokollzeilen in %TEMP%\<Tool>\Fenster.log vor/nach jedem Schritt von ProduktNachStart (Einrichtungsprüfung je Prüfschritt, AblageStart, ProduktStart, SchaltflaechenZustand, CodeStandMerken) und in CodeStand je VBA-Komponente. Verdacht CodeStand (liest per VBProject den Quelltext aller Module), nicht belegt. Mappen-Änderungen: keine.")
    c.Add Array("1.36.13", "28.12.2026 13:35", "Korrektur", "Start (Frank 28.12.2026): Meldung 'Nicht genügend Speicher' beim Wechsel Start -> Rechnung, auch mit 1.36.7, Statusleiste dabei 'Einrichtung wird geprüft'. Ablage- und Stapelfenster entstehen jetzt erst nach der Einrichtungsprüfung (ProduktNachStart), nicht schon beim frühen Blattwechsel (modAnwendung.StartLaeuft, höchstens 30 s). Vermutete Ursache: Anlegen der ListView (ActiveX) setzt das VBA-Projekt zurück, die anschließende Prüfung (Application.Run) übersetzt neu. Mappen-Änderungen: keine.")
    c.Add Array("1.36.12", "28.12.2026 13:20", "Korrektur", "Ablage-/Stapelfenster (Frank 28.12.2026): Lage wird je Bildschirm in echten Pixeln relativ zur Excel-Ecke gemerkt, ohne Umrechnung (die an Excel gemessene Skalierung speicherte falsche Lagen, z. B. Ablagefenster immer am rechten Rand). Gespeichert wird schon beim Verschieben bzw. Ändern der Größe (Sekundentakt), nicht erst beim Schließen. Alte Einträge liefern nur noch die Größe, die Lage gilt dann als Standard. Spur in %TEMP%\TXT2E\Fenster.log (Merken, Wiederherstellen, Gründe fürs Nicht-Speichern, Laden der Fenster zur Eingrenzung der Speichermeldung). Mappen-Änderungen: keine.")
    c.Add Array("1.36.11", "28.12.2026 13:05", "Korrektur", "Intern: Versionshistorie auf zwei Prozeduren verteilt (Versionen und VersionenAelter), weil VBA eine Prozedur auf 64 KB begrenzt und Versionen in PDF2E kurz davor war. Neuer Test tests/prozedur_groesse_test.py warnt ab 32.000 und bricht ab 40.000 Zeichen je Prozedur ab. Anzeige im Blatt Versionshistorie unverändert. Mappen-Änderungen: keine.")
    c.Add Array("1.36.10", "28.12.2026 12:55", "Korrektur", "Ablage-/Stapelfenster (Frank 28.12.2026): Lage und Größe gingen nach einem Update verloren. Gespeichert wird jetzt nur noch, was der Anwender in der Sitzung verändert hat (verschoben oder Größe geändert); eine vom Programm gesetzte Standardlage überschreibt nie mehr die gemerkte. Die gemerkte Größe gilt auch, wenn die Lage beim Öffnen (Excel noch minimiert/unsichtbar) nicht bestimmbar ist. Mappen-Änderungen: keine.")
    c.Add Array("1.36.9", "28.12.2026 12:38", "Korrektur", "Neuerungen-Fenster (Frank 28.12.2026): Größe mit der Maus änderbar (Rand/Ecke ziehen, WS_THICKFRAME über modFenster.FensterRandEin). Textfeld wächst mit, OK bleibt unten rechts, Band/Überschrift/Einleitung werden breiter. Bisherige Größe ist Standard- und Mindestgröße, Größe wird nicht gemerkt. Mappen-Änderungen: keine. Starter unverändert 1.4.3.")
    c.Add Array("1.36.8", "28.12.2026 12:45", "Korrektur", "Stapelfenster (Frank 28.12.2026): Klick auf eine Spaltenüberschrift sortiert die Liste nach dieser Spalte, nochmal klicken dreht die Richtung um, Marke ^ bzw. v an der Überschrift. Zahlen (Nr, RE-Nr, Kd-Nr, Betrag) numerisch, Geprüft nach OK/Warnung/Fehler, E-Rechnung/E-Mail nach Zeitpunkt, leere Werte immer unten. Nur die Anzeige wird sortiert, 'Nächste Rechnung' folgt der angezeigten Reihenfolge. Gilt bis Excel geschlossen wird. Ohne ListView (ListBox-Ersatz) kein Sortieren. Mappen-Änderungen: keine. Starter unverändert 1.4.3.")
    c.Add Array("1.36.7", "28.12.2026 13:00", "Korrektur", "Filter beim Neuladen der Stammdaten (Franks Test 28.12.2026, TXT2E 1.36.6): Bei gesetztem AutoFilter schrieb BlattLaden die Daten-Arrays nicht zeilengleich, in der sichtbaren Zeile standen Schlüssel anderer Datensätze nebeneinander und in ID/Rev Datumswerte. Jetzt hebt BlattLaden den Filter vorher auf (FilterAufheben) und setzt ihn danach wieder (FilterWiederherstellen, modHilfen), ebenso Stapel leeren und Rechnung leeren. ZeileSpeichern speichert nur noch, wenn ID/Rev ganze Zahlen sind und der Schlüssel der Zeile zum Datensatz mit dieser ID passt (außer der Anwender hat die erste Spalte geändert); sonst Meldung, Protokoll, Neuladen. Starter unverändert 1.4.3.")
    c.Add Array("1.36.6", "28.12.2026 12:20", "Korrektur", "Saalfeld 28.12.2026 (Herr Schmidt): (1) Leergut-Konto mit leerem NEUER SALDO (Saldo 0, RE 2626888: Leergut 15 alt 1, Lieferung 2, zurück 3): Pfand wird jetzt in Lieferung und Rücknahme aufgeteilt statt Warnung 'Pfand nicht in Lieferung und Rücknahme aufteilbar'. Der Betrag war vorher schon richtig (Differenz als eine Position). (2) Mehrere Lieferscheine auf einer Rechnung (RE 2627322, 2627336): keine Warnung mehr, sondern Info. Alle Lieferscheine mit Datum stehen jetzt auch bei BSI-PDF und Spool im Feld Lieferscheine und als Freitext (BT-22) in der E-Rechnung, BT-16 bleibt der erste. Mappen-Änderungen: keine. Starter unverändert 1.4.3.")
    c.Add Array("1.36.5", "28.12.2026 12:15", "Korrektur", "Stammdaten mit gesetztem Filter (Krug 28.12.2026: Empfänger Ziegler weg nach Bearbeiten der REWE-Zeilen mit Filter): Die letzte Zeile wurde mit End(xlUp) bestimmt, das vom Filter ausgeblendete Zeilen überspringt. Neue Empfänger, Lieferorte, Pfandartikel, Zahlungskonditionen und Protokollzeilen konnten so in einer ausgeblendeten Zeile landen und deren Datensatz im Backend überschreiben, die Suche fand ausgeblendete Empfänger nicht. Jetzt LetzteZeile und ZeileMitSchluessel (modHilfen) unabhängig vom Filter an allen Stellen, auch statt Range.Find in Brauerei, Einstellungen, Arbeitsplatz, Mailvorlage. BlattLaden schreibt alte Zeilen leer statt ClearContents und wendet den Filter danach neu an. Einfügen in gefilterte Liste: geänderte ausgeblendete Zeilen werden nicht gespeichert, Meldung und Neuladen. Starter unverändert 1.4.3.")
    c.Add Array("1.36.4", "28.12.2026 11:45", "Korrektur", "Spaltenüberschriften im Blatt Empfaenger (Frank 28.12.2026, Krug): Nach dem Laden aus der Datenbank standen in neuen Spalten die internen Feldnamen (KIBAN, StNr, GSMail, ggf. ZRNummer, WEGLN, KGLN), umbenannt wurde erst beim Einlesen. Jetzt setzt BlattLaden lesbare Überschriften mit Hinweis (Kunden-IBAN, Steuernummer, E-Mail Gutschrift usw.) und benennt vorhandene Feldnamen um, Lieferorte 'Strasse' -> 'Straße'. Folge vorher: Empfänger-Import ordnete eine Listenspalte 'Kunden-IBAN' nicht zu, solange im Blatt 'KIBAN' stand. Vorlage mit den Spalten L-N. Starter unverändert 1.4.3.")
    c.Add Array("1.36.3", "27.12.2026 23:30", "Korrektur", "Einrichtung prüfen: Bankkonten und Zahlungskonditionen werden vor der Prüfung aus der Datenbank geladen. Nach einem Update meldete die Prüfung sonst 'Standard-Bankkonto: keins' bzw. die Zahlungskondition der leeren Mappe, obwohl in der Datenbank ein Standard mit x steht (Franks Test 1.64.2). Rechnungen waren nicht betroffen, das Einlesen lädt alle Stammdaten.")
    c.Add Array("1.36.2", "27.12.2026 22:32", "Änderung", "Versionsliste mit Uhrzeit (Frank 27.12.2026): Datum einer Version darf die Uhrzeit enthalten ('27.12.2026 22:40'), ab dieser Version Pflicht (tests/neuerungen_test.py). Fenster Neuerungen zeigt sie ('vom 27.12.2026, 22:40 Uhr'), Blatt Versionshistorie mit Datum und Uhrzeit. Ältere Versionen ohne bekannte Uhrzeit nur mit Datum; 1.36.0 und 1.36.1 nachgetragen aus dem Zeitpunkt der Pakete. Starter unverändert 1.4.3.")
    c.Add Array("1.36.1", "27.12.2026 22:31", "Änderung", "Fenster Neuerungen (Franks Test 27.12.2026): Überschrift und bisherige Version mit Datum aus der Versionsliste (z. B. TXT2E 1.36.1 vom 27.12.2026, bisherige Version 1.35.8 vom 27.12.2026); die Sätze stehen bei einem Sprung über mehrere Versionen unter einer Zwischenüberschrift je Version mit Datum, neueste zuerst, Versionen ohne Anwendertext entfallen, gleiche Sätze nur bei der neuesten Version. Uhrzeiten führt die Versionsliste nicht. Starter unverändert 1.4.3.")
    c.Add Array("1.36.0", "27.12.2026 14:48", "Neue Funktion", "Neuerungen nach einem Update: Der Starter (ab 1.4.3) ruft nach einem Update auf eine höhere Version NeuerungenZeigen(bisher, neu) auf; ein Fenster listet die Anwendertexte aller Versionen dazwischen (neue Funktion Neuerungen in modProdukt, ein kurzer Satz je Version, leer = intern). Ersetzt die Meldung des Starters. Neues Makro TXT2E_Neuerungen (Alt+F8) zeigt die Neuerungen seit einer wählbaren Version.")
    c.Add Array("1.35.11", "27.12.2026", "Fehlerbehebung", "Paket für die Kunden-Installationen (Frank 27.12.2026): Enthält jetzt auch die Saalfeld-Korrekturen, die bisher nur einzeln ausgeliefert waren (siehe 1.33.10 und 1.33.11: Sammelkunden im Stapel ohne wiederholte Meldung, Lieferort mit mehrzeiligem Namen, Leergut-Konto ohne Saldo-Spalten, Beleg ohne Betrag). Dazu Starter 1.4.2, einziges Bankkonto als Standard und Zahlungsziel mit Wörtern vor der Tageszahl.")
    c.Add Array("1.35.10", "27.12.2026", "Fehlerbehebung", "Zahlungsziel: Wird das Zahlungsziel mit Wörtern vor der Tageszahl gedruckt (z. B. 'Zahlungsziel: Monatsrechnung 30 Tage, 3 % Skonto') oder ohne Leerzeichen ('30Tage'), werden die Tage jetzt erkannt (Fälligkeit = Rechnungsdatum + Tage). Bisher galt still die Standard-Kondition (z. B. 'Zahlbar sofort'). Ist der Skonto schon abgezogen, kommt keine zweite Skonto-Angabe. Steht ein Zahlungsziel auf der Rechnung, das nicht lesbar ist, warnt das Protokoll.")
    c.Add Array("1.35.9", "27.12.2026", "Fehlerbehebung", "Bankkonto: Steht im Blatt 'Bankkonten' nur ein Konto, gilt es automatisch als Standard, auch ohne x. Bisher blieb das Konto der Rechnung dann leer und 'Einrichtung prüfen' warnte. Bei mehreren Konten ohne x bleibt die Warnung.")
    c.Add Array("1.35.8", "27.12.2026", "Fehlerbehebung", "Briefpapier als PDF: qpdf.exe wird jetzt direkt gestartet statt über die Eingabeaufforderung (cmd.exe). Malwarebytes hatte den bisherigen Start aus Excel als Exploit blockiert, dadurch fielen die Prüfung beim Start und das Unterlegen des Briefpapiers aus. Lehnt der Virenschutz den Start trotzdem ab, kommt eine verständliche Meldung. Paket mit Starter 1.4.2.")
    c.Add Array("1.35.7", "26.12.2026", "Fehlerbehebung", "Paket mit Starter 1.4.1: öffentlicher Schlüssel für das signierte Internet-Update eingetragen. Programm unverändert.")
    c.Add Array("1.35.6", "24.12.2026", "Funktion", "Paket mit Starter 1.4.0: Internet-Update nur noch mit Signatur (Schlüsselpaar, privater Schlüssel nur beim Betreuer) und mit eigenem Kanal je Kunde. Update-URL leer = kein Internet-Update. Programm unverändert.")
    c.Add Array("1.35.5", "24.12.2026", "Fehlerbehebung", "Paket mit Starter 1.3.3: Internet-Update über https://office-dev.de (ohne www, die www-Adresse leitet um und der Abruf folgte dem nicht). Programm unverändert.")
    c.Add Array("1.35.4", "23.12.2026", "Fehlerbehebung", "Paket mit Starter 1.3.2 (Version und Produkt im Blatt Starter sichtbar). Programm unverändert gegenüber der Vorversion.")
    c.Add Array("1.35.3", "23.12.2026", "Fehlerbehebung", "Fehlerbehebung (Frank 23.12.2026): Ein Pfad mit unsichtbarem Zeichen am Anfang (Tabulator, geschütztes Leerzeichen, Zeilenumbruch, z. B. beim Kopieren mitgekommen) wurde nicht als Pfad mit Laufwerk erkannt. PfadBereinigt entfernt solche Zeichen und typografische Anführungszeichen jetzt (gemeinsam mit Starter 1.3.1).")
    c.Add Array("1.35.2", "23.12.2026", "Fehlerbehebung", "Fehlerbehebung (Frank 23.12.2026): Von großem auf kleineren Bildschirm stand das Ablagefenster noch über den Schaltflächen. Der Abstand zu Excel wird jetzt mit der Skalierung umgerechnet, mit der Excel tatsächlich zeichnet (gemessen an der Tabelle).")
    c.Add Array("1.35.1", "23.12.2026", "Fehlerbehebung", "Fehlerbehebung (Frank 23.12.2026): Beim Verschieben von Excel auf einen Bildschirm mit anderer Auflösung/Skalierung stand das Stapelfenster falsch (ganz oben). Lage jetzt in Pixeln mit der Skalierung des Bildschirms von Excel; eine nur wegen Platzmangel verschobene Lage wird nicht gespeichert, zurück auf dem alten Bildschirm stimmt sie wieder.")
    c.Add Array("1.35.0", "23.12.2026", "Neu", "Ablage- und Stapelfenster merken sich ihre Lage relativ zur linken oberen Ecke des Excel-Fensters und ziehen mit, wenn Excel verschoben wird (auch auf einen anderen Bildschirm). Wird Excel minimiert, verschwinden sie und kommen mit Excel wieder.")
    c.Add Array("1.34.0", "23.12.2026", "Neue Funktion", "Pfand-Artikelnummer: neue Einstellung Pfand-Artikelnummer Basis (z. B. 99000). Gesetzt = Pfandpositionen tragen in der E-Rechnung (BT-155) die lange BSI-Nummer (Leergut-Nr. 22 -> 99022), passend zur Artikeltabelle bei REWE. Leer = wie bisher")
    c.Add Array("1.33.11", "22.12.2026", "Fehlerbehebung", "Saalfeld 22.12.2026: (1) Lieferort mit mehrzeiligem Namen (RE 2600014): Der Ort stand im Namen, Namensteile fehlten. Jetzt Name aus allen Zeilen, Ort aus der rechten Spalte. Die PLZ des Lieferorts steht nicht auf der Rechnung, sie wird wie bisher einmal im Blatt Lieferorte eingetragen. (2) Leergut-Konto ohne Spalten Alter/Neuer Saldo (Barverkauf, RE 2600013): Pfand wird wieder in Lieferung und Rücknahme aufgeteilt, auch bei Einzelflaschen, statt Warnung 'nicht aufteilbar'. (3) Beleg ohne berechnete Positionen mit Rechnungsbetrag 0,00 (RE 2600011, nur Leihgeräte zurück): keine Fehler mehr, Status 'OK - keine E-Rechnung nötig (Beleg ohne Betrag)'.")
    c.Add Array("1.33.10", "22.12.2026", "Fehlerbehebung", "Sammelkundennummern im Stapel (Saalfeld 22.12.2026): Beim Prüfen mehrerer Rechnungen kam bei jeder Rechnung eines Sammelkunden die Meldung 'Die Änderung wurde NICHT gespeichert: <Kundennr. / Name / PLZ> gibt es schon'. Ursache: Der Empfänger wurde im Blatt Empfaenger nicht wiedergefunden (Suche verglich Leerzeichen am Ende und Platzhalter anders als die Datenbank) und deshalb jedes Mal neu angelegt. Jetzt wird er wie in der Datenbank gefunden (ohne Leerzeichen am Rand, ohne Groß-/Kleinschreibung, auch in ausgeblendeten Zeilen). Sollte beim Prüfen eines Stapels trotzdem eine Stammdaten-Änderung nicht gespeichert werden können, kommt nur noch eine gemeinsame Meldung am Ende, Einzelheiten im Protokoll.")
    c.Add Array("1.33.9", "22.12.2026", "Fehlerbehebung", "Spool/Layout Flaschen/Liter (Gessner RE 2607448, Fristo, 21.12.2026): Positionen mit Sternchen hinter dem Betrag (Preis mit Nachlass, Folgezeile '15 % Preisnachlass') wurden nicht als Position erkannt, die Prüfung meldete Warenwert, Netto, MwSt und Rechnungsbetrag zu niedrig. Jetzt werden sie gelesen, der Hinweis '15 % Preisnachlass' steht an der Bezeichnung. Der Betrag laut Rechnung ist schon der Nettobetrag nach Nachlass.")
    c.Add Array("1.33.8", "21.12.2026", "Fehlerbehebung", "Ablagefenster unter Office 2024 / Microsoft 365 (Saalfeld 21.12.2026, 64 Bit): Office sperrt dort ActiveX-Steuerelemente ab Werk, das Fenster kam nicht (Fehler -2146762748 'nicht vertrauenswürdig'). Protokoll, Einrichtung prüfen und Ablage-Diagnose nennen jetzt den Grund und die Abhilfe im Trust Center; kein erneuter Versuch bei jedem Blattwechsel. " & _
        "Dateiauswahl beim Einlesen (Frank 21.12.2026): startet im Ordner der zuletzt gewählten Datei (je PC und Windows-Benutzer), erst wenn es den nicht mehr gibt, im Eingangsordner.")
    c.Add Array("1.33.6", "17.12.2026", "Fehlerbehebung", "Robustheit (Frank 17.12.2026): ungültige Eingaben, Dateien, Pfade und Einstellungen führen nicht mehr zu VBA-Debugger oder unverständlichen Excel-Meldungen. Knöpfe im Stapelfenster, Mappen-Ereignisse, Info und Einrichten fangen Fehler ab (EreignisFehler). Fehlertexte mit Hinweis auch für Typen unverträglich, Index außerhalb, Überlauf, Excel-Fehler 1004 u. a. Prüfen meldet Text " & _
        "statt Zahl in den Positionen, #WERT!-Felder, ungültiges Datum, Rechnungsart, Leistungszeitraum, unbekannte Einheit, ungültige IBAN der Brauerei und unbekannte Zahlungskondition. Falsche Datei: klare Meldung, wenn keine Rechnung erkannt wird. Einrichtung prüfen zeigt ungültige Einstellungswerte (Ja/Nein, Auswahl, Zahlen, Einheiten). E-Rechnung-Adapter wird vor dem Erzeugen " & _
        "geprüft.")
    c.Add Array("1.33.5", "17.12.2026", "Fehlerbehebung", "Fehlerbehebung (Gessner 17.12.2026, RE 2607368 Heinemann): In einer Minus-Rechnung druckt BSI eine Rückware mit negativer Menge, aber positivem Betrag ('225 Gessner Cola 5- ... 7,90 39,50'). Das ergab den Fehler 'Menge x Preis'. Der Betrag laut Rechnung zählt, die Menge wird jetzt positiv übernommen (Info im Protokoll).")
    c.Add Array("1.33.4", "16.12.2026", "Fehlerbehebung", "Fehlerbehebung (Frank 16.12.2026): Beim E-Mail-Erstellen kam mit Backend der Hinweis 'Zeilen und Spalten bitte nicht mit Excel löschen oder einfügen'. Ursache: die fehlende Zeile 'Betreff REWE' im Blatt Mailvorlage wurde per Zeile einfügen ergänzt und danach wieder verworfen. Jetzt wird sie unten angefügt und im Backend gespeichert.")
    c.Add Array("1.33.3", "16.12.2026", "Fehlerbehebung", "Fehlerbehebung (Frank 16.12.2026): 'E-Rechnung anzeigen' ist auf Start, Rechnung und im Stapelfenster nur noch aktiv, wenn die Datei der E-Rechnung tatsächlich vorhanden ist (vorher genügte ein Eintrag im Verarbeitungsprotokoll). 'E-Mail erstellen' braucht ebenfalls die vorhandene Datei.")
    c.Add Array("1.33.2", "16.12.2026", "Änderung", "Stapelfenster: Schaltfläche 'Ausgewählte laden' entfällt (Klick in der Liste lädt die Rechnung), wieder fünf Schaltflächen je Reihe. Nur wenn die Liste auf einem PC keine Klicks meldet, erscheint sie als Ersatz.")
    c.Add Array("1.33.1", "16.12.2026", "Korrektur", "Stapelfenster: 'Zurückstellen' ist bei erledigten Rechnungen (E-Rechnung erzeugt oder nicht nötig) grau; erledigte zeigen in der Spalte Hinweis kein 'zurückgestellt' mehr, die Marke wird beim Erledigen entfernt (auch bei früher erzeugten aus dem Verarbeitungsprotokoll).")
    c.Add Array("1.33.0", "16.12.2026", "Neue Funktion", "Stapelfenster (Frank 16.12.2026): Ist es offen, wird eine einzelne abgelegte oder eingelesene Datei unten angehängt und gleich geladen (schon enthaltene: ihre Zeile wird geladen). Mehrere abgelegte Dateien ergeben weiter einen neuen Stapel. Eine Datei mit mehreren Rechnungen wird angehängt, wenn sie höchstens 'Stapel anhängen bis' Rechnungen enthält (neue Einstellung, Standard 5), sonst neuer Stapel. Neue Schaltfläche 'Stapel leeren' (alle oder nur erledigte entfernen, Fenster bleibt offen); sechs Schaltflächen je Reihe. Gilt für Spool-Dateien; Gutschrift-Textdateien ersetzen den Stapel wie bisher.")
    c.Add Array("1.32.3", "16.12.2026", "Korrektur", "Korrektur: Bei der Mindesthöhe zeigte das Stapelfenster nur etwa 4,5 Zeilen (Scrollbalken und Bildschirmskalierung nicht berücksichtigt). Die Mindesthöhe wird jetzt aus der tatsächlichen Zeilenhöhe, der Kopfzeile und dem Scrollbalken gemessen, es sind immer 5 ganze Zeilen zu sehen.")
    c.Add Array("1.32.2", "16.12.2026", "Korrektur", "Korrektur: Beim Schließen der Mappe blinkten Ablage- und Stapelfenster ohne Ende und Excel schloss nicht (seit 1.32.0). Ab dem Schließen zeigt das Programm einige Sekunden lang kein Fenster mehr an und ändert nichts mehr an ihnen; die Größe wird nur noch korrigiert, wenn das Fenster sichtbar und nicht minimiert ist, und nie öfter als 15-mal in 2 Sekunden. Der Rand wird ohne Aktivieren des Fensters eingeschaltet.")
    c.Add Array("1.32.1", "16.12.2026", "Korrektur", "Stapelfenster: Grau markiert ist jetzt immer die geladene Rechnung (wie > und Fettschrift). Bisher blieb nach einem Klick die erste Zeile grau markiert, weil die Liste nach dem Neuaufbau von sich aus die erste Zeile markiert")
    c.Add Array("1.32.0", "16.12.2026", "Neue Funktion", "Ablage- und Stapelfenster: Größe mit der Maus änderbar (Rand ziehen), Position und Größe merkt sich das Programm je Arbeitsplatz und Windows-Benutzer (Registry) und stellt sie beim nächsten Öffnen wieder her. Stapelfenster: kleiner = weniger Zeilen mit Scrollbalken, breiter = breitere Spalte Hinweis; Mindestgröße: alle Schaltflächen sichtbar und 5 Zeilen. Liegt die gemerkte Position auf keinem Bildschirm mehr (z. B. zweiter Monitor fehlt), gilt die Standardposition. Neues Makro TXT2E_FensterZuruecksetzen (Alt+F8).")
    c.Add Array("1.31.0", "16.12.2026", "Neue Funktion", "Stapelfenster: Die Einstellung „Stapel max. Dateien“ heißt jetzt „Stapel max. Rechnungen“ und zählt die Rechnungen (Zeilen im Stapel) statt der abgelegten Dateien, auch bei Spool-Dateien. Sind es mehr, fragt das Programm, ob alle übernommen werden (OK) oder nichts eingelesen wird (Abbrechen); es schneidet nie mehr ab. Ein Wert in der alten Zeile gilt weiter, solange die neue leer ist.")
    c.Add Array("1.30.1", "16.12.2026", "Korrektur", "Stapelfenster: Nach dem Klick auf eine Schaltfläche (z. B. Prüfen) oder beim Zurückwechseln ins Fenster sprang die Auswahl auf die erste Rechnung und lud sie. Ursache: Die Liste behielt den Fokus ohne markierte Zeile, Windows markierte beim erneuten Aktivieren die erste Zeile und meldete das als Klick. Der Fokus geht jetzt nach jedem Klick in der Liste auf die Schaltflächen, die Liste ist kein Tab-Ziel mehr, und ein solcher Klick wird beim Drücken einer Schaltfläche verworfen. Enthält außerdem PDF2E 1.57.6/1.57.7 und TXT2E 1.29.7/1.29.8 (Aktionsnachlass Krug)")
    c.Add Array("1.30.0", "16.12.2026", "Neue Funktion", "Neue Spalte E-Mail Gutschrift im Blatt Empfaenger (wird automatisch angelegt, Backend Schema 9): Gutschriften (Typ 389 und 381) gehen an diese Adresse, wenn sie gefüllt ist, sonst wie bisher an E-Mail Rechnung (Frank 16.12.2026, z. B. Gessner: Rechnungen an Händler und GES, Gutschriften nur an den Händler). G5-Empfänger bekommen weiter die zentrale G5-Adresse. Der Empfänger-Import füllt die Spalte ebenfalls")
    c.Add Array("1.29.8", "16.12.2026", "Korrektur", "Kompilierfehler in modProdukt.Versionen behoben (Anführungszeichen im Text der Version 1.29.7); Strukturtest prüft Zeichenketten")
    c.Add Array("1.29.7", "16.12.2026", "Korrektur", "Aktionsnachlass in Prozent über WARENWERT („Aktion Eigenbier Flasche 368,00 EU 7,00 25,76-“) wird als Nachlass auf Belegebene übernommen; Skonto-Basis vor Aktion (Summe der Warenpositionen) ohne Warnung (Krug RE 2604587)")
    c.Add Array("1.29.6", "16.12.2026", "Korrektur", "Gutschrift: Steht der Händlername nicht im Blatt Empfaenger, wird der Händler über die Steuernummer auf dem Beleg gefunden (Spalte Steuernummer). Mehrere Firmen mit einer Kundennummer, z. B. alle Sagasser-GmbHs unter 29009 (Gessner 16.12.2026)")
    c.Add Array("1.29.5", "16.12.2026", "Korrektur", "Blatt Einstellungen: Spalte Wert nach dem Laden in allen Zeilen gelb (Eingabefeld) wie in der Vorlage")
    c.Add Array("1.29.4", "16.12.2026", "Korrektur", "Blatt Einstellungen: leere Hinweistexte (z. B. Einheit Pfand, Briefpapier-PDFs, qpdf-Pfad) werden aus dem Programm nachgetragen, Werte bleiben. Hinweisspalte nach dem sortierten Laden einheitlich grau und kursiv")
    c.Add Array("1.29.3", "16.12.2026", "Korrektur", "Auslieferung: ZIP enthält wieder den Ordner logo (in 1.29.2 fehlte er). Code unverändert")
    c.Add Array("1.29.2", "16.12.2026", "Korrektur", "Fehlende Einstellungen werden auch ohne Neustart angelegt: beim Aktivieren des Blatts Einstellungen und vor jedem Einlesen (vorher nur beim Öffnen der Mappe, nach einem Modulimport fehlten die Zeilen bis zum Neustart). Vor jedem Einlesen werden sie außerdem vor der Übernahme aus der Programmmappe angelegt, damit keine Werte der Mappe ins Backend gelangen")
    c.Add Array("1.29.1", "16.12.2026", "Korrektur", "Zusammenführung: enthält 1.28.9 (fehlende Einstellungen werden automatisch angelegt) und die alphabetische Sortierung der Einstellungen")
    c.Add Array("1.29.0", "16.12.2026", "Neue Funktion", "Gemeinsamer Teil: Blatt Einstellungen wird alphabetisch nach Einstellung aus der Datenbank geladen (gleiche Einstellung: zuerst die Zeile für alle Plätze, dann nach Arbeitsplatz), ausgeblendete Zeilen werden eingeblendet. Neue Einstellung Einstellungen sortieren nach (Standard Einstellung; Eingabe = wie bisher), Zeile legt das Programm selbst an")
    c.Add Array("1.28.9", "16.12.2026", "Neue Funktion", "Fehlende Einstellungen werden beim Start automatisch angelegt: alle Einstellungen, die das Programm kennt (z. B. REWE Kreditorennummer, Kundennummern ohne E-Rechnung, G5 Skonto, Kunden-IBAN bei Lastschrift), erscheinen mit Vorgabewert (meist leer) und Hinweis im Blatt Einstellungen und im Backend. Sie werden vor der Übernahme aus der Programmmappe angelegt, damit keine Werte einer anderen Installation ins Backend gelangen")
    VersionenAelter c                       ' ab 1.28.8 abwärts: eigene Prozedur (64-KB-Grenze je Prozedur)
    Set Versionen = c
End Function

' Ältere Einträge der Versionshistorie. Eigene Prozedur, weil VBA eine Prozedur auf
' 64 KB begrenzt (tests/prozedur_groesse_test.py, ab PDF2E 1.64.11 / XL2E 1.56.10 / TXT2E 1.36.11).
Private Sub VersionenAelter(ByVal c As Collection)
    c.Add Array("1.28.8", "15.12.2026", "Korrektur", "Stapelfenster: Fehler- und Warnfarben auch in der Zeile der geladenen Rechnung sichtbar (keine Systemmarkierung mehr, geladene Rechnung an > und Fettschrift erkennbar); Hinweis unter der Liste größer, Fehler in Rot, sonst Orange")
    c.Add Array("1.28.7", "15.12.2026", "Korrektur", "Stapel: Gutschrift ohne Nummer zeigt in der Spalte RE-Nr nichts mehr statt des Dateinamens")
    c.Add Array("1.28.6", "15.12.2026", "Korrektur", "Gutschrift: Wird der Händler erst nach dem Einlesen im Blatt Empfaenger ergänzt, findet Prüfen ihn jetzt selbst (kein neues Einlesen nötig)")
    c.Add Array("1.28.5", "15.12.2026", "Korrektur", "Gutschrift: Smart Tools meldete BR-CO-26 (Verkäufer ohne BT-29/30/31, wenn der Händler nur eine Steuernummer hat). Jetzt steht die Kundennummer des Händlers als Verkäuferkennung (BT-29) in der E-Rechnung")
    c.Add Array("1.28.4", "15.12.2026", "Korrektur", "Spool-Datei mit nur einer Rechnung ersetzt ebenfalls den Stapel (Stapel mit einem Eintrag) statt das Stapelfenster zu schließen: jede eingelesene Datei ersetzt den Stapel")
    c.Add Array("1.28.3", "15.12.2026", "Korrektur", "Gutschrift ohne Gutschrift-Nr.: Prüfen bleibt frei, damit die von Hand eingetragene Nummer geprüft werden kann")
    c.Add Array("1.28.2", "15.12.2026", "Neue Funktion", "Gutschrift-Textdatei (Spool einlesen oder Ablagefenster) ersetzt den Stapel und erscheint dort als Stapel mit einem Eintrag (Rückfrage, wenn der alte Stapel noch offene Rechnungen hat); Stapelzeile wird auch ohne Gutschrift-Nr. nachgeführt")
    c.Add Array("1.28.1", "15.12.2026", "Korrektur", "Enthält die Korrektur aus 1.27.5 (Gutschrift: Laufzeitfehler 91 beim Einlesen behoben) zusätzlich zur Sortierung aus 1.28.0")
    c.Add Array("1.28.0", "15.12.2026", "Neue Funktion", "Gemeinsamer Teil: Blätter Empfaenger, Pfandartikel und Zahlungskonditionen werden sortiert aus der Datenbank geladen. Neue Einstellungen Empfänger sortieren nach (Standard Kundennummer, reine Ziffern als Zahl; Name = Name, dann Kundennummer; Eingabe = wie bisher) und Pfandartikel sortieren nach (Standard Leergutnummer; Bezeichnung; Eingabe) und Zahlungskonditionen sortieren nach (Standard Zahlungsziel, dann Bezeichnung; Bezeichnung; Eingabe). Die Zeilen legt das Programm beim Start selbst im Blatt Einstellungen und im Backend an")
    c.Add Array("1.27.5", "15.12.2026", "Korrektur", "Gutschrift: Einlesen brach mit Laufzeitfehler 91 ab (Objektvariable nicht festgelegt), weil eine lokale Variable die Lesefunktion verdeckte")
    c.Add Array("1.27.4", "15.12.2026", "Korrektur", "Gutschrift: Kein Name mehr als Kundennummer. Fehlt der Händler (Spalte Name) im Blatt Empfaenger, meldet Prüfen einen Fehler und die Gutschrift wird nicht erzeugt")
    c.Add Array("1.27.3", "15.12.2026", "Korrektur", "Gutschrift: Steht der Händlername mehrfach im Blatt Empfaenger, gewinnt die Kundennummer mit Steuernummer oder Kunden-IBAN; sonst die erste mit Warnung")
    c.Add Array("1.27.2", "15.12.2026", "Korrektur", "Gutschrift: Händler wird über die Spalte Name im Blatt Empfaenger gefunden; dort darf die echte Kundennummer (z. B. aus BSI) stehen statt des Namens")
    c.Add Array("1.27.1", "15.12.2026", "Korrektur", "Gutschrift ohne Kunden-IBAN im Blatt Empfaenger: Zahlungsart Verrechnung (97) mit Hinweis, nur Info statt Warnung (Händler, die Gutschriften mit Rechnungen der Brauerei verrechnen)")
    c.Add Array("1.27.0", "15.12.2026", "Neue Funktion", "Gutschriften der Treueaktion: Das Excel-Blatt Gutschrift als Text (Tabstopp-getrennt, auch MS-DOS oder Unicode) speichern und mit Spool einlesen öffnen. Erzeugt wird eine Gutschrift nach § 14 Abs. 2 Satz 2 UStG (Typ 389): Händler = Verkäufer (Steuernummer/USt-IdNr., IBAN und Mail aus dem Blatt Empfaenger, Schlüssel = Händlername), Brauerei = Käuferin; Leistungszeitraum aus dem Monat im Titel; Abzüge (Abholvergütung, Rückvergütung, Skonto) als Nachlass; PDF auf dem Briefpapier; Gutschrift-Nr. fehlt auf dem Beleg = im Blatt Rechnung eintragen. Neue Spalte Steuernummer im Blatt Empfaenger, eigener Mailtext für Gutschriften")
    c.Add Array("1.26.4", "15.12.2026", "Änderung", "Fehlende Kunden-IBAN bei Lastschrift ist jetzt standardmäßig nur eine Info (E-Rechnung bleibt gültig). Einstellung Kunden-IBAN bei Lastschrift = Warnung macht wieder eine Warnung daraus")
    c.Add Array("1.26.3", "15.12.2026", "Neue Funktion", "Einstellung Kunden-IBAN bei Lastschrift: Info stuft die Meldung 'IBAN des Kunden fehlt' von Warnung auf Info herab (z. B. Einzug über eigenes System), leer = Warnung")
    c.Add Array("1.26.2", "15.12.2026", "Fehlerbehebung", "Gratisrechnung (RE 2604427): WARENWERT nur mit Litersumme und ohne Betrag gilt als Warenwert 0 statt Fehler 'Wert aus der Rechnung fehlt'")
    c.Add Array("1.26.1", "15.12.2026", "Fehlerbehebung", "Rechnung mit früher erzeugter E-Rechnung: Feld Ausgabedatei (Blatt Rechnung) zeigt deren Pfad aus dem Verarbeitungsprotokoll, wenn die Datei vorhanden ist")
    c.Add Array("1.26.0", "15.12.2026", "Neue Funktion", "Schaltflächen ohne sinnvolle Funktion sind grau (Start, Rechnung, Stapelfenster): Prüfen nur mit Rechnung, E-Rechnung erzeugen nicht bei Fehlern/internen Belegen/Barrechnung ohne Käufer, E-Rechnung anzeigen nur wenn vorhanden, E-Mail nur mit E-Rechnung (Barrechnung: Original-PDF); E-Mail auch mit früher erzeugter E-Rechnung")
    c.Add Array("1.25.1", "15.12.2026", "Fehlerbehebung", "Interne Belege (Kundennummern ohne E-Rechnung): Prüfen bricht nach den Rechnungsangaben ab, keine Fehler mehr wegen fehlender Positionen (0,00-Belege) oder Teilmengen (Barverkauf-Tagesbeleg)")
    c.Add Array("1.25.0", "14.12.2026", "Neue Funktion", "Blatt Lieferorte mit Anschriftspalten Straße, PLZ, Ort, Land (Code legt sie an, Backend Schema 7): beim Anlegen aus der Rechnung gefüllt, gepflegte Werte gelten für weitere Rechnungen; Lieferorte ohne PLZ werden immer angelegt, Prüfen warnt bei fehlender PLZ")
    c.Add Array("1.24.1", "14.12.2026", "Fehlerbehebung", "Anwenderhilfe und Installationsanleitung: Hinweis Kunden-IBAN bei SEPA-Lastschrift (kein Code geändert außer Versionsnummer)")
    c.Add Array("1.24.0", "14.12.2026", "Neue Funktion", "Neue Spalte Kunden-IBAN im Blatt Empfaenger (BT-91, wird automatisch angelegt, Backend Schema 6): bei SEPA-Lastschrift geht sie in die E-Rechnung, damit schreibt Smart Tools die Zahlungsart 59 (BG-16); Prüfen warnt, wenn sie bei einem Lastschrift-Kunden fehlt, und meldet einen Fehler bei ungültiger IBAN")
    c.Add Array("1.23.1", "14.12.2026", "Fehlerbehebung", "Lastschrift: Zahlungsart als Text (BT-82) übergeben, damit Smart Tools den Block Zahlungsanweisungen BG-16 mit Code 59 schreibt (fehlte bei Fiedler RE 2602571, Mustang BR-DE-1)")
    c.Add Array("1.23.0", "14.12.2026", "Neue Funktion", "Fiedler 14.12.2026: neue Einstellung Kundennummern ohne E-Rechnung (z. B. 1-5; 10000) für interne Belege wie Abfüllung, Haustrunk, Vernichtung, Barverkauf-Tagesbeleg: keine E-Rechnung, keine E-Mail, im Stapel erledigt; Leitweg-ID öffentlicher Auftraggeber in Spalte ZR-Nummer wird erkannt, Prüfziffer geprüft und als Käuferreferenz BT-10 übergeben")
    c.Add Array("1.22.0", "14.12.2026", "Neue Funktion", "G5 (Krug-Rückmeldung 14.12.2026): Käuferkennung ram:ID = Debitorennummer (Kundennummer) statt Käufer-GLN, da EN16931 nur eine Käuferkennung erlaubt; Skonto im G5-Format #SKONTO#TAGE=n#PROZENT=n.nn#BASISBETRAG=...# in BT-20 aus neuer Einstellung G5 Skonto (z. B. 14 Tage, 2 %), sofern die Rechnung keinen eigenen Skontotext hat; Prüfen warnt bei fehlender Kundennummer und fehlender oder unlesbarer Einstellung G5 Skonto")
    c.Add Array("1.21.0", "10.12.2026", "Neue Funktion", "REWE (e-documents@rewe-group.com): Betreff aus neuer Mailvorlage-Zeile Betreff REWE (Standard ZR-Buchungsbelege;{Kreditorennummer};, Einstellung REWE Kreditorennummer, zehnstellig), Dateiname der E-Rechnung beginnt mit Dokument_")
    c.Add Array("1.20.2", "10.12.2026", "Fehlerbehebung", "Stapelfenster: schon erzeugte Rechnungen zeigen Datum und Uhrzeit aus dem Verarbeitungsprotokoll statt früher; Hinweis nur, wenn an einem anderen Platz erzeugt")
    c.Add Array("1.20.1", "10.12.2026", "Fehlerbehebung", "Speicherfrage beim Schließen: läuft jetzt auch ohne zusätzliche Zeile in DieseArbeitsmappe; mit Zugriff auf das VBA-Projekt entscheidet nur die Code-Prüfsumme; bleibt die Frage, steht der Grund in der Statusleiste")
    c.Add Array("1.20.0", "10.12.2026", "Neue Funktion", "Sanduhr als Mauszeiger über Stapel- und Ablagefenster, solange eine Aktion läuft (Einlesen, Prüfen, E-Rechnung erzeugen, E-Mail)")
    c.Add Array("1.19.1", "10.12.2026", "Fehlerbehebung", "Nach dem automatischen Einfügen der Schaltfläche E-Rechnung anzeigen fragt Excel beim Schließen nach dem Speichern, damit sie erhalten bleibt")
    c.Add Array("1.19.0", "10.12.2026", "Neue Funktion", "Schaltfläche E-Rechnung anzeigen auf Start und Rechnung (vor E-Mail erstellen); ältere Mappen bekommen sie beim Start automatisch, die Schaltflächen darunter rücken nach unten")
    c.Add Array("1.18.2", "09.12.2026", "Fehlerbehebung", "Gemeinsamer Code mit PDF2E 1.46.0 / XL2E 1.37.0; abgelegte Datei steht im Protokoll, sonst keine Änderung")
    c.Add Array("1.18.1", "09.12.2026", "Fehlerbehebung", "Ablagefenster blinkt beim Einlesen und Erzeugen nicht mehr (wie Stapelfenster: während einer Aktion nicht aus- und einblenden)")
    c.Add Array("1.18.0", "09.12.2026", "Neue Funktion", "Stapelfenster: neue Schaltfläche E-Rechnung anzeigen (zwischen E-Rechnung erzeugen und E-Mail erstellen) öffnet die erzeugte E-Rechnung der markierten Zeile, auch früher erzeugte (Pfad aus dem Verarbeitungsprotokoll)")
    c.Add Array("1.17.0", "09.12.2026", "Neue Funktion", "Keine Meldung mehr nach E-Rechnung erzeugen (Dateiname in Statusleiste und Protokoll); Meldung nur mit neuer Einstellung Meldung nach E-Rechnung erzeugen = Ja. Testlauf (STUB) meldet sich weiterhin")
    c.Add Array("1.16.0", "09.12.2026", "Neue Funktion", "Stapelfenster ruhiger: bei neuem Stapel erscheint zuerst die Liste, die Zeilen werden dann nacheinander geprüft und sofort aktualisiert; während Einlesen, Prüfen, E-Rechnung erzeugen und E-Mail wird das Fenster nicht mehr aus- und eingeblendet (auch beim Klick auf eine andere Zeile)")
    c.Add Array("1.15.0", "09.12.2026", "Neue Funktion", "Keine Speicherfrage beim Schließen, wenn ein Backend eingetragen ist (Daten stehen in der Datenbank). Die Frage bleibt ohne Backend, nach einem Code-Import (Code-Stand seit Start geändert) und nach <Produkt>_Einrichten. Offener Stapel: Rückfrage, ob er für den nächsten Start gespeichert wird")
    c.Add Array("1.14.0", "09.12.2026", "Neue Funktion", "Stapelfenster-Code mit PDF2E/XL2E gemeinsam (keine Änderung im Verhalten); Rechnungsnummer im Stapel kommt aus der eingelesenen Rechnung")
    c.Add Array("1.13.0", "09.12.2026", "Neue Funktion", "Für Starter 1.3.0 (Update über das Internet, PR #26 zusammengeführt): Rückkehr zu einer Vorversion möglich, auch wenn eine neuere Version das Backend schon umgestellt hat (Systeminfo SchemaMinLesen, nur ergänzende Umstellungen gelten als verträglich); Makro VersionsdateiSchreiben (modEntwicklung) schreibt <Produkt>.version.txt für den Update-Ordner")
    c.Add Array("1.12.0", "09.12.2026", "Verbesserung", "Briefpapier als PDF (qpdf) und Umschalten auf Microsoft Print to PDF in das gemeinsame Modul modBriefpapierPdf verschoben (gleicher Code wie XL2E), Verhalten unverändert")
    c.Add Array("1.11.3", "09.12.2026", "Verbesserung", "Folgeseiten im PDF: nur Blatt-Zeile und Kunden-Nr./Rechnungsnummer/Datum, Lieferanschrift (Wir lieferten an) und Empfänger-ILN bis zur Spaltenüberschrift entfallen")
    c.Add Array("1.11.2", "09.12.2026", "Verbesserung", "Kopf der Folgeseiten und Vermerk PDF-Format per mail werden nicht mehr ausgeblendet, sondern gar nicht erst ins PDF-Blatt geschrieben")
    c.Add Array("1.11.1", "09.12.2026", "Fehlerbehebung", "Ausgeblendete Zeilen im PDF wurden wieder sichtbar, weil die Zeilenhöhe danach gesetzt wurde: betrifft den Vermerk PDF-Format per mail und den wiederholten Rechnungskopf (Anschrift) auf Folgeseiten")
    c.Add Array("1.11.0", "09.12.2026", "Neue Funktion", "Vermerk ""!!! PDF-Format per mail !!!"" aus dem Spool erscheint nicht mehr im PDF (Zeile ausgeblendet). Neue Einstellung Vermerk PDF per Mail ausblenden: Nein = Vermerk bleibt sichtbar, leer oder fehlend = ausblenden")
    c.Add Array("1.10.3", "09.12.2026", "Verbesserung", "Gemeinsamer Kern: SEPA-Lastschrift: Prüfen schreibt eine Info ins Protokoll, dass die IBAN des Kunden (BT-91) nicht in der E-Rechnung steht (nach EN 16931 optional, nur XRechnung-Pflicht BR-DE-31); keine Warnung, nicht im Stapelfenster")
    c.Add Array("1.10.2", "09.12.2026", "Verbesserung", "Einstellung qpdf-Pfad darf auch der Ordner sein (z. B. E:\TXT2E\qpdf), darin wird bin\qpdf.exe bzw. qpdf.exe gesucht")
    c.Add Array("1.10.1", "09.12.2026", "Verbesserung", "Einrichtung prüfen startet qpdf.exe --version zur Probe und zeigt die Version; startet qpdf nicht (fehlende DLL bzw. Visual-C++-Laufzeit, Virenschutz), Fehler mit Abhilfe")
    c.Add Array("1.10.0", "09.12.2026", "Neue Funktion", "Briefpapier als PDF: Einstellungen Briefpapier Seite 1 (PDF) und Briefpapier Folgeseiten (PDF). Excel erzeugt nur den Rechnungstext, qpdf.exe legt das Briefpapier-PDF darunter. Lage unabhängig von Drucker, Excel-Version und Bildschirmskalierung, Briefpapier bleibt Vektorgrafik. qpdf wird im Ordner qpdf neben der Programmmappe gesucht (oder Einstellung qpdf-Pfad). Fehlt etwas: Rückfrage, dann Briefpapier-Vorlage bzw. Briefkopf als Text. Einrichtung prüfen meldet fehlendes qpdf/Briefpapier")
    c.Add Array("1.9.0", "07.12.2026", "Neue Funktion", "Gemeinsamer Kern: SEPA-Lastschrift ohne Mandat auf der Rechnung: mit Einstellung Mandatsreferenz aus Kundennummer = Ja wird die Kundennummer Mandatsreferenz (BT-89), Einzugsdatum = Rechnungsdatum + Lastschrift Einzug nach (Tagen) (Vorgabe 5, längeres Zahlungsziel der Kondition hat Vorrang), Gläubiger-ID aus dem Blatt Brauerei; mehrere Lieferscheine (Feld f_Lieferscheine) als Freitext BT-22 mit Nummer und Datum; Prüfung meldet fehlende Gläubiger-ID mit Hinweis auf das Blatt Brauerei")
    c.Add Array("1.8.1", "07.12.2026", "Fehlerbehebung", "Vorgabe EDI: ""E-Mail erstellen"" legt nie einen Mailentwurf an, auch wenn die E-Rechnung mit ""Trotzdem erzeugen"" erstellt wurde")
    c.Add Array("1.8.0", "07.12.2026", "Neue Funktion", "Empfänger importieren (Makro TXT2E_EmpfaengerImportieren): Excel-Liste mit Spaltenköpfen wie im Blatt Empfaenger (mind. Kundennr.) einlesen; neue Kunden werden angefügt, bei vorhandenen nur leere Felder gefüllt, abweichende Werte als Warnung im Protokoll, nichts überschrieben; bei Mehrplatz direkt im Backend")
    c.Add Array("1.7.1", "07.12.2026", "Fehlerbehebung", "Spool 261201: Minus-Rechnung mit Überschrift GUTSCHRIFT wird automatisch Gutschrift 381 (Vorgabe GUTSCHRIFT dafür nicht nötig); Skonto-Basis = Summe der Warenpositionen ohne Aufschläge gilt als richtig (keine Fehlwarnung); ""Zahlungsziel: 25 Tage 2 % Skonto"" auch ohne Komma erkannt; Anschrift bei Überschrift GUTSCHRIFT bündig wie bei R E C H N U N G")
    c.Add Array("1.7.0", "07.12.2026", "Neue Funktion", "Gessner-Antworten: Hinweis auf Entgeltminderungen von der Rechnung als Freitext mit Code AAK; Bestellnummer (Be.Nr.) als BT-13; Zahlungsziel mit Skonto als strukturierte Skonto-Angabe (#SKONTO#, Basis ohne Pfand), nicht wenn der Skonto schon abgezogen ist; Belege ohne Betrag und ohne MwSt (Gratisware, Umtausch) mit 19 % und Summe 0; Vorgabe EDI (EDIFACT aus BSI, keine ZUGFeRD-Datei nötig); Vorgabe GUTSCHRIFT (Minus-Rechnung als Gutschrift 381 mit positiven Beträgen)")
    c.Add Array("1.5.1", "06.12.2026", "Fehlerbehebung", "Briefpapier-Vorlage in der Seitenlayout-Ansicht gespeichert: Die PDF-Mappe wird auf die Ansicht Normal umgeschaltet, Excel fragt nicht mehr nach der Spaltenbreite (breiter als eine Seite)")
    c.Add Array("1.5.0", "06.12.2026", "Neue Funktion", "Gratisware ohne Preis (z. B. 8003 Gessner Premium 30 l  1  30,000 mit ** gratis **) wird eigene Position mit Preis 0,00 und dem Vermerk (gratis) in der Bezeichnung, statt an die Position davor angehängt zu werden. Zahlungsziel: 18 Tage, 2 % Skonto wird Zahlungsfrist und Zahlungstext der E-Rechnung (Skonto nur als Text). Gemeinsamer Parser mit PDF2E 1.35.0")
    c.Add Array("1.4.1", "06.12.2026", "Verbesserung", "PDF: Für den Export schaltet TXT2E kurz auf den Drucker Microsoft Print to PDF um (und danach zurück), damit das Briefpapier auf jedem PC gleich liegt. Fehlt der Drucker, Info im Protokoll")
    c.Add Array("1.4.0", "06.12.2026", "Neue Funktion", "Neue Einstellung „Rückfrage bei erzeugter Rechnung“ (leer/Nein = keine Rückfrage, nur Info im Protokoll; Ja = immer; Andere Plätze = nur wenn an einem anderen Rechner erzeugt). Gilt beim Einlesen und beim Überschreiben einer vorhandenen E-Rechnung")
    c.Add Array("1.3.5", "06.12.2026", "Fehlerbehebung", "Briefpapier: Bildgröße der Folgeseiten wird nicht mehr auf A4 gesetzt, sondern aus der Vorlage übernommen (Excel vergrößert Kopfzeilenbilder beim PDF-Export um 2,5 %/5,1 %, beide Bilder in der Vorlage auf 20,48 x 28,26 cm). Vorgabe linker Rand 14 mm")
    c.Add Array("1.3.4", "06.12.2026", "Verbesserung", "PDF: Folgeseiten mit ÜBERTRAG werden an die vorige Seite gehängt, wenn alles auf eine Seite passt (wiederholter Kopf und Übertrag-Zeilen entfallen). Vorgabe unterer Rand 45 statt 29 mm, damit der Text nicht in die Fußzeile des Briefpapiers läuft")
    c.Add Array("1.3.3", "06.12.2026", "Verbesserung", "Rechnung schon erzeugt: Hinweis als Info statt Warnung, im Stapelfenster bleibt Geprüft OK (die Daten sind unverändert)")
    c.Add Array("1.3.2", "06.12.2026", "Verbesserung", "PDF: Leerzeilen zwischen den Anschriftzeilen (aus der Spool-Datei) entfallen. Hinweistexte Quellcode-Ordner und Anwendungslogo nennen TXT2E")
    c.Add Array("1.3.1", "06.12.2026", "Verbesserung", "PDF auf dem Briefpapier: Zeile 'An' entfällt, der Einzug aus der Spool-Datei wird entfernt, Anschrift und Tabelle stehen bündig mit der Absenderzeile. Neue Vorgaben: linker Rand 12 mm, Anschrift ab 55 mm")
    c.Add Array("1.3.0", "06.12.2026", "Neue Funktion", "Stapelfenster: Klick auf eine Rechnung lädt sie ins Blatt Rechnung, Doppelklick oder Schaltfläche Datei anzeigen öffnet ihre Teildatei im Editor. Schaltflächen in zwei Reihen (Nächste Rechnung, Ausgewählte laden, Datei anzeigen, Zurückstellen, Schließen / Alle neu prüfen, Prüfen, E-Rechnung erzeugen, E-Mail erstellen), damit die Rechnung im Fenster fertig bearbeitet werden kann")
    c.Add Array("1.2.6", "06.12.2026", "Fehlerbehebung", "Anschrift: gleiche Zeilen direkt hintereinander (z. B. zweimal 'Abteilung Streckenfaktura' bei EDEKA, RE 2603569) werden nur einmal übernommen")
    c.Add Array("1.2.5", "06.12.2026", "Fehlerbehebung", "Spool-/Layout-Kopf: Steht die Zeile mit Kunden-, Rechnungsnummer und Datum erst neben 'Wir lieferten an:' (z. B. EDEKA-Streckenrechnung RE 2603569), werden sie jetzt gelesen (bisher Fehler Rechnungsnummer/-datum fehlt). GLN ohne Beschriftung unter der Anschrift wird als GLN des Rechnungsempfängers bzw. Lieferorts übernommen")
    c.Add Array("1.2.4", "06.12.2026", "Fehlerbehebung", "Nicht zugeordnete Zeilen: ein Prozentsatz (z. B. 'Zahlungsziel: 30 Tage, 4,45 % Skonto') gilt nicht mehr als Betrag, keine Warnung mehr dafür")
    c.Add Array("1.2.3", "06.12.2026", "Fehlerbehebung", "Stapelfenster: Doppelklick wird wie beim Ablagefenster über die Hülle des Steuerelements verbunden. Protokoll meldet, ob der Doppelklick verbunden ist und ob er ankommt (Fehlersuche)")
    c.Add Array("1.2.2", "06.12.2026", "Neue Funktion", "Stapelfenster erscheint unter den Schaltflächen im Blatt Rechnung, linksbündig mit ihnen (Ablagefenster bleibt rechts daneben), statt links über den Rechnungsdaten")
    c.Add Array("1.2.1", "06.12.2026", "Fehlerbehebung", "Stapelfenster: Doppelklick lädt die Rechnung jetzt nach dem Ereignis (wie das Ablagefenster), damit Blatt Rechnung, Positionen und Protokoll die gewählte Rechnung zeigen. Lässt sich der Doppelklick nicht verbinden, steht der Grund im Protokoll")
    c.Add Array("1.2.0", "06.12.2026", "Neue Funktion", "Stapelfenster wie das Ablagefenster nur beim Blatt Rechnung sichtbar (bei anderen Blättern und anderen Mappen verborgen, Position bleibt). Schließen/X verbirgt es, bis Stapel anzeigen gedrückt wird; Stapel anzeigen wechselt ins Blatt Rechnung")
    c.Add Array("1.1.0", "06.12.2026", "Neue Funktion", "Stapelfenster: Doppelklick auf eine Rechnung lädt sie (wie Ausgewählte laden; neue Module clsStapelListe, modStapelKlasse). Neue Schaltfläche Prüfen im Fenster (wie Prüfen im Blatt Rechnung). Nach Prüfen wird die Liste nachgeführt (Geprüft, Hinweis, Betrag). Statt Häkchen und Pfeil (zeigte das ListView als ?) stehen OK, Warnung, Uhrzeit und > für die aktuelle Rechnung")
    c.Add Array("1.0.2", "06.12.2026", "Fehlerbehebung", "Leergut-Konto: Steht vor den Mengen noch ein Rest der Bezeichnung (z. B. '202 Fass 30,00 EU 1  37  2  39  2', RE 2603540), werden Lieferung und Rücknahme jetzt trotzdem erkannt. Bisher Warnung 'Pfand nicht in Lieferung und Rücknahme aufteilbar' und nur die Differenz als Position (Betrag war richtig)")
    c.Add Array("1.0.1", "06.12.2026", "Fehlerbehebung", "Backend-Pfad: Steht dort nur ein Ordner, gilt <Ordner>\TXT2E_Daten.accdb; fehlt die Endung, wird .accdb angehängt (Hinweis im Protokoll). Bisher legte Access die Datei mit Endung an und das Programm wollte danach den Ordner öffnen (Fehler 3051 beim Anlegen des Backends)")
    c.Add Array("1.0.0", "06.12.2026", "Erstversion", "Druckdatei (Spool) der BSI-Software einlesen: Codepage 437 und Druckersteuerung (ESC/P) entfernen, in Rechnungen aufteilen, Duplikate und Kopien ohne Rechnungsnummer überspringen. Eine Rechnung: Ablauf wie PDF2E/XL2E. Mehrere: Stapelfenster mit Vorprüfung aller Rechnungen, Bearbeitung einzeln nacheinander, Status Geprüft/E-Rechnung/E-Mail. PDF auf dem Briefpapier (Vorlage .xltx) oder mit Text-Briefkopf. Gemeinsamer Kern mit PDF2E 1.33.0 / XL2E 1.24.0")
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
    c.Add Array("1.37.3", "Sind im Stapelfenster schon erzeugte Rechnungen markiert, fragt 'E-Rechnung erzeugen' jetzt, ob sie erneut erzeugt werden sollen, statt sie auszulassen.")
    c.Add Array("1.37.2", "Ein Skonto auf einer Minus-Rechnung (Gutschrift an den Kunden, z. B. bei Rückware) wird jetzt richtig eingelesen. Bisher meldete die Prüfung dabei Abweichungen bei Warenwert, MwSt und Rechnungsbetrag.")
    c.Add Array("1.37.1", "Im Stapelfenster markiert Umschalt+Klick jetzt zuverlässig ab der zuletzt angeklickten Rechnung, nicht mehr manchmal ab der ersten Zeile.")
    c.Add Array("1.37.0", "Im Stapelfenster lassen sich mit Strg+Klick oder Umschalt+Klick mehrere Rechnungen markieren. 'Prüfen' prüft dann alle markierten, 'E-Rechnung erzeugen' erzeugt nach einer Rückfrage die E-Rechnungen für alle markierten, bei denen das möglich ist. Am Ende kommt eine Übersicht.")
    c.Add Array("1.36.19", "Steht auf einer Rechnung eine alte vierstellige Postleitzahl (z. B. '3502 Melsungen'), liest das Programm die Anschrift trotzdem ein und weist mit einer Warnung darauf hin. Die Postleitzahl bitte im Kundenstamm der Warenwirtschaft berichtigen.")
    c.Add Array("1.36.18", "Die Spaltenbreiten in den Blättern (z. B. Empfaenger, Einstellungen, Bankkonten) bleiben jetzt auch beim Wechsel zwischen den Blättern erhalten.")
    c.Add Array("1.36.17", "Geänderte Spaltenbreiten in den Blättern (z. B. Empfaenger) merkt sich das Programm jetzt je PC und Windows-Benutzer. Sie bleiben nach dem Schließen und nach einem Update erhalten.")
    c.Add Array("1.36.16", "Während alle Rechnungen eines Stapels geprüft werden, lassen sich Stapel- und Ablagefenster schon verschieben und in der Größe ändern. Excel selbst ist dabei kurz gesperrt, bis die Prüfung fertig ist.")
    c.Add Array("1.36.15", "Beim Programmstart kommt die Meldung 'Nicht genügend Speicher' nicht mehr.")
    c.Add Array("1.36.14", "Technische Spur, um eine Meldung beim Programmstart einzugrenzen. Für die Bedienung ändert sich nichts.")
    c.Add Array("1.36.13", "Beim Programmstart erscheinen Ablage- und Stapelfenster erst, wenn die Prüfung der Einrichtung fertig ist. Das soll die Meldung 'Nicht genügend Speicher' verhindern.")
    c.Add Array("1.36.12", "Ablage- und Stapelfenster merken sich ihre Lage jetzt je Bildschirm genau und sofort beim Verschieben. Einmal neu anordnen, dann bleibt die Lage.")
    c.Add Array("1.36.11", "Technische Vorsorge, damit das Programm auch mit weiteren Versionen sicher startet. Für die Bedienung ändert sich nichts.")
    c.Add Array("1.36.10", "Ablage- und Stapelfenster behalten ihre Lage und Größe jetzt auch nach einem Update.")
    c.Add Array("1.36.9", "Das Fenster mit den Neuerungen nach einem Update lässt sich jetzt größer ziehen, an der rechten oder unteren Kante oder an der Ecke. Der Text passt sich an, so ist er bei vielen Neuerungen besser zu lesen.")
    c.Add Array("1.36.8", "Im Stapelfenster lässt sich die Liste sortieren: einfach auf eine Spaltenüberschrift klicken, z. B. Name oder Betrag. Ein zweiter Klick dreht die Reihenfolge um. „Nächste Rechnung“ geht dann in dieser Reihenfolge weiter.")
    c.Add Array("1.36.7", "Beim Arbeiten mit dem Excel-Filter in den Stammdaten bleibt die Anzeige jetzt immer richtig, und eine verrutschte Zeile kann nicht mehr gespeichert werden.")
    c.Add Array("1.36.6", "Rechnungen mit mehreren Lieferscheinen und Rechnungen, bei denen ein Leergut-Konto auf null aufgeht, werden ohne Warnung verarbeitet. Alle Lieferscheinnummern stehen jetzt auch in der E-Rechnung.")
    c.Add Array("1.36.5", "Wer in den Stammdaten-Blättern (z. B. Empfaenger) mit dem Excel-Filter arbeitet, kann dabei keine anderen Einträge mehr versehentlich überschreiben. Neue Empfänger werden auch bei gesetztem Filter richtig unten angefügt, und der Filter bleibt nach dem Neuladen stimmig.")
    c.Add Array("1.36.4", "Im Blatt Empfaenger heißen die Spalten jetzt immer verständlich „Kunden-IBAN“, „Steuernummer“ und „E-Mail Gutschrift“ statt mit Kürzeln wie KIBAN oder StNr.")
    c.Add Array("1.36.3", "Einrichtung prüfen zeigt das Standard-Bankkonto und die Standard-Zahlungskondition jetzt auch direkt nach einem Update richtig an.")
    c.Add Array("1.36.2", "Im Fenster Neuerungen und im Blatt Versionshistorie steht bei neuen Versionen zusätzlich die Uhrzeit.")
    c.Add Array("1.36.1", "Im Fenster Neuerungen stehen die Änderungen jetzt nach Version und Datum gegliedert.")
    c.Add Array("1.36.0", "Nach einem Update zeigt das Programm einmal dieses Fenster mit den Neuerungen seit Ihrer bisherigen Version.")
    c.Add Array("1.35.11", "Sammelkunden im Stapel ohne wiederholte Meldung 'Die Änderung wurde NICHT gespeichert'. Lieferorte mit mehrzeiligem Namen, Leergut-Konten ohne Saldo-Spalten und Belege ohne Betrag werden richtig gelesen.")
    c.Add Array("1.35.10", "Zahlungsziele wie 'Monatsrechnung 30 Tage' oder '30Tage' werden jetzt richtig erkannt. Bisher stand in der E-Rechnung dann 'Zahlbar sofort'.")
    c.Add Array("1.35.9", "Gibt es im Blatt 'Bankkonten' nur ein Konto, gilt es automatisch als Standard, auch ohne x.")
    c.Add Array("1.35.8", "Das Briefpapier wird nicht mehr vom Virenschutz (z. B. Malwarebytes) blockiert.")
    c.Add Array("1.35.7", "")
    c.Add Array("1.35.6", "Updates können jetzt sicher über das Internet kommen. Der Betreuer muss dafür nicht mehr per Fernwartung kopieren.")
    c.Add Array("1.35.5", "")
    c.Add Array("1.35.4", "")
    c.Add Array("1.35.3", "Pfade mit unsichtbaren Zeichen am Anfang (z. B. beim Kopieren mitgekommen) werden jetzt richtig erkannt.")
    c.Add Array("1.35.2", "Das Ablagefenster überdeckt auf kleineren Bildschirmen nicht mehr die Schaltflächen.")
    c.Add Array("1.35.1", "Das Stapelfenster steht nach dem Wechsel auf einen anderen Bildschirm wieder an der richtigen Stelle.")
    c.Add Array("1.35.0", "Ablage- und Stapelfenster wandern mit, wenn Sie das Excel-Fenster verschieben, und verschwinden mit Excel beim Minimieren.")
    c.Add Array("1.34.0", "Neue Einstellung 'Pfand-Artikelnummer Basis': Pfandpositionen bekommen in der E-Rechnung die lange BSI-Artikelnummer (z. B. für REWE).")
    c.Add Array("1.33.11", "Lieferorte mit mehrzeiligem Namen, Leergut-Konten ohne Saldo-Spalten und Belege ohne Betrag (z. B. nur Leihgeräte zurück) werden richtig gelesen.")
    c.Add Array("1.33.10", "Sammelkunden: Beim Prüfen eines Stapels kommt die Meldung 'Die Änderung wurde NICHT gespeichert' nicht mehr bei jeder Rechnung.")
    c.Add Array("1.33.9", "Positionen mit Sternchen hinter dem Betrag (Preis mit Nachlass) werden jetzt gelesen. Bisher meldete die Prüfung zu niedrige Summen.")
    c.Add Array("1.33.8", "Die Dateiauswahl beim Einlesen öffnet den Ordner der zuletzt gewählten Datei. Fehlt das Ablagefenster unter Microsoft 365, nennt 'Einrichtung prüfen' Grund und Abhilfe.")
    c.Add Array("1.33.6", "Falsche Eingaben, Dateien oder Einstellungen führen nicht mehr zu Fehlerfenstern von Excel, sondern zu einer verständlichen Meldung. 'Einrichtung prüfen' zeigt ungültige Einstellungen.")
    c.Add Array("1.33.5", "Rückware mit Minus-Menge, aber positivem Betrag führt nicht mehr zum Fehler 'Menge x Preis'.")
    c.Add Array("1.33.4", "Beim E-Mail-Erstellen erscheint nicht mehr der Hinweis, man solle keine Zeilen löschen oder einfügen.")
    c.Add Array("1.33.3", "'E-Rechnung anzeigen' und 'E-Mail erstellen' sind nur noch aktiv, wenn die E-Rechnung als Datei wirklich vorhanden ist.")
    c.Add Array("1.33.2", "Stapelfenster: Ein Klick in die Liste lädt die Rechnung, die Schaltfläche 'Ausgewählte laden' entfällt.")
    c.Add Array("1.33.1", "Stapelfenster: Erledigte Rechnungen lassen sich nicht mehr zurückstellen.")
    c.Add Array("1.33.0", "Stapelfenster: Eine einzelne neue Datei wird an den offenen Stapel angehängt. Neue Schaltfläche 'Stapel leeren'.")
    c.Add Array("1.32.3", "")
    c.Add Array("1.32.2", "Excel lässt sich wieder normal schließen, die Fenster blinken dabei nicht mehr.")
    c.Add Array("1.32.1", "Stapelfenster: Grau markiert ist immer die gerade geladene Rechnung.")
    c.Add Array("1.32.0", "Ablage- und Stapelfenster lassen sich mit der Maus in der Größe ändern und merken sich Größe und Lage.")
    c.Add Array("1.31.0", "Stapelfenster: Bei sehr vielen Rechnungen fragt das Programm nach, statt still abzuschneiden. Die Einstellung heißt jetzt 'Stapel max. Rechnungen'.")
    c.Add Array("1.30.1", "Stapelfenster: Die Auswahl springt nach einem Klick auf eine Schaltfläche nicht mehr auf die erste Rechnung.")
    c.Add Array("1.30.0", "Neue Spalte 'E-Mail Gutschrift' im Blatt Empfaenger: Gutschriften können an eine eigene Adresse gehen.")
    c.Add Array("1.29.8", "")
    c.Add Array("1.29.7", "Aktionsnachlässe in Prozent (z. B. 'Aktion Eigenbier') werden als Nachlass in die E-Rechnung übernommen.")
    c.Add Array("1.29.6", "Gutschrift: Der Händler wird auch über die Steuernummer auf dem Beleg gefunden.")
    c.Add Array("1.29.5", "")
    c.Add Array("1.29.4", "")
    c.Add Array("1.29.3", "")
    c.Add Array("1.29.2", "")
    c.Add Array("1.29.1", "")
    c.Add Array("1.29.0", "Das Blatt Einstellungen ist alphabetisch sortiert.")
    c.Add Array("1.28.9", "Neue Einstellungen erscheinen automatisch im Blatt Einstellungen, mit Hinweis, wofür sie da sind.")
    c.Add Array("1.28.8", "Stapelfenster: Fehler- und Warnfarben sind auch in der Zeile der geladenen Rechnung zu sehen.")
    c.Add Array("1.28.7", "")
    c.Add Array("1.28.6", "Gutschrift: Wird der Händler erst nach dem Einlesen im Blatt Empfaenger ergänzt, findet 'Prüfen' ihn ohne neues Einlesen.")
    c.Add Array("1.28.5", "Gutschrift: Händler mit nur einer Steuernummer führen nicht mehr zu einem Fehler beim Erzeugen.")
    c.Add Array("1.28.4", "Jede eingelesene Spool-Datei ersetzt den Stapel, auch wenn sie nur eine Rechnung enthält.")
    c.Add Array("1.28.3", "Gutschrift ohne Nummer: Nummer von Hand eintragen, dann prüfen.")
    c.Add Array("1.28.2", "Eine Gutschrift-Textdatei erscheint im Stapelfenster.")
    c.Add Array("1.28.1", "")
    c.Add Array("1.28.0", "Die Blätter Empfaenger, Pfandartikel und Zahlungskonditionen sind sortiert (z. B. nach Kundennummer). Die Sortierung lässt sich einstellen.")
    c.Add Array("1.27.5", "Gutschrift: Das Einlesen bricht nicht mehr mit Fehler 91 ab.")
    c.Add Array("1.27.4", "Gutschrift: Fehlt der Händler im Blatt Empfaenger, meldet 'Prüfen' einen Fehler.")
    c.Add Array("1.27.3", "")
    c.Add Array("1.27.2", "Gutschrift: Im Blatt Empfaenger darf beim Händler die echte Kundennummer stehen.")
    c.Add Array("1.27.1", "Gutschrift ohne Kunden-IBAN: Zahlungsart Verrechnung, nur ein Hinweis statt Warnung.")
    c.Add Array("1.27.0", "Neu: Gutschriften der Treueaktion. Das Excel-Blatt als Text speichern und mit 'Spool einlesen' öffnen.")
    c.Add Array("1.26.4", "Fehlt die Kunden-IBAN bei Lastschrift, ist das nur noch ein Hinweis.")
    c.Add Array("1.26.3", "")
    c.Add Array("1.26.2", "Rechnungen ohne Warenwert (Gratisrechnung) führen nicht mehr zu einem Fehler.")
    c.Add Array("1.26.1", "")
    c.Add Array("1.26.0", "Schaltflächen ohne Wirkung sind grau, z. B. 'E-Mail erstellen', solange keine E-Rechnung da ist.")
    c.Add Array("1.25.1", "Interne Belege (Kundennummern ohne E-Rechnung) werden nicht mehr mit Fehlern geprüft.")
    c.Add Array("1.25.0", "Blatt Lieferorte mit Straße, PLZ, Ort und Land.")
    c.Add Array("1.24.1", "")
    c.Add Array("1.24.0", "Neue Spalte 'Kunden-IBAN' im Blatt Empfaenger. Bitte bei Lastschrift-Kunden eintragen.")
    c.Add Array("1.23.1", "Lastschrift wird in der E-Rechnung richtig als Zahlungsart 'Lastschrift' gekennzeichnet.")
    c.Add Array("1.23.0", "Neue Einstellung 'Kundennummern ohne E-Rechnung' für interne Belege. Leitweg-IDs öffentlicher Auftraggeber werden erkannt.")
    c.Add Array("1.22.0", "G5: Kundennummer und Skonto stehen so in der E-Rechnung, wie G5 es verlangt (neue Einstellung 'G5 Skonto').")
    c.Add Array("1.21.0", "REWE: Betreff und Dateiname der Mail passen zu den Vorgaben von REWE (neue Einstellung 'REWE Kreditorennummer').")
    c.Add Array("1.20.2", "")
    c.Add Array("1.20.1", "")
    c.Add Array("1.20.0", "Über Stapel- und Ablagefenster erscheint eine Sanduhr, solange eine Aktion läuft.")
    Set Neuerungen = c
End Function

' Vorlage in der Seitenlayout-Ansicht gespeichert: Excel fragt sonst beim Setzen
' breiter Spalten "Die von Ihnen ausgewählte Spaltenbreite ist breiter als eine
' Seite ..." (Frank 06.12.2026). Für den Export reicht die Ansicht Normal.
Private Sub NormalAnsicht(ByVal wb As Workbook)
    On Error Resume Next
    wb.Windows(1).View = xlNormalView
End Sub
