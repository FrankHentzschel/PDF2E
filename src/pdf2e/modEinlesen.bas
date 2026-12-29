Attribute VB_Name = "modEinlesen"
'==============================================================================
' Ablauf "Rechnung einlesen": Auswahl, Auslesen, Vorgaben, Prüfung.
' Auswahl und Auslesen der Quelle liefert das Produkt (modProdukt:
' QuelleAuswaehlen, QuelleEinlesen), der Rest ist für PDF2E und XL2E gleich.
'==============================================================================
Option Explicit

' Spalte "Vorgaben" im Blatt "Empfaenger" (z. B. REWE)
Public Const SP_E_VORGABEN As Long = 8
' Spalte "ZR-Nummer" im Blatt "Empfaenger" (G5-Zentralregulierung, BT-10)
Public Const SP_E_ZRNR As Long = 9
' Spalte "Warenempfänger-GLN" im Blatt "Empfaenger": Standard-GLN, wenn im Blatt
' "Lieferorte" für den Lieferort keine GLN steht (BT-71)
Public Const SP_E_WEGLN As Long = 10
' Spalte "Käufer-GLN" im Blatt "Empfaenger": GLN des Rechnungsempfängers (BT-46,
' Schema 0088), wenn sie nicht auf der Rechnung steht (z. B. Getränke Hoffmann)
Public Const SP_E_KGLN As Long = 11
' Spalte "Kunden-IBAN" im Blatt "Empfaenger": Konto des Kunden für die SEPA-Lastschrift
' (BT-91). Ohne sie schreibt Smart Tools keinen Block Zahlungsanweisungen BG-16 (ab 1.44.0)
Public Const SP_E_KIBAN As Long = 12
' Spalte "Steuernummer" im Blatt "Empfaenger" (ab PDF2E 1.55.0 / XL2E 1.47.0 / TXT2E 1.27.0):
' Steuernummer des Empfängers, wenn er bei einer Gutschrift nach § 14 Abs. 2 Satz 2 UStG
' (Typ 389) der Leistende ist (BT-32). Seine IBAN steht dann in der Spalte "Kunden-IBAN" (BT-84).
Public Const SP_E_STNR As Long = 13
' Spalte "E-Mail Gutschrift" im Blatt "Empfaenger" (ab PDF2E 1.58.0 / XL2E 1.50.0 / TXT2E 1.30.0):
' Adresse für Gutschriften (Typ 389 und 381). Leer = Adresse aus "E-Mail Rechnung".
Public Const SP_E_GSMAIL As Long = 14
' Anschriftspalten im Blatt "Lieferorte" (ab 1.45.0): Straße, PLZ, Ort, Land des
' Lieferorts. Beim Anlegen aus der Rechnung gefüllt; was der Anwender dort pflegt
' (z. B. fehlende PLZ bei "GW 77 Eibenstock, Schneeberger Str. 13c"), gilt beim
' nächsten Einlesen/Prüfen für die Lieferanschrift (BT-75, BT-78, BT-77, BT-80)
Public Const SP_LO_STRASSE As Long = 5
Public Const SP_LO_PLZ As Long = 6
Public Const SP_LO_ORT As Long = 7
Public Const SP_LO_LAND As Long = 8
Private Const G5_EMAIL_STANDARD As String = "g5.e-invoice@documents.sgh-net.de"
' Mitgliedsnummer aus der Anschrift der Rechnung ("Mitgl. Nr: 270 0040"), vom
' Parser gesetzt; wird beim Einlesen in die Spalte "ZR-Nummer" übernommen
Public ZRNummerRechnung As String
' Zahlungsfrist aus dem Rechnungstext ("Rechnung wird nach 27 Tagen auch ohne Mahnung
' fällig" = 27, "Zahlbar sofort rein netto!" = 0), vom Parser gesetzt; -1 = nicht
' gefunden. Wird beim Einlesen als Zahlungskondition übernommen (ZahlungszielUebernehmen)
Public ZielTageRechnung As Long
Public ZahlungstextRechnung As String
' Beleg trägt die Überschrift "GUTSCHRIFT" (vom Parser gesetzt, ab 1.37.1): eine
' Minus-Rechnung mit dieser Überschrift wird als Gutschrift (Typ 381) erzeugt
Public TitelGutschrift As Boolean
' Steuernummer des Empfängers laut Beleg (Gutschrift Typ 389, vom Leser gesetzt); wird beim
' Einlesen in die Spalte "Steuernummer" übernommen, wenn sie dort fehlt
Public StNrBeleg As String
Public Const BLATT_PFANDARTIKEL As String = "Pfandartikel"
' GLN je Lieferort (Warenempfänger), Schlüssel = Kunde / PLZ Ort, Straße
Public Const BLATT_LIEFERORTE As String = "Lieferorte"

' Eingabefelder, die vor jedem Einlesen geleert werden (Formelfelder fehlen bewusst)
Private Const FELDER_LEEREN As String = _
    "f_Quelldatei,f_RechNr,f_RechDatum,f_LSNr,f_LSDatum,f_KundenNr,f_KGLN,f_KName,f_KStrasse,f_KPLZ,f_KOrt," & _
    "f_KEmail,f_KUstId,f_LName,f_LZeile2,f_LPLZ,f_LOrt,f_LGLN,f_Marktnr,f_Kondition,f_Konto," & _
    "f_PDF_Warenwert,f_PDF_Pfand,f_PDF_Netto,f_PDF_MwSt,f_PDF_Brutto,f_Status,f_Ausgabedatei," & _
    "f_Mandat,f_GlaeubigerId,f_Einzug,f_Rundung,f_KZusatz,f_BestellNr,f_Hinweis,f_Lieferscheine,f_Zeitraum"

Public Sub RechnungEinlesen()
    If Not AktionBeginnen("Einlesen") Then Exit Sub
    On Error GoTo Fehler
    RechnungEinlesenAblauf
    ExcelZuruecksetzen
    AktionBeenden
    Exit Sub
Fehler:
    AktionFehler "Einlesen"
End Sub

Private Sub RechnungEinlesenAblauf()
    Dim pfad As String
    pfad = PfadBereinigt(QuelleAuswaehlen())
    If Len(pfad) = 0 Then Exit Sub
    If Not DateiVorhanden(pfad) Then
        MsgBox "Die Rechnung wurde nicht gefunden:" & vbLf & pfad & vbLf & vbLf & _
               "Wurde sie verschoben oder umbenannt, oder ist das Laufwerk nicht erreichbar?", vbExclamation, TOOL_NAME
        Exit Sub
    End If
    RechnungEinlesenPfad pfad, False
End Sub

' Rechnung aus einer Datei einlesen und prüfen. selbsttest = True (modSelbsttest):
' keine Rückfrage "schon erzeugt", Blatt Rechnung nicht aktivieren, Fehler
' an den Aufrufer weitergeben statt MsgBox (ab PDF2E 1.32.0 / XL2E 1.23.0)
Public Sub RechnungEinlesenPfad(ByVal pfad As String, ByVal selbsttest As Boolean)
    Dim info As String, protStart As Long, fremd As Boolean
    On Error GoTo Fehler
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    LastschriftFelderSicherstellen
    RundungFeldSicherstellen
    KZusatzFeldSicherstellen
    ZusatzfeldSicherstellen "f_BestellNr", "Bestellnummer", "BT-13, Bestellnummer des Kunden (z. B. Be.Nr. auf der Rechnung)"
    ZusatzfeldSicherstellen "f_Hinweis", "Hinweis Entgeltminderung", "BT-22 mit Code AAK, Text von der Rechnung"
    ZusatzfeldSicherstellen "f_Lieferscheine", "Lieferscheine", "Alle Lieferscheine mit Datum; ab 2 Lieferscheinen als Freitext (BT-22) in der E-Rechnung"
    ZusatzfeldSicherstellen "f_Zeitraum", "Leistungszeitraum", "BT-73/BT-74, z. B. 01.11.2026 - 30.11.2026 (Gutschrift einer Abrechnungsperiode)"
    FeldnamenPruefen
    ArbeitsblaetterLeeren
    Feld("f_Quelldatei").Value = pfad
    Protokoll "Info", "Einlesen: " & pfad

    StammdatenLaden                     ' Mehrplatz: aktueller Stand aus dem Backend (modDaten)
    ZRNummerRechnung = ""
    ZielTageRechnung = -1
    ZahlungstextRechnung = ""
    TitelGutschrift = False
    StNrBeleg = ""
    protStart = ThisWorkbook.Worksheets(BLATT_PROTOKOLL).Cells(ThisWorkbook.Worksheets(BLATT_PROTOKOLL).Rows.Count, 1).End(xlUp).Row
    QuelleEinlesen pfad
    KeineRechnungMelden pfad            ' fremde Datei gewählt: klare Meldung statt vieler Prüffehler (ab 1.61.6)
    NichtUebernommenAuswerten protStart  ' Zeilen, die der Parser nicht zuordnen konnte, sichtbar machen

    ' Wurde die Rechnung schon erzeugt (an diesem oder einem anderen Platz)?
    If Not selbsttest Then info = VerarbeitungInfo(CStr(Feld("f_RechNr").Value), fremd)
    If Len(info) > 0 Then
        If ErzeugtRueckfrage(fremd) Then        ' Einstellung "Rückfrage bei erzeugter Rechnung"
            Application.ScreenUpdating = True
            If MsgBox(info & vbLf & vbLf & "Trotzdem fortfahren?", vbYesNo + vbQuestion + vbDefaultButton2, TOOL_NAME) <> vbYes Then
                ArbeitsblaetterLeeren
                Protokoll "Info", "Abgebrochen: " & info
                Application.Calculation = xlCalculationAutomatic
                Exit Sub
            End If
            Application.ScreenUpdating = False
        End If
        Protokoll "Info", info & " Erneut eingelesen."   ' keine Warnung: die Daten sind unverändert
    End If

    Application.EnableEvents = False    ' Stammdaten schreibt VorgabenSetzen selbst ins Backend
    VorgabenSetzen
    Application.EnableEvents = True

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    RechnungPruefen
    If Not selbsttest Then
        ThisWorkbook.Worksheets(BLATT_RECHNUNG).Activate
        ProduktAufruf "StapelEingelesen"    ' TXT2E: Stapelfenster nachführen (modStapel)
    End If
    Exit Sub

Fehler:
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Dim txt As String
    txt = FehlerMitHinweis(Err.Number, Err.Description)
    Protokoll "Fehler", txt
    If selbsttest Then Err.Raise vbObjectError + 60, , txt
    MsgBox "Einlesen fehlgeschlagen:" & vbLf & txt, vbExclamation, TOOL_NAME
End Sub

' Ab PDF2E 1.31.0 / XL2E 1.20.0: Zeilen der Rechnung, die der Parser nicht
' zuordnen konnte ("Nicht übernommen: ..."), zählen. Steht darin ein Betrag
' (z. B. 12,50, kein Prozentsatz wie "4,45 % Skonto"), wird aus dem Info-Eintrag eine Warnung: dann fehlt evtl. etwas
' in der E-Rechnung (der Summenabgleich meldet das zusätzlich als Fehler, wenn
' es die Summen betrifft). Am Ende eine Zusammenfassung im Protokoll.
Private Sub NichtUebernommenAuswerten(ByVal abZeile As Long)
    Dim ws As Worksheet, z As Long, letzte As Long, n As Long, nBetrag As Long, txt As String, re As Object
    On Error GoTo Ende
    Set ws = ThisWorkbook.Worksheets(BLATT_PROTOKOLL)
    Set re = NeuesRegex("(^|[^\d,.])-?\d{1,3}(\.\d{3})*,\d{2}-?(?!\s*%)($|[^\d])")
    letzte = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For z = abZeile + 1 To letzte
        txt = CStr(ws.Cells(z, 3).Value)
        If CStr(ws.Cells(z, 2).Value) = "Info" And Left$(txt, 16) = "Nicht übernommen" Then
            n = n + 1
            If re.Test(txt) Then
                nBetrag = nBetrag + 1
                ws.Cells(z, 2).Value = "Warnung"
                ws.Cells(z, 3).Value = txt & "  [enthält einen Betrag: bitte prüfen, ob er in der E-Rechnung fehlt]"
            End If
        End If
    Next z
    If nBetrag > 0 Then
        Protokoll "Warnung", n & " Zeile(n) der Rechnung nicht zugeordnet, davon " & nBetrag & " mit Betrag (oben als Warnung markiert). " & _
                             "Bitte mit der Rechnung vergleichen; bei neuen Zeilenarten Betreuer informieren."
    ElseIf n > 0 Then
        Protokoll "Info", n & " Zeile(n) der Rechnung ohne Betrag nicht zugeordnet (Texte, oben im Protokoll)."
    End If
Ende:
End Sub

' Weder Rechnungsnummer noch Positionen erkannt: Die Datei ist vermutlich keine
' Rechnung aus der BSI-Software (falsche Datei gewählt, anderes Layout). Statt
' einer langen Fehlerliste der Prüfung eine klare Meldung (ab PDF2E 1.61.6 /
' XL2E 1.53.5 / TXT2E 1.33.6).
Private Sub KeineRechnungMelden(ByVal pfad As String)
    Dim ws As Worksheet
    If Len(Trim$(CStr(Feld("f_RechNr").Value))) > 0 Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    If ws.Cells(ws.Rows.Count, SP_TYP).End(xlUp).Row > 1 Then Exit Sub
    Err.Raise vbObjectError + 74, , "In der Datei wurde keine Rechnung erkannt (keine Rechnungsnummer, keine Positionen):" & vbLf & pfad & vbLf & vbLf & _
        "Ist es wirklich eine Rechnung aus der BSI-Software? Andere Dateien und geänderte Rechnungslayouts " & _
        "kann " & TOOL_NAME & " nicht lesen. Bei einem neuen Layout bitte den Betreuer informieren."
End Sub

Private Sub ArbeitsblaetterLeeren()
    Dim n As Variant, ws As Worksheet
    For Each n In Split(FELDER_LEEREN, ",")
        Feld(CStr(n)).ClearContents
    Next n
    Feld("f_RechArt").Value = "380"
    Feld("f_Waehrung").Value = "EUR"
    Feld("f_KLand").Value = "DE"
    Feld("f_LLand").Value = "DE"

    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    If ws.Cells(ws.Rows.Count, SP_TYP).End(xlUp).Row > 1 Then
        ws.Range(ws.Cells(2, SP_TYP), ws.Cells(ws.Rows.Count, SP_INFO)).ClearContents
    End If

    Set ws = ThisWorkbook.Worksheets(BLATT_PROTOKOLL)
    If ws.Cells(ws.Rows.Count, 1).End(xlUp).Row > 1 Then ws.Range("A2:C" & ws.Rows.Count).ClearContents
End Sub

' Felder für die SEPA-Lastschrift (ab PDF2E 1.8.0). Fehlen sie in einer älteren
' Mappe, werden sie unten im Blatt "Rechnung" angehängt.
Private Sub LastschriftFelderSicherstellen()
    Dim ws As Worksheet, z As Long, i As Long, namen As Variant, texte As Variant, hinweise As Variant

    namen = Array("f_Mandat", "f_GlaeubigerId", "f_Einzug")
    If NameVorhanden(namen(0)) And NameVorhanden(namen(1)) And NameVorhanden(namen(2)) Then Exit Sub
    texte = Array("Mandatsreferenz", "Gläubiger-ID", "Einzugsdatum")
    hinweise = Array("BT-89, aus der Rechnung", "BT-90, aus der Rechnung", "BT-9 bei Lastschrift (statt Fälligkeitsdatum)")

    Set ws = ThisWorkbook.Worksheets(BLATT_RECHNUNG)
    z = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 2
    ws.Cells(z, 1).Value = "SEPA-Lastschrift"
    ws.Cells(z, 1).Font.Bold = True
    For i = 0 To 2
        z = z + 1
        If Not NameVorhanden(CStr(namen(i))) Then
            ws.Cells(z, 1).Value = texte(i)
            ws.Cells(z, 2).Interior.Color = RGB(238, 238, 238)
            ws.Cells(z, 2).NumberFormat = IIf(i = 2, "DD.MM.YYYY", "@")
            ws.Cells(z, 3).Value = hinweise(i)
            ws.Cells(z, 3).Font.Italic = True
            ws.Cells(z, 3).Font.Color = RGB(119, 119, 119)
            ThisWorkbook.Names.Add name:=CStr(namen(i)), RefersTo:="='" & ws.name & "'!$B$" & z
        End If
    Next i
End Sub

' Feld für den Rundungsbetrag (BT-114, ab PDF2E 1.11.0). Fehlt es in einer älteren
' Mappe, wird es unten im Blatt "Rechnung" angehängt.
Private Sub RundungFeldSicherstellen()
    Dim ws As Worksheet, z As Long
    If NameVorhanden("f_Rundung") Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(BLATT_RECHNUNG)
    z = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 2
    ws.Cells(z, 1).Value = "Rundungsbetrag"
    ws.Cells(z, 2).Interior.Color = RGB(238, 238, 238)
    ws.Cells(z, 2).NumberFormat = "#,##0.00"
    ws.Cells(z, 3).Value = "BT-114, nur bei Bruttobeträgen (ENTHALTENE MWSt.)"
    ws.Cells(z, 3).Font.Italic = True
    ws.Cells(z, 3).Font.Color = RGB(119, 119, 119)
    ThisWorkbook.Names.Add name:="f_Rundung", RefersTo:="='" & ws.name & "'!$B$" & z
End Sub

' Feld für den Adresszusatz des Rechnungsempfängers (BT-51, ab PDF2E 1.16.0), z. B.
' "OT Groß Kienitz". Fehlt es in einer älteren Mappe, wird es unten im Blatt
' "Rechnung" angehängt.
Private Sub KZusatzFeldSicherstellen()
    Dim ws As Worksheet, z As Long
    If NameVorhanden("f_KZusatz") Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(BLATT_RECHNUNG)
    z = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 2
    ws.Cells(z, 1).Value = "Adresszusatz Empfänger"
    ws.Cells(z, 2).Interior.Color = RGB(238, 238, 238)
    ws.Cells(z, 2).NumberFormat = "@"
    ws.Cells(z, 3).Value = "BT-51, z. B. Ortsteil (OT ...), nicht Teil des Namens"
    ws.Cells(z, 3).Font.Italic = True
    ws.Cells(z, 3).Font.Color = RGB(119, 119, 119)
    ThisWorkbook.Names.Add name:="f_KZusatz", RefersTo:="='" & ws.name & "'!$B$" & z
End Sub

' Textfeld (ab PDF2E 1.36.0 / XL2E 1.26.0 / TXT2E 1.6.0, z. B. Bestellnummer,
' Hinweis Entgeltminderung). Fehlt es in einer älteren Mappe, wird es unten im
' Blatt "Rechnung" angehängt.
Private Sub ZusatzfeldSicherstellen(ByVal name As String, ByVal text As String, ByVal hinweis As String)
    Dim ws As Worksheet, z As Long
    If NameVorhanden(name) Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(BLATT_RECHNUNG)
    z = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 2
    ws.Cells(z, 1).Value = text
    ws.Cells(z, 2).Interior.Color = RGB(238, 238, 238)
    ws.Cells(z, 2).NumberFormat = "@"
    ws.Cells(z, 3).Value = hinweis
    ws.Cells(z, 3).Font.Italic = True
    ws.Cells(z, 3).Font.Color = RGB(119, 119, 119)
    ThisWorkbook.Names.Add name:=name, RefersTo:="='" & ws.name & "'!$B$" & z
End Sub

' Jeder Feldname (f_...) muss auf eine eigene Zelle zeigen. Zeigen zwei Namen auf
' dieselbe Zelle (z. B. nach Umbau der Mappe), landen Werte im falschen Feld,
' etwa der Kundenname in der USt-IdNr. Dann lieber mit klarer Meldung abbrechen.
Private Sub FeldnamenPruefen()
    Dim n As Variant, r As Range, adr As Object, meldung As String, k As String
    Set adr = CreateObject("Scripting.Dictionary")
    For Each n In Split(FELDER_LEEREN & ",f_RechArt,f_Waehrung,f_KLand,f_LLand,f_Faellig,f_Netto,f_MwSt,f_Brutto", ",")
        Set r = Nothing
        On Error Resume Next
        Set r = ThisWorkbook.Names(CStr(n)).RefersToRange
        On Error GoTo 0
        If r Is Nothing Then
            meldung = meldung & vbLf & n & ": fehlt oder zeigt ins Leere (#BEZUG!)"
        Else
            k = r.Worksheet.Name & "!" & r.Address(False, False)
            If adr.Exists(k) Then
                meldung = meldung & vbLf & n & " und " & adr(k) & " zeigen beide auf " & k
            Else
                adr.Add k, CStr(n)
            End If
        End If
    Next n
    If Len(meldung) > 0 Then
        Err.Raise vbObjectError + 30, , "Die Feldnamen im Blatt 'Rechnung' sind fehlerhaft (Formeln > Namens-Manager):" & _
                  meldung & vbLf & "Bitte die Mappe aus PDF2E.xlsx im ZIP neu aufbauen."
    End If
End Sub

' Blatt "Empfaenger": USt-IdNr. in Spalte D bereinigen. Steht dort der
' Kundenname (Spalte B), wird das Feld geleert; andere ungültige Werte werden
' gemeldet (die Prüfung verhindert dann das Erzeugen für diesen Kunden).
Private Sub EmpfaengerUStIdBereinigen()
    Dim wsE As Worksheet, z As Long, roh As String, neu As String, meldung As String
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    For z = 2 To wsE.Cells(wsE.Rows.Count, 1).End(xlUp).Row
        If Not IsError(wsE.Cells(z, 4).Value) Then
            roh = CStr(wsE.Cells(z, 4).Value)
            If Len(Trim$(roh)) > 0 Then
                neu = UStIdBereinigt(roh)
                meldung = UStIdFehler(neu)
                If Len(meldung) > 0 And neu = UStIdBereinigt(wsE.Cells(z, 2).Value) Then
                    wsE.Cells(z, 4).ClearContents
                    ZeileSpeichern "Empfaenger", z
                    Protokoll "Warnung", "Empfänger " & wsE.Cells(z, 1).Value & ": In der Spalte USt-IdNr. stand der Kundenname '" & _
                                         roh & "'. Feld geleert, bei Bedarf die richtige USt-IdNr. eintragen."
                ElseIf Len(meldung) > 0 Then
                    Protokoll "Warnung", "Empfänger " & wsE.Cells(z, 1).Value & ", USt-IdNr.: " & meldung
                ElseIf neu <> roh Then
                    wsE.Cells(z, 4).NumberFormat = "@"
                    wsE.Cells(z, 4).Value = neu
                    ZeileSpeichern "Empfaenger", z
                End If
            End If
        End If
    Next z
End Sub

' Bankkonto, Zahlungskondition und E-Mail aus dem Blatt "Empfaenger",
' sonst die mit "x" markierten Standard-Einträge
Private Sub VorgabenSetzen()
    Dim wsE As Worksheet, z As Long
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    EmpfaengerUStIdBereinigen
    z = TabellenZeile("Empfaenger", EmpfaengerSchluessel())

    If z > 0 Then
        If Len(EmpfaengerMail(wsE, z)) > 0 Then Feld("f_KEmail").Value = EmpfaengerMail(wsE, z)
        EmpfaengerUStIdAbgleichen z
        Feld("f_Konto").Value = wsE.Cells(z, 5).Value
        Feld("f_Kondition").Value = wsE.Cells(z, 6).Value
    End If

    If Len(Feld("f_Konto").Value) = 0 Then
        z = StandardBankkontoZeile()
        If z > 0 Then Feld("f_Konto").Value = ThisWorkbook.Worksheets("Bankkonten").Cells(z, 1).Value
    End If
    If Len(Feld("f_Kondition").Value) = 0 Then
        z = StandardZeile("Zahlungskonditionen", 4)
        If z > 0 Then Feld("f_Kondition").Value = ThisWorkbook.Worksheets("Zahlungskonditionen").Cells(z, 1).Value
    End If

    If TabellenZeile("Empfaenger", EmpfaengerSchluessel()) = 0 Then EmpfaengerAnlegen
    ZahlungszielUebernehmen
    GlaeubigerIdUebernehmen
    MandatAusKundennummer
    ReweErkennen
    EdekaErkennen
    GutschriftSetzen                    ' vor G5: Typ 381 steht dann fest (Mailadresse 'E-Mail Gutschrift')
    GutschriftMailSetzen
    G5VorgabenSetzen                    ' G5: zentrale Adresse hat Vorrang
    StNrUebernehmen
    PfandartikelAnlegen
    KaeuferGlnSetzen
    LieferortGlnSetzen
End Sub

' Vor jeder Prüfung: Was der Anwender nach dem Einlesen im Blatt "Empfaenger"
' nachgetragen hat (USt-IdNr., E-Mail, Konto, Kondition), in leere Felder des
' Blatts "Rechnung" übernehmen. Von Hand im Blatt "Rechnung" Eingetragenes bleibt.
' USt-IdNr. zwischen Rechnung und Blatt "Empfaenger" abgleichen:
' - im Blatt leer, auf der Rechnung gültig: ins Blatt übernehmen (z. B. P.IVA bei
'   Empfängern, die vor PDF2E 1.19.0 angelegt wurden)
' - im Blatt gefüllt: gilt der Eintrag im Blatt (wie bisher); weicht die Rechnung ab,
'   Warnung im Protokoll
Private Sub EmpfaengerUStIdAbgleichen(ByVal z As Long)
    Dim wsE As Worksheet, blatt As String, rechnung As String
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    blatt = UStIdBereinigt(CStr(wsE.Cells(z, 4).Value))
    rechnung = UStIdBereinigt(CStr(Feld("f_KUstId").Value))
    If Len(blatt) = 0 Then
        If Len(rechnung) > 0 And Len(UStIdFehler(rechnung)) = 0 Then
            wsE.Cells(z, 4).NumberFormat = "@"
            wsE.Cells(z, 4).Value = rechnung
            ZeileSpeichern "Empfaenger", z
            Protokoll "Info", "USt-IdNr. " & rechnung & " von der Rechnung ins Blatt 'Empfaenger' übernommen (Empfänger " & wsE.Cells(z, 1).Value & ")."
        End If
        Exit Sub
    End If
    If Len(rechnung) > 0 And rechnung <> blatt Then
        Protokoll "Warnung", "USt-IdNr. auf der Rechnung (" & rechnung & ") weicht vom Blatt 'Empfaenger' ab (" & blatt & _
                             "). Verwendet wird die aus dem Blatt; bei Bedarf dort korrigieren."
    End If
    Feld("f_KUstId").Value = "'" & blatt
End Sub

Public Sub EmpfaengerNachtragen()
    Dim wsE As Worksheet, z As Long
    ' Gutschrift (TXT2E): Händler erst nach dem Einlesen im Blatt Empfaenger ergänzt? Dann
    ' beim Prüfen erneut über den Namen suchen, ohne neu einzulesen (ab 1.56.4 / 1.48.4 / 1.28.6)
    If Len(Trim$(CStr(Feld("f_KundenNr").Value))) = 0 And IstSelbstGutschrift() Then ProduktAufruf "GutschriftHaendlerNachsuchen"
    If Len(Trim$(CStr(Feld("f_KundenNr").Value))) = 0 Then Exit Sub
    z = TabellenZeile("Empfaenger", EmpfaengerSchluessel())
    If z = 0 Then Exit Sub
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    If Len(Trim$(CStr(Feld("f_KUstId").Value))) = 0 And Len(Trim$(CStr(wsE.Cells(z, 4).Value))) > 0 Then
        Feld("f_KUstId").Value = "'" & UStIdBereinigt(wsE.Cells(z, 4).Value)
        Protokoll "Info", "USt-IdNr. aus dem Blatt 'Empfaenger' übernommen: " & UStIdBereinigt(wsE.Cells(z, 4).Value)
    End If
    If Len(Trim$(CStr(Feld("f_KEmail").Value))) = 0 And Len(EmpfaengerMail(wsE, z)) > 0 Then Feld("f_KEmail").Value = EmpfaengerMail(wsE, z)
    If Len(Trim$(CStr(wsE.Cells(z, 5).Value))) > 0 And Len(Trim$(CStr(Feld("f_Konto").Value))) = 0 Then Feld("f_Konto").Value = wsE.Cells(z, 5).Value
    If Len(Trim$(CStr(wsE.Cells(z, 6).Value))) > 0 And Len(Trim$(CStr(Feld("f_Kondition").Value))) = 0 Then Feld("f_Kondition").Value = wsE.Cells(z, 6).Value
    KaeuferGlnSetzen
    LieferortGlnNachtragen
    MandatAusKundennummer
End Sub

' Lastschrift laut Zahlungskondition, aber keine Mandatsreferenz auf der Rechnung
' (ab PDF2E 1.39.0 / XL2E 1.29.0, Fiedler 07.12.2026: Mandatsreferenz = Kundennummer,
' Einzug wenige Tage nach dem Rechnungsdatum). Nur mit Einstellung
' "Mandatsreferenz aus Kundennummer" = Ja:
'   f_Mandat     = Kundennummer
'   f_Einzug     = Rechnungsdatum + "Lastschrift Einzug nach (Tagen)" (Vorgabe 5);
'                  hat die Zahlungskondition ein längeres Zahlungsziel, gilt dieses
'   f_GlaeubigerId aus dem Blatt "Brauerei" (Zeile "Gläubiger-ID")
' Ein Einzugsdatum, das schon im Feld steht (z. B. von Hand), bleibt.
Private Sub MandatAusKundennummer()
    Dim kd As String, tage As Long, ziel As Long, kz As Long, v As String
    If IstLastschrift() Then Exit Sub
    If Not KonditionLastschrift() Then Exit Sub
    If UCase$(Trim$(EinstellungOderLeer("Mandatsreferenz aus Kundennummer"))) <> "JA" Then Exit Sub
    kd = Trim$(CStr(Feld("f_KundenNr").Value))
    If Len(kd) = 0 Then Exit Sub

    Feld("f_Mandat").Value = "'" & kd
    If Len(Trim$(CStr(Feld("f_GlaeubigerId").Value))) = 0 And Len(GlaeubigerId()) > 0 Then
        Feld("f_GlaeubigerId").Value = "'" & GlaeubigerId()
    End If
    If Not IsDate(Feld("f_Einzug").Value) And IsDate(Feld("f_RechDatum").Value) Then
        v = Trim$(EinstellungOderLeer("Lastschrift Einzug nach (Tagen)"))
        If IsNumeric(v) Then tage = CLng(v) Else tage = 5
        kz = TabellenZeile("Zahlungskonditionen", CStr(Feld("f_Kondition").Value))
        If kz > 0 Then ziel = CLng(Val(CStr(ThisWorkbook.Worksheets("Zahlungskonditionen").Cells(kz, 3).Value)))
        If ziel > tage Then tage = ziel
        Feld("f_Einzug").Value = CDate(Feld("f_RechDatum").Value) + tage
    End If
    Protokoll "Info", "SEPA-Lastschrift: Mandatsreferenz = Kundennummer " & kd & _
                      IIf(IsDate(Feld("f_Einzug").Value), ", Einzug am " & Format$(Feld("f_Einzug").Value, "dd.mm.yyyy"), "") & _
                      " (Einstellung 'Mandatsreferenz aus Kundennummer')."
End Sub

' Käufer-GLN (BT-46) aus dem Blatt "Empfaenger" (Spalte "Käufer-GLN"), wenn die
' Rechnung selbst keine RE-GLN enthält. Eine GLN auf der Rechnung hat Vorrang.
Private Sub KaeuferGlnSetzen()
    Dim gln As String
    gln = EmpfaengerKGLN()
    If Len(gln) = 0 Then Exit Sub
    If Len(Trim$(CStr(Feld("f_KGLN").Value))) = 0 Then
        Feld("f_KGLN").Value = "'" & gln
        Protokoll "Info", "Käufer-GLN aus dem Blatt 'Empfaenger' übernommen: " & gln
    ElseIf Replace(Trim$(CStr(Feld("f_KGLN").Value)), " ", "") <> gln Then
        Protokoll "Warnung", "Käufer-GLN im Blatt 'Empfaenger' (" & gln & ") weicht von der GLN auf der Rechnung (" & _
                             Feld("f_KGLN").Value & ") ab. Verwendet wird die GLN der Rechnung."
    End If
End Sub

' Adresszusatz des Rechnungsempfängers (BT-51), leer = keiner oder ältere Mappe
Public Function EmpfaengerZusatz() As String
    If NameVorhanden("f_KZusatz") Then EmpfaengerZusatz = Trim$(CStr(Feld("f_KZusatz").Value))
End Function

' Käufer-GLN des aktuellen Empfängers (Blatt "Empfaenger"), leer = keine
Public Function EmpfaengerKGLN() As String
    Dim z As Long
    On Error Resume Next
    z = TabellenZeile("Empfaenger", EmpfaengerSchluessel())
    Select Case CStr(ThisWorkbook.Worksheets("Empfaenger").Cells(1, SP_E_KGLN).Value)
        Case "Käufer-GLN", "KGLN"
        Case Else: Exit Function                ' ältere Mappe ohne die Spalte
    End Select
    If z > 0 Then EmpfaengerKGLN = Replace(Trim$(CStr(ThisWorkbook.Worksheets("Empfaenger").Cells(z, SP_E_KGLN).Value)), " ", "")
End Function

' Name des Warenempfängers (BT-70) aus dem Blatt "Lieferorte", Spalte "Name",
' sofern dort gepflegt (z. B. "Getränke Hoffmann" statt der Firmierung des
' Rechnungsempfängers).
Private Sub LieferortNameSetzen(ByVal z As Long)
    Dim name As String
    If z <= 0 Then Exit Sub
    name = Trim$(CStr(ThisWorkbook.Worksheets(BLATT_LIEFERORTE).Cells(z, 2).Value))
    If Len(name) = 0 Or name = Trim$(CStr(Feld("f_LName").Value)) Then Exit Sub
    Feld("f_LName").Value = name
    Protokoll "Info", "Name des Lieferorts aus dem Blatt '" & BLATT_LIEFERORTE & "': " & name
End Sub

' Zeile des Lieferorts im Blatt "Lieferorte": zuerst über den Schlüssel aus der Rechnung;
' hat der Anwender dort Straße/PLZ/Ort gepflegt und wurden sie schon übernommen, über
' Kundennummer und die Anschriftspalten.
Private Function LieferortZeileSuchen() As Long
    Dim z As Long, ws As Worksheet, praefix As String
    On Error Resume Next
    z = TabellenZeile(BLATT_LIEFERORTE, LieferortSchluessel())
    If z = 0 Then z = TabellenZeile(BLATT_LIEFERORTE, LieferortSchluessel(True))
    If z = 0 Then
        Set ws = ThisWorkbook.Worksheets(BLATT_LIEFERORTE)
        If ws Is Nothing Then Exit Function
        If CStr(ws.Cells(1, SP_LO_STRASSE).Value) <> "Straße" And CStr(ws.Cells(1, SP_LO_STRASSE).Value) <> "Strasse" Then Exit Function
        praefix = EmpfaengerSchluessel() & " / "
        For z = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
            If Left$(CStr(ws.Cells(z, 1).Value), Len(praefix)) = praefix Then
                If Trim$(CStr(ws.Cells(z, SP_LO_STRASSE).Value)) = Trim$(CStr(Feld("f_LZeile2").Value)) And _
                   Trim$(CStr(ws.Cells(z, SP_LO_ORT).Value)) = Trim$(CStr(Feld("f_LOrt").Value)) Then Exit For
            End If
        Next z
        If z > ws.Cells(ws.Rows.Count, 1).End(xlUp).Row Then z = 0
    End If
    LieferortZeileSuchen = z
End Function

' Anschrift des Lieferorts aus dem Blatt "Lieferorte": gepflegte Werte haben Vorrang
' vor der Rechnung (ab 1.45.0)
Private Sub LieferortAnschriftSetzen(ByVal z As Long)
    Dim ws As Worksheet
    If z <= 0 Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(BLATT_LIEFERORTE)
    If CStr(ws.Cells(1, SP_LO_PLZ).Value) <> "PLZ" Then Exit Sub
    LieferortFeldAusBlatt ws, z, SP_LO_STRASSE, "f_LZeile2", "Straße"
    LieferortFeldAusBlatt ws, z, SP_LO_PLZ, "f_LPLZ", "PLZ"
    LieferortFeldAusBlatt ws, z, SP_LO_ORT, "f_LOrt", "Ort"
    LieferortFeldAusBlatt ws, z, SP_LO_LAND, "f_LLand", "Land"
End Sub

Private Sub LieferortFeldAusBlatt(ByVal ws As Worksheet, ByVal z As Long, ByVal sp As Long, ByVal feldName As String, ByVal text As String)
    Dim v As String
    v = Trim$(CStr(ws.Cells(z, sp).Value))
    If Len(v) = 0 Or v = Trim$(CStr(Feld(feldName).Value)) Then Exit Sub
    Feld(feldName).Value = "'" & v
    Protokoll "Info", text & " des Lieferorts aus dem Blatt '" & BLATT_LIEFERORTE & "': " & v
End Sub

' GLN, die erst nach dem Einlesen im Blatt "Lieferorte" eingetragen wurde
' und Name/PLZ des Lieferorts, falls dort gepflegt
Private Sub LieferortGlnNachtragen()
    Dim z As Long, gln As String
    If Len(Trim$(CStr(Feld("f_LOrt").Value))) > 0 Then
        LieferorteSicherstellen
        z = LieferortZeileSuchen()
        On Error Resume Next
        If z > 0 Then gln = Replace(Trim$(CStr(ThisWorkbook.Worksheets(BLATT_LIEFERORTE).Cells(z, 3).Value)), " ", "")
        On Error GoTo 0
        LieferortNameSetzen z
        LieferortAnschriftSetzen z
        If Len(Trim$(CStr(Feld("f_LGLN").Value))) > 0 Then Exit Sub
        If Len(gln) > 0 Then
            Feld("f_LGLN").Value = "'" & gln
            Protokoll "Info", "GLN des Lieferorts aus dem Blatt '" & BLATT_LIEFERORTE & "' übernommen: " & gln
            Exit Sub
        End If
    End If
    StandardWEGLNSetzen
End Sub

' Neuen Rechnungsempfänger mit den aktuellen Vorgaben ins Blatt "Empfaenger"
' übernehmen, damit der Anwender nichts von Hand anlegen muss. Abweichende
' Vorgaben (Konto, Kondition, E-Mail) werden dort nur bei Bedarf eingetragen.
Private Sub EmpfaengerAnlegen()
    Dim wsE As Worksheet, z As Long
    If Len(CStr(Feld("f_KundenNr").Value)) = 0 Then Exit Sub
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    z = wsE.Cells(wsE.Rows.Count, 1).End(xlUp).Row + 1
    wsE.Cells(z, 1).NumberFormat = "@"
    wsE.Cells(z, 1).Value = Trim$(EmpfaengerSchluessel())    ' wie im Backend (ab 1.61.10)
    wsE.Cells(z, 2).Value = Feld("f_KName").Value
    wsE.Cells(z, 3).Value = Feld("f_KEmail").Value
    ' USt-IdNr. nur, wenn sie wie eine aussieht (nie Name o. Ä. aus einem falsch verknüpften Feld)
    If Len(UStIdFehler(UStIdBereinigt(Feld("f_KUstId").Value))) = 0 Then
        wsE.Cells(z, 4).NumberFormat = "@"
        wsE.Cells(z, 4).Value = UStIdBereinigt(Feld("f_KUstId").Value)
    End If
    ' Konto und Kondition bleiben leer = es gilt der jeweilige Standard-Eintrag
    wsE.Cells(z, 7).Value = "Automatisch angelegt am " & Format$(Date, "dd.mm.yyyy") & _
                            " aus RE " & Feld("f_RechNr").Value & " - Konto/Kondition leer = Standard"
    wsE.Range(wsE.Cells(z, 1), wsE.Cells(z, SP_E_VORGABEN)).Interior.Color = RGB(255, 248, 225)
    ZeileSpeichern "Empfaenger", z
    Protokoll "Info", "Neuer Empfänger " & EmpfaengerSchluessel() & " (" & Feld("f_KName").Value & _
                      ") im Blatt 'Empfaenger' angelegt. Abweichendes Konto oder Kondition dort eintragen."
End Sub

' Zahlungsfrist von der Rechnung (ZielTageRechnung, ab 1.26.0) als Zahlungskondition:
' - passt die Standard-Kondition (gleiches Zahlungsziel, keine Lastschrift), bleibt sie
' - sonst Kondition mit gleichem Text und gleichem Zahlungsziel im Blatt
'   "Zahlungskonditionen" suchen, fehlt sie, dort anlegen (ohne Standard-x)
' - beim Empfänger hinterlegen, wenn dort keine Kondition steht
' - steht dort schon eine, gilt das Blatt; weicht deren Zahlungsziel ab: Warnung
' Bei SEPA-Lastschrift laut Rechnung (Mandat) bleibt alles wie bisher.
Private Sub ZahlungszielUebernehmen()
    Dim wsE As Worksheet, wsK As Worksheet, zE As Long, zK As Long, tage As Long
    Dim blatt As String, kond As String
    If ZielTageRechnung < 0 Or Len(ZahlungstextRechnung) = 0 Then Exit Sub
    If IstLastschrift() Then Exit Sub
    tage = ZielTageRechnung + FristZusatztage()
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    Set wsK = ThisWorkbook.Worksheets("Zahlungskonditionen")

    zE = TabellenZeile("Empfaenger", EmpfaengerSchluessel())
    If zE > 0 Then blatt = Trim$(CStr(wsE.Cells(zE, 6).Value))
    If Len(blatt) > 0 Then
        zK = TabellenZeile("Zahlungskonditionen", blatt)
        If zK > 0 Then
            If CLng(Val(CStr(wsK.Cells(zK, 3).Value))) = tage Then Exit Sub
        End If
        Protokoll "Warnung", "Zahlungsfrist laut Rechnung ('" & ZahlungstextRechnung & "', " & tage & " Tage) passt nicht zur Kondition '" & _
                             blatt & "' im Blatt 'Empfaenger'. Verwendet wird die Kondition aus dem Blatt; bei Bedarf dort ändern."
        Exit Sub
    End If

    ' Standard-Kondition mit gleichem Zahlungsziel (keine Lastschrift): bleibt, nichts anlegen
    zK = StandardZeile("Zahlungskonditionen", 4)
    If zK > 0 Then
        If CLng(Val(CStr(wsK.Cells(zK, 3).Value))) = tage And _
           InStr(1, wsK.Cells(zK, 1).Value & " " & wsK.Cells(zK, 2).Value, "Lastschrift", vbTextCompare) = 0 And _
           InStr(1, ZahlungstextRechnung, "Lastschrift", vbTextCompare) = 0 Then Exit Sub   ' Lastschrift laut Rechnung: eigene Kondition (XL2E 1.16.4)
    End If

    zK = KonditionSuchen(ZahlungstextRechnung, tage)
    If zK = 0 Then zK = KonditionAnlegen(ZahlungstextRechnung, tage)
    kond = CStr(wsK.Cells(zK, 1).Value)
    Feld("f_Kondition").Value = kond
    If zE > 0 Then
        wsE.Cells(zE, 6).Value = kond
        ZeileSpeichern "Empfaenger", zE
        Protokoll "Info", "Zahlungskondition '" & kond & "' (laut Rechnung) beim Empfänger " & EmpfaengerSchluessel() & " im Blatt 'Empfaenger' hinterlegt."
    Else
        Protokoll "Info", "Zahlungskondition '" & kond & "' laut Rechnung verwendet."
    End If
End Sub

' Gläubiger-ID von der Rechnung (SEPA-Lastschrift, ab 1.26.1) ins Blatt "Brauerei",
' Zeile "Gläubiger-ID": fehlt die Zeile, wird sie angelegt; ist sie leer, gefüllt.
' Steht dort eine andere, gilt das Blatt nicht für diese Rechnung (die der Rechnung
' geht in die E-Rechnung), Warnung im Protokoll.
Private Sub GlaeubigerIdUebernehmen()
    Dim ws As Worksheet, z As Long, id As String, blatt As String
    If Not NameVorhanden("f_GlaeubigerId") Then Exit Sub
    id = UCase$(Replace(Trim$(CStr(Feld("f_GlaeubigerId").Value)), " ", ""))
    If Mid$(id, 5, 3) <> "ZZZ" Then Exit Sub            ' Form DEppZZZnnnnnnnnnnn
    Set ws = ThisWorkbook.Worksheets("Brauerei")
    z = TabellenZeile("Brauerei", "Gläubiger-ID")
    If z = 0 Then
        z = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
        ws.Cells(z, 1).Value = "Gläubiger-ID"
        ws.Cells(z, 3).Value = "BT-90, SEPA-Gläubiger-ID; automatisch aus RE " & Feld("f_RechNr").Value
    End If
    blatt = UCase$(Replace(Trim$(CStr(ws.Cells(z, 2).Value)), " ", ""))
    If Len(blatt) = 0 Then
        ws.Cells(z, 2).NumberFormat = "@"
        ws.Cells(z, 2).Value = id
        ZeileSpeichern "Brauerei", z
        Protokoll "Info", "Gläubiger-ID " & id & " von der Rechnung ins Blatt 'Brauerei' übernommen."
    ElseIf blatt <> id Then
        Protokoll "Warnung", "Gläubiger-ID auf der Rechnung (" & id & ") weicht vom Blatt 'Brauerei' ab (" & blatt & _
                             "). In die E-Rechnung geht die der Rechnung; bei Bedarf das Blatt korrigieren."
    End If
End Sub

' Zusätzliche Tage zur Frist "nach n Tagen fällig": Einstellung "Zahlungsfrist Zusatztage"
' (fehlt oder leer = 0, also Rechnungsdatum + n). Mit 1 wird Rechnungsdatum + n + 1 gerechnet.
Private Function FristZusatztage() As Long
    Dim v As String
    v = Trim$(EinstellungOderLeer("Zahlungsfrist Zusatztage"))
    If IsNumeric(v) Then FristZusatztage = CLng(v)
End Function

' Zeile im Blatt "Zahlungskonditionen" mit diesem Zahlungstext und Zahlungsziel, 0 = keine
Private Function KonditionSuchen(ByVal text As String, ByVal tage As Long) As Long
    Dim ws As Worksheet, z As Long
    Set ws = ThisWorkbook.Worksheets("Zahlungskonditionen")
    For z = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If Len(Trim$(CStr(ws.Cells(z, 1).Value))) > 0 Then
            If StrComp(TextNormal(ws.Cells(z, 2).Value), TextNormal(text), vbTextCompare) = 0 And _
               CLng(Val(CStr(ws.Cells(z, 3).Value))) = tage Then KonditionSuchen = z: Exit Function
        End If
    Next z
End Function

' Neue Zahlungskondition anlegen. Bezeichnung "Fällig nach n Tagen" bzw. "Zahlbar sofort",
' bei Namensgleichheit mit Zusatz. Rückgabe: Zeile
Private Function KonditionAnlegen(ByVal text As String, ByVal tage As Long) As Long
    Dim ws As Worksheet, z As Long, name As String, basis As String, i As Long
    Set ws = ThisWorkbook.Worksheets("Zahlungskonditionen")
    If ZielTageRechnung = 0 Then basis = "Zahlbar sofort" Else basis = "Fällig nach " & ZielTageRechnung & " Tagen"
    If InStr(1, text, "Lastschrift", vbTextCompare) > 0 Then basis = "SEPA-Lastschrift"   ' XL2E 1.16.5 / PDF2E 1.27.3
    name = basis
    Do While TabellenZeile("Zahlungskonditionen", name) > 0
        i = i + 1
        name = basis & " (" & i + 1 & ")"
    Loop
    z = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    ws.Cells(z, 1).Value = name
    ws.Cells(z, 2).Value = text
    ws.Cells(z, 3).Value = tage
    ZeileSpeichern "Zahlungskonditionen", z
    Protokoll "Info", "Zahlungskondition '" & name & "' (" & tage & " Tage, Text '" & text & "') im Blatt 'Zahlungskonditionen' angelegt."
    KonditionAnlegen = z
End Function

Private Function TextNormal(ByVal v As Variant) As String
    Dim s As String
    s = Trim$(CStr(v))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    TextNormal = s
End Function

' REWE-Zentralregulierung erkennen (Rechnungsempfänger mit RE-GLN, Name beginnt
' mit "REWE") und in der Spalte "Vorgaben" vermerken, sofern dort nichts steht.
Private Sub ReweErkennen()
    Dim wsE As Worksheet, z As Long
    VorgabenSpalteSicherstellen
    z = TabellenZeile("Empfaenger", EmpfaengerSchluessel())
    If z = 0 Then Exit Sub
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    If Len(Trim$(CStr(wsE.Cells(z, SP_E_VORGABEN).Value))) > 0 Then Exit Sub
    If UCase$(Left$(Trim$(CStr(Feld("f_KName").Value)), 4)) = "REWE" And Len(Feld("f_KGLN").Value) > 0 Then
        wsE.Cells(z, SP_E_VORGABEN).Value = "REWE"
        ZeileSpeichern "Empfaenger", z
        Protokoll "Info", "Empfänger " & Feld("f_KundenNr").Value & " als REWE erkannt (Blatt 'Empfaenger', Spalte 'Vorgaben')."
    End If
End Sub

' EDEKA erkennen (Name des Rechnungsempfängers enthält "EDEKA") und in der
' Spalte "Vorgaben" vermerken, sofern dort nichts steht. Händler, die nicht
' "EDEKA" im Namen tragen, dort von Hand mit EDEKA markieren.
Private Sub EdekaErkennen()
    Dim wsE As Worksheet, z As Long
    z = TabellenZeile("Empfaenger", EmpfaengerSchluessel())
    If z = 0 Then Exit Sub
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    If Len(Trim$(CStr(wsE.Cells(z, SP_E_VORGABEN).Value))) > 0 Then Exit Sub
    If InStr(1, CStr(Feld("f_KName").Value), "EDEKA", vbTextCompare) > 0 Then
        wsE.Cells(z, SP_E_VORGABEN).Value = "EDEKA"
        ZeileSpeichern "Empfaenger", z
        Protokoll "Info", "Empfänger " & EmpfaengerSchluessel() & " als EDEKA erkannt (Blatt 'Empfaenger', Spalte 'Vorgaben')."
    End If
End Sub

' G5-Zentralregulierung (SGH Service GmbH): Empfänger werden von Hand in der
' Spalte "Vorgaben" mit G5 markiert. Die E-Rechnung geht dann immer an die
' zentrale Adresse (Einstellung "G5 E-Mail"), nicht an die Adresse des Händlers.
Private Sub G5VorgabenSetzen()
    Dim adr As String
    ZRSpalteSicherstellen
    ZRNummerAbgleichen
    If EmpfaengerVorgabe() <> "G5" Then Exit Sub
    adr = Trim$(EinstellungOderLeer("G5 E-Mail"))
    If Len(adr) = 0 Then adr = G5_EMAIL_STANDARD
    If StrComp(adr, Trim$(CStr(Feld("f_KEmail").Value)), vbTextCompare) <> 0 Then
        Feld("f_KEmail").Value = adr
        Protokoll "Info", "G5: E-Mail an die zentrale Adresse " & adr & " (Einstellung 'G5 E-Mail')."
    End If
End Sub

' Mitgliedsnummer von der Rechnung (ZRNummerRechnung) mit dem Blatt "Empfaenger" abgleichen:
' - Spalte "ZR-Nummer" leer: Nummer eintragen
' - gefüllt und abweichend: Warnung, es gilt der Eintrag im Blatt
' - G5-Nummer (7 Ziffern, beginnt mit 27) und Spalte "Vorgaben" leer: dort G5 eintragen
'   (wie REWE/EDEKA-Erkennung); andere Einträge in "Vorgaben" bleiben unverändert
Private Sub ZRNummerAbgleichen()
    Dim wsE As Worksheet, z As Long, blatt As String
    If Len(ZRNummerRechnung) = 0 Then Exit Sub
    z = TabellenZeile("Empfaenger", EmpfaengerSchluessel())
    If z = 0 Then Exit Sub
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    blatt = Replace(Trim$(CStr(wsE.Cells(z, SP_E_ZRNR).Value)), " ", "")
    If Len(blatt) = 0 Then
        wsE.Cells(z, SP_E_ZRNR).NumberFormat = "@"
        wsE.Cells(z, SP_E_ZRNR).Value = ZRNummerRechnung
        ZeileSpeichern "Empfaenger", z
        Protokoll "Info", "ZR-Nummer " & ZRNummerRechnung & " von der Rechnung ins Blatt 'Empfaenger' übernommen (Kunde " & EmpfaengerSchluessel() & ")."
    ElseIf blatt <> ZRNummerRechnung Then
        Protokoll "Warnung", "ZR-Nummer auf der Rechnung (" & ZRNummerRechnung & ") weicht vom Blatt 'Empfaenger' ab (" & blatt & _
                             "). Verwendet wird die aus dem Blatt; bei Bedarf dort korrigieren."
    End If
    If Len(Trim$(CStr(wsE.Cells(z, SP_E_VORGABEN).Value))) = 0 And ZRNummerRechnung Like "27#####" Then
        wsE.Cells(z, SP_E_VORGABEN).Value = "G5"
        ZeileSpeichern "Empfaenger", z
        Protokoll "Info", "Kunde " & EmpfaengerSchluessel() & " hat eine G5-Mitgliedsnummer und ist als G5 markiert " & _
                          "(Blatt 'Empfaenger', Spalte 'Vorgaben'). Die E-Rechnung geht an die zentrale G5-Adresse."
    End If
End Sub

' ZR-Nummer des aktuellen Rechnungsempfängers (Blatt "Empfaenger", Spalte
' "ZR-Nummer"), ohne Leerzeichen. Leer = keine.
Public Function EmpfaengerZRNummer() As String
    Dim z As Long
    z = TabellenZeile("Empfaenger", EmpfaengerSchluessel())
    If z > 0 Then EmpfaengerZRNummer = Replace(Trim$(CStr(ThisWorkbook.Worksheets("Empfaenger").Cells(z, SP_E_ZRNR).Value)), " ", "")
End Function

' Skonto für G5-Händler aus der Einstellung "G5 Skonto", z. B. "14 Tage, 2 %"
' oder "14 Tage 2,5%". False = Zeile fehlt, leer, "kein" oder nicht lesbar.
Public Function G5SkontoLesen(ByRef tage As Long, ByRef prozent As Double) As Boolean
    Dim m As Object
    tage = 0: prozent = 0
    Set m = Treffer(NeuesRegex("(\d{1,3})\s*[Tt]ag\w*\D*?(\d+(?:[,.]\d+)?)\s*%"), EinstellungOderLeer("G5 Skonto"))
    If m Is Nothing Then Exit Function
    tage = CLng(m.SubMatches(0))
    prozent = CDbl(Val(Replace(m.SubMatches(1), ",", ".")))
    G5SkontoLesen = (tage > 0 And prozent > 0 And prozent < 100)
End Function

' Alle Spalten des Blatts Empfaenger ab "Vorgaben" mit lesbarer Überschrift und
' Hinweis sicherstellen. Aufruf auch aus BlattLaden (ab PDF2E 1.64.4 / XL2E 1.56.4 /
' TXT2E 1.36.4), damit nach dem Laden aus der Datenbank nicht die Feldnamen
' (ZRNummer, WEGLN, KGLN, KIBAN, StNr, GSMail) als Überschrift stehen.
Public Sub EmpfaengerSpaltenSicherstellen()
    VorgabenSpalteSicherstellen
    ZRSpalteSicherstellen
End Sub

' Ältere Arbeitsmappen: Spalte "ZR-Nummer" ergänzen (vor den Verwaltungsspalten)
Private Sub ZRSpalteSicherstellen()
    Dim wsE As Worksheet
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    Select Case CStr(wsE.Cells(1, SP_E_ZRNR).Value)
        Case "ZR-Nummer": WEGLNSpalteSicherstellen: Exit Sub
        Case "Geändert am": wsE.Columns(SP_E_ZRNR).Insert         ' ältere Mappe mit Verwaltungsspalten
        Case "", "ZRNummer"                                       ' leer oder Feldname aus BlattLaden
        Case Else: Exit Sub                                       ' unbekannte Überschrift: nichts überschreiben
    End Select
    wsE.Columns(SP_E_ZRNR).NumberFormat = "@"
    wsE.Columns(SP_E_ZRNR).ColumnWidth = 12
    With wsE.Cells(1, SP_E_ZRNR)
        .Value = "ZR-Nummer"
        .Font.Bold = True
        .Interior.Color = wsE.Cells(1, 1).Interior.Color
        .Font.Color = wsE.Cells(1, 1).Font.Color
        If .Comment Is Nothing Then
            .AddComment "Nur bei Vorgaben = G5: ZR-Nummer (Mitgliedsnummer) des Händlers bei der G5, " & _
                        "7 Ziffern, beginnt mit 27. Wird als Käuferreferenz (BT-10) übergeben."
        End If
    End With
    WEGLNSpalteSicherstellen
End Sub

' Ältere Arbeitsmappen: Spalte "Warenempfänger-GLN" ergänzen (vor den Verwaltungsspalten)
Private Sub WEGLNSpalteSicherstellen()
    Dim wsE As Worksheet
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    Select Case CStr(wsE.Cells(1, SP_E_WEGLN).Value)
        Case "Warenempfänger-GLN": KGLNSpalteSicherstellen: Exit Sub
        Case "Geändert am": wsE.Columns(SP_E_WEGLN).Insert        ' ältere Mappe mit Verwaltungsspalten
        Case "", "WEGLN"                                          ' leer oder Feldname aus BlattLaden
        Case Else: Exit Sub                                       ' unbekannte Überschrift: nichts überschreiben
    End Select
    wsE.Columns(SP_E_WEGLN).NumberFormat = "@"
    wsE.Columns(SP_E_WEGLN).ColumnWidth = 18
    With wsE.Cells(1, SP_E_WEGLN)
        .Value = "Warenempfänger-GLN"
        .Font.Bold = True
        .Interior.Color = wsE.Cells(1, 1).Interior.Color
        .Font.Color = wsE.Cells(1, 1).Font.Color
        If .Comment Is Nothing Then
            .AddComment "Optional: GLN des Warenempfängers für alle Lieferungen an diesen Kunden (BT-71). " & _
                        "Eine GLN im Blatt 'Lieferorte' für den einzelnen Lieferort hat Vorrang."
        End If
    End With
    KGLNSpalteSicherstellen
End Sub

' Ältere Arbeitsmappen: Spalte "Käufer-GLN" ergänzen (vor den Verwaltungsspalten)
Private Sub KGLNSpalteSicherstellen()
    Dim wsE As Worksheet
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    Select Case CStr(wsE.Cells(1, SP_E_KGLN).Value)
        Case "Käufer-GLN": KIBANSpalteSicherstellen: Exit Sub
        Case "Geändert am": wsE.Columns(SP_E_KGLN).Insert         ' ältere Mappe mit Verwaltungsspalten
        Case "", "KGLN"                                           ' leer oder Feldname aus BlattLaden
        Case Else: Exit Sub                                       ' unbekannte Überschrift: nichts überschreiben
    End Select
    wsE.Columns(SP_E_KGLN).NumberFormat = "@"
    wsE.Columns(SP_E_KGLN).ColumnWidth = 16
    With wsE.Cells(1, SP_E_KGLN)
        .Value = "Käufer-GLN"
        .Font.Bold = True
        .Interior.Color = wsE.Cells(1, 1).Interior.Color
        .Font.Color = wsE.Cells(1, 1).Font.Color
        If .Comment Is Nothing Then
            .AddComment "Optional: GLN des Rechnungsempfängers (Käufer, BT-46, Schema 0088), wenn sie nicht auf der " & _
                        "Rechnung steht, z. B. Getränke Hoffmann. Eine RE-GLN auf der Rechnung hat Vorrang."
        End If
    End With
    KIBANSpalteSicherstellen
End Sub

' Ältere Arbeitsmappen: Spalte "Kunden-IBAN" ergänzen (vor den Verwaltungsspalten, ab 1.44.0)
Private Sub KIBANSpalteSicherstellen()
    Dim wsE As Worksheet
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    If CStr(wsE.Cells(1, SP_E_KGLN).Value) <> "Käufer-GLN" And CStr(wsE.Cells(1, SP_E_KGLN).Value) <> "KGLN" Then Exit Sub
    Select Case CStr(wsE.Cells(1, SP_E_KIBAN).Value)
        Case "Kunden-IBAN": StNrSpalteSicherstellen: Exit Sub
        Case "Geändert am": wsE.Columns(SP_E_KIBAN).Insert        ' ältere Mappe mit Verwaltungsspalten
        Case "", "KIBAN"                                          ' leer oder Feldname aus BlattLaden
        Case Else: Exit Sub                                       ' unbekannte Überschrift: nichts überschreiben
    End Select
    wsE.Columns(SP_E_KIBAN).NumberFormat = "@"
    wsE.Columns(SP_E_KIBAN).ColumnWidth = 26
    With wsE.Cells(1, SP_E_KIBAN)
        .Value = "Kunden-IBAN"
        .Font.Bold = True
        .Interior.Color = wsE.Cells(1, 1).Interior.Color
        .Font.Color = wsE.Cells(1, 1).Font.Color
        If .Comment Is Nothing Then
            .AddComment "Nur bei SEPA-Lastschrift: IBAN, von der abgebucht wird (BT-91). Damit steht die Zahlungsart " & _
                        "Lastschrift (Code 59) vollständig in der E-Rechnung."
        End If
    End With
    StNrSpalteSicherstellen
End Sub

' Ältere Arbeitsmappen: Spalte "Steuernummer" ergänzen (vor den Verwaltungsspalten, ab
' PDF2E 1.55.0 / XL2E 1.47.0 / TXT2E 1.27.0)
Public Sub StNrSpalteSicherstellen()
    Dim wsE As Worksheet
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    Select Case CStr(wsE.Cells(1, SP_E_KIBAN).Value)
        Case "Kunden-IBAN", "KIBAN"
        Case Else: Exit Sub                                       ' Spalte davor fehlt noch
    End Select
    Select Case CStr(wsE.Cells(1, SP_E_STNR).Value)
        Case "Steuernummer": Exit Sub
        Case "Geändert am": wsE.Columns(SP_E_STNR).Insert         ' ältere Mappe mit Verwaltungsspalten
        Case "", "StNr"                                           ' leer oder Feldname aus BlattLaden
        Case Else: Exit Sub                                       ' unbekannte Überschrift: nichts überschreiben
    End Select
    wsE.Columns(SP_E_STNR).NumberFormat = "@"
    wsE.Columns(SP_E_STNR).ColumnWidth = 16
    With wsE.Cells(1, SP_E_STNR)
        .Value = "Steuernummer"
        .Font.Bold = True
        .Interior.Color = wsE.Cells(1, 1).Interior.Color
        .Font.Color = wsE.Cells(1, 1).Font.Color
        If .Comment Is Nothing Then
            .AddComment "Nur bei Gutschriften nach § 14 Abs. 2 Satz 2 UStG (Typ 389, z. B. Treueaktion): Steuernummer " & _
                        "des Empfängers, der hier der Leistende ist (BT-32). Seine IBAN gehört in die Spalte 'Kunden-IBAN'."
        End If
    End With
    GSMailSpalteSicherstellen
End Sub

' Ältere Arbeitsmappen: Spalte "E-Mail Gutschrift" ergänzen (vor den Verwaltungsspalten,
' ab PDF2E 1.58.0 / XL2E 1.50.0 / TXT2E 1.30.0)
Public Sub GSMailSpalteSicherstellen()
    Dim wsE As Worksheet
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    Select Case CStr(wsE.Cells(1, SP_E_STNR).Value)
        Case "Steuernummer", "StNr"
        Case Else: Exit Sub                                       ' Spalte davor fehlt noch
    End Select
    Select Case CStr(wsE.Cells(1, SP_E_GSMAIL).Value)
        Case "E-Mail Gutschrift": Exit Sub
        Case "Geändert am": wsE.Columns(SP_E_GSMAIL).Insert       ' ältere Mappe mit Verwaltungsspalten
        Case "", "GSMail"                                         ' leer oder Feldname aus BlattLaden
        Case Else: Exit Sub                                       ' unbekannte Überschrift: nichts überschreiben
    End Select
    wsE.Columns(SP_E_GSMAIL).ColumnWidth = 30
    With wsE.Cells(1, SP_E_GSMAIL)
        .Value = "E-Mail Gutschrift"
        .Font.Bold = True
        .Interior.Color = wsE.Cells(1, 1).Interior.Color
        .Font.Color = wsE.Cells(1, 1).Font.Color
        If .Comment Is Nothing Then
            .AddComment "Optional: Adresse für Gutschriften an diesen Empfänger (z. B. Treueaktion). " & _
                        "Leer = Gutschriften gehen an 'E-Mail Rechnung'. Mehrere Adressen mit ; trennen."
        End If
    End With
End Sub

' Mailadresse des Empfängers in Zeile z: bei einer Gutschrift (Typ 389 oder 381) die Spalte
' "E-Mail Gutschrift", wenn sie gefüllt ist, sonst "E-Mail Rechnung" (Spalte 3)
Public Function EmpfaengerMail(ByVal wsE As Worksheet, ByVal z As Long) As String
    EmpfaengerMail = Trim$(CStr(wsE.Cells(z, 3).Value))
    If Not IstGutschriftBeleg() Then Exit Function
    Select Case CStr(wsE.Cells(1, SP_E_GSMAIL).Value)
        Case "E-Mail Gutschrift", "GSMail"
        Case Else: Exit Function                ' ältere Mappe ohne die Spalte
    End Select
    If Len(Trim$(CStr(wsE.Cells(z, SP_E_GSMAIL).Value))) > 0 Then EmpfaengerMail = Trim$(CStr(wsE.Cells(z, SP_E_GSMAIL).Value))
End Function

' Typ 381 wird erst in VorgabenSetzen (GutschriftSetzen) festgelegt: dann die Adresse
' aus "E-Mail Gutschrift" übernehmen, wenn sie gefüllt ist
Private Sub GutschriftMailSetzen()
    Dim wsE As Worksheet, z As Long, adr As String
    If Not IstGutschriftBeleg() Then Exit Sub
    z = TabellenZeile("Empfaenger", EmpfaengerSchluessel())
    If z = 0 Then Exit Sub
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    adr = EmpfaengerMail(wsE, z)
    If Len(adr) = 0 Or adr = Trim$(CStr(wsE.Cells(z, 3).Value)) Then Exit Sub
    Feld("f_KEmail").Value = adr
    Protokoll "Info", "Gutschrift: E-Mail an " & adr & " (Spalte 'E-Mail Gutschrift' im Blatt 'Empfaenger')."
End Sub

' Gutschrift im Sinne der Mailadresse: Typ 389 (Abrechnung durch die Brauerei) oder 381
Private Function IstGutschriftBeleg() As Boolean
    On Error Resume Next
    Select Case Trim$(CStr(Feld("f_RechArt").Value))
        Case "389", "381": IstGutschriftBeleg = True
    End Select
End Function

' Steuernummer des aktuellen Empfängers (Spalte "Steuernummer"), leer = keine
Public Function EmpfaengerStNr() As String
    Dim z As Long
    On Error Resume Next
    Select Case CStr(ThisWorkbook.Worksheets("Empfaenger").Cells(1, SP_E_STNR).Value)
        Case "Steuernummer", "StNr"
        Case Else: Exit Function                ' ältere Mappe ohne die Spalte
    End Select
    z = TabellenZeile("Empfaenger", EmpfaengerSchluessel())
    If z > 0 Then EmpfaengerStNr = Trim$(CStr(ThisWorkbook.Worksheets("Empfaenger").Cells(z, SP_E_STNR).Value))
End Function

' Steuernummer laut Beleg (StNrBeleg, Gutschrift Typ 389) mit der Spalte "Steuernummer"
' abgleichen: dort leer = übernehmen, abweichend = Warnung (es gilt das Blatt)
Private Sub StNrUebernehmen()
    Dim wsE As Worksheet, z As Long, blatt As String
    If Len(StNrBeleg) = 0 Then Exit Sub
    StNrSpalteSicherstellen
    Select Case CStr(ThisWorkbook.Worksheets("Empfaenger").Cells(1, SP_E_STNR).Value)
        Case "Steuernummer", "StNr"
        Case Else: Exit Sub                     ' Spalte konnte nicht angelegt werden
    End Select
    z = TabellenZeile("Empfaenger", EmpfaengerSchluessel())
    If z = 0 Then Exit Sub
    Set wsE = ThisWorkbook.Worksheets("Empfaenger")
    blatt = Trim$(CStr(wsE.Cells(z, SP_E_STNR).Value))
    If Len(blatt) = 0 Then
        wsE.Cells(z, SP_E_STNR).NumberFormat = "@"
        wsE.Cells(z, SP_E_STNR).Value = StNrBeleg
        ZeileSpeichern "Empfaenger", z
        Protokoll "Info", "Steuernummer " & StNrBeleg & " vom Beleg ins Blatt 'Empfaenger' übernommen (Empfänger " & wsE.Cells(z, 1).Value & ")."
    ElseIf StNrNormal(blatt) <> StNrNormal(StNrBeleg) Then
        Protokoll "Warnung", "Steuernummer auf dem Beleg (" & StNrBeleg & ") weicht vom Blatt 'Empfaenger' ab (" & blatt & _
                             "). Verwendet wird die aus dem Blatt; bei Bedarf dort korrigieren."
    End If
End Sub

' Steuernummer nur mit Ziffern (zum Vergleich "106/105/08214" = "106/10508214")
Public Function StNrNormal(ByVal s As String) As String
    Dim i As Long
    For i = 1 To Len(s)
        If Mid$(s, i, 1) Like "#" Then StNrNormal = StNrNormal & Mid$(s, i, 1)
    Next i
End Function

' IBAN des Kunden für die Lastschrift (Blatt "Empfaenger", Spalte "Kunden-IBAN"), leer = keine
Public Function EmpfaengerKIBAN() As String
    Dim z As Long
    On Error Resume Next
    Select Case CStr(ThisWorkbook.Worksheets("Empfaenger").Cells(1, SP_E_KIBAN).Value)
        Case "Kunden-IBAN", "KIBAN"
        Case Else: Exit Function                ' ältere Mappe ohne die Spalte
    End Select
    z = TabellenZeile("Empfaenger", EmpfaengerSchluessel())
    If z > 0 Then EmpfaengerKIBAN = UCase$(Replace(Trim$(CStr(ThisWorkbook.Worksheets("Empfaenger").Cells(z, SP_E_KIBAN).Value)), " ", ""))
End Function

' Verlangt der aktuelle Empfänger GLNs? Ja bei Vorgaben GLN, REWE oder EDEKA
' (Blatt "Empfaenger", Spalte "Vorgaben") oder wenn eine Warenempfänger- oder
' Käufer-GLN gepflegt ist.
' Nur dann werden Lieferorte angelegt und GLN-Hinweise gemeldet.
Public Function GlnKunde() As Boolean
    Select Case EmpfaengerVorgabe()
        Case "GLN", "REWE", "EDEKA": GlnKunde = True
        Case Else: GlnKunde = Len(EmpfaengerWEGLN()) > 0 Or Len(EmpfaengerKGLN()) > 0
    End Select
End Function

' Standard-Warenempfänger-GLN des aktuellen Empfängers (Blatt "Empfaenger"), leer = keine
Public Function EmpfaengerWEGLN() As String
    Dim z As Long
    On Error Resume Next
    z = TabellenZeile("Empfaenger", EmpfaengerSchluessel())
    If z > 0 Then EmpfaengerWEGLN = Replace(Trim$(CStr(ThisWorkbook.Worksheets("Empfaenger").Cells(z, SP_E_WEGLN).Value)), " ", "")
End Function

' Pfandartikel der Rechnung, die noch nicht im Blatt "Pfandartikel" stehen,
' dort anlegen. Der Anwender trägt nur noch die GTIN des Pfandartikels ein
' (eigene GTIN des Leerguts, nicht die des Warenartikels).
Private Sub PfandartikelAnlegen()
    Dim ws As Worksheet, wsP As Worksheet, z As Long, n As Long, nr As String, bez As String
    PfandartikelSicherstellen
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    Set wsP = ThisWorkbook.Worksheets(BLATT_PFANDARTIKEL)
    For z = 2 To ws.Cells(ws.Rows.Count, SP_TYP).End(xlUp).Row
        nr = Trim$(CStr(ws.Cells(z, SP_ARTNR).Value))
        If ws.Cells(z, SP_TYP).Value = "Pfand" And Len(nr) > 0 Then
            If TabellenZeile(BLATT_PFANDARTIKEL, nr) = 0 Then
                bez = CStr(ws.Cells(z, SP_BEZ).Value)
                If Left$(bez, 6) = "Pfand " Then bez = Mid$(bez, 7)
                bez = Replace(Replace(bez, " Lieferung", ""), " Rücknahme", "")
                n = wsP.Cells(wsP.Rows.Count, 1).End(xlUp).Row + 1
                wsP.Cells(n, 1).NumberFormat = "@"
                wsP.Cells(n, 1).Value = nr
                wsP.Cells(n, 2).Value = bez
                wsP.Cells(n, 3).NumberFormat = "@"
                wsP.Cells(n, 4).Value = "Automatisch angelegt am " & Format$(Date, "dd.mm.yyyy") & " aus RE " & Feld("f_RechNr").Value
                wsP.Range(wsP.Cells(n, 1), wsP.Cells(n, 4)).Interior.Color = RGB(255, 248, 225)
                ZeileSpeichern BLATT_PFANDARTIKEL, n
                Protokoll "Info", "Pfandartikel " & nr & " (" & bez & ") im Blatt '" & BLATT_PFANDARTIKEL & "' angelegt. GTIN dort eintragen."
            End If
        End If
    Next z
End Sub

' Legt das Blatt "Pfandartikel" an, falls es fehlt (ältere Arbeitsmappen).
Public Sub PfandartikelSicherstellen()
    Dim ws As Worksheet, vorher As Object
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(BLATT_PFANDARTIKEL)
    On Error GoTo 0
    If Not ws Is Nothing Then Exit Sub
    Set vorher = ActiveSheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("Empfaenger"))
    ws.Name = BLATT_PFANDARTIKEL
    ws.Range("A1:D1").Value = Array("Leergut-Nr.", "Bezeichnung", "GTIN", "Bemerkung")
    With ws.Range("A1:D1")
        .Font.Bold = True
        .Font.Color = ThisWorkbook.Worksheets("Empfaenger").Cells(1, 1).Font.Color
        .Interior.Color = ThisWorkbook.Worksheets("Empfaenger").Cells(1, 1).Interior.Color
    End With
    ws.Range("C1").AddComment "GTIN des Pfandartikels (Leergut), 8, 12, 13 oder 14 Ziffern. " & _
                               "Nicht die GTIN des Warenartikels. Von EDEKA verlangt."
    ws.Columns(1).ColumnWidth = 12
    ws.Columns(2).ColumnWidth = 34
    ws.Columns(3).ColumnWidth = 18
    ws.Columns(3).NumberFormat = "@"
    ws.Columns(4).ColumnWidth = 50
    If Not vorher Is Nothing Then vorher.Activate
    Protokoll "Info", "Blatt '" & BLATT_PFANDARTIKEL & "' angelegt."
End Sub

' Warenempfänger-GLN (BT-71) aus dem Blatt "Lieferorte", wenn die Rechnung einen
' Lieferort ohne GLN hat (z. B. "Lieferfiliale" bei Getränke Hoffmann), und PLZ des
' Lieferorts, wenn sie nicht auf der Rechnung steht. Unbekannte Lieferorte werden dort
' angelegt: bei GLN-Kunden ohne GLN und (ab 1.45.0) bei jedem Lieferort ohne PLZ.
' Der Anwender trägt GLN bzw. PLZ einmal ein.
Private Sub LieferortGlnSetzen()
    Dim wsL As Worksheet, z As Long, schluessel As String, gln As String
    Dim ohneGln As Boolean, ohnePlz As Boolean
    ohneGln = Len(Trim$(CStr(Feld("f_LGLN").Value))) = 0
    If Len(Trim$(CStr(Feld("f_LOrt").Value))) = 0 Then
        If ohneGln Then StandardWEGLNSetzen
        Exit Sub
    End If
    LieferorteSicherstellen
    Set wsL = ThisWorkbook.Worksheets(BLATT_LIEFERORTE)
    schluessel = LieferortSchluessel()
    z = LieferortZeileSuchen()
    If z > 0 Then
        LieferortNameSetzen z
        LieferortAnschriftSetzen z
        If Not ohneGln Then Exit Sub
        gln = Replace(Trim$(CStr(wsL.Cells(z, 3).Value)), " ", "")
        If Len(gln) > 0 Then
            Feld("f_LGLN").Value = "'" & gln
            Protokoll "Info", "GLN des Lieferorts aus dem Blatt '" & BLATT_LIEFERORTE & "': " & gln
        Else
            StandardWEGLNSetzen
        End If
        Exit Sub
    End If
    ohnePlz = Len(Trim$(CStr(Feld("f_LPLZ").Value))) = 0
    If Not ((ohneGln And GlnKunde()) Or ohnePlz) Then      ' Gastronomie, kleine Kunden: keine Pflege nötig
        If ohneGln Then StandardWEGLNSetzen
        Exit Sub
    End If
    z = wsL.Cells(wsL.Rows.Count, 1).End(xlUp).Row + 1
    wsL.Cells(z, 1).NumberFormat = "@"
    wsL.Cells(z, 1).Value = Trim$(schluessel)                ' wie im Backend (ab 1.61.10)
    wsL.Cells(z, 2).Value = Feld("f_LName").Value
    wsL.Cells(z, 3).NumberFormat = "@"
    If Not ohneGln Then wsL.Cells(z, 3).Value = Replace(Trim$(CStr(Feld("f_LGLN").Value)), "'", "")
    wsL.Cells(z, 4).Value = "Automatisch angelegt am " & Format$(Date, "dd.mm.yyyy") & " aus RE " & Feld("f_RechNr").Value
    If CStr(wsL.Cells(1, SP_LO_PLZ).Value) = "PLZ" Then
        wsL.Cells(z, SP_LO_STRASSE).Value = Trim$(CStr(Feld("f_LZeile2").Value))
        wsL.Cells(z, SP_LO_PLZ).NumberFormat = "@"
        wsL.Cells(z, SP_LO_PLZ).Value = Trim$(CStr(Feld("f_LPLZ").Value))
        wsL.Cells(z, SP_LO_ORT).Value = Trim$(CStr(Feld("f_LOrt").Value))
        wsL.Cells(z, SP_LO_LAND).Value = Trim$(CStr(Feld("f_LLand").Value))
    End If
    wsL.Range(wsL.Cells(z, 1), wsL.Cells(z, 4)).Interior.Color = RGB(255, 248, 225)
    If ohnePlz Then wsL.Cells(z, SP_LO_PLZ).Interior.Color = RGB(255, 200, 200)
    ZeileSpeichern BLATT_LIEFERORTE, z
    Protokoll "Info", "Lieferort " & schluessel & " im Blatt '" & BLATT_LIEFERORTE & "' angelegt. " & _
                      IIf(ohnePlz, "PLZ dort eintragen (steht nicht auf der Rechnung)" & IIf(ohneGln And GlnKunde(), ", GLN ebenso", "") & ".", _
                          "GLN dort eintragen, falls der Kunde sie verlangt.")
    If ohneGln Then StandardWEGLNSetzen
End Sub

' Keine GLN für den Lieferort: Standard-Warenempfänger-GLN des Empfängers (Blatt
' "Empfaenger", Spalte "Warenempfänger-GLN"), sofern eingetragen
Private Sub StandardWEGLNSetzen()
    Dim gln As String
    If Len(Trim$(CStr(Feld("f_LGLN").Value))) > 0 Then Exit Sub
    gln = EmpfaengerWEGLN()
    If Len(gln) = 0 Then Exit Sub
    Feld("f_LGLN").Value = "'" & gln
    If Len(Trim$(CStr(Feld("f_LName").Value))) = 0 Then Feld("f_LName").Value = Feld("f_KName").Value
    Protokoll "Info", "Warenempfänger-GLN aus dem Blatt 'Empfaenger' (Standard des Kunden): " & gln
End Sub

' Schlüssel eines Lieferorts: Empfänger / PLZ Ort, Straße
Public Function LieferortSchluessel(Optional ByVal ohnePLZ As Boolean = False) As String
    LieferortSchluessel = EmpfaengerSchluessel() & " / " & IIf(ohnePLZ, "", Trim$(CStr(Feld("f_LPLZ").Value))) & " " & _
                          Trim$(CStr(Feld("f_LOrt").Value)) & ", " & Trim$(CStr(Feld("f_LZeile2").Value))
End Function

' Legt das Blatt "Lieferorte" an, falls es fehlt.
Public Sub LieferorteSicherstellen()
    Dim ws As Worksheet, vorher As Object
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(BLATT_LIEFERORTE)
    On Error GoTo 0
    If Not ws Is Nothing Then LieferorteAnschriftSpaltenSicherstellen: Exit Sub
    Set vorher = ActiveSheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("Empfaenger"))
    ws.Name = BLATT_LIEFERORTE
    ws.Range("A1:D1").Value = Array("Lieferort", "Name", "GLN", "Bemerkung")
    With ws.Range("A1:D1")
        .Font.Bold = True
        .Font.Color = ThisWorkbook.Worksheets("Empfaenger").Cells(1, 1).Font.Color
        .Interior.Color = ThisWorkbook.Worksheets("Empfaenger").Cells(1, 1).Interior.Color
    End With
    ws.Range("A1").AddComment "Kundennr. / PLZ Ort, Straße des Lieferorts. Wird beim Einlesen automatisch angelegt, nicht ändern."
    ws.Range("C1").AddComment "GLN des Warenempfängers (13 Ziffern), z. B. der Filiale. Wird als Lieferort-GLN (BT-71) übergeben. " & _
                               "Steht nicht auf der BSI-Rechnung; beim Kunden erfragen."
    ws.Columns(1).ColumnWidth = 50
    ws.Columns(2).ColumnWidth = 36
    ws.Columns(3).ColumnWidth = 16
    ws.Columns(3).NumberFormat = "@"
    ws.Columns(4).ColumnWidth = 45
    If Not vorher Is Nothing Then vorher.Activate
    Protokoll "Info", "Blatt '" & BLATT_LIEFERORTE & "' angelegt."
    LieferorteAnschriftSpaltenSicherstellen
End Sub

' Spalten Straße, PLZ, Ort, Land im Blatt "Lieferorte" (nach Bemerkung, vor den
' Verwaltungsspalten; ab 1.45.0)
Private Sub LieferorteAnschriftSpaltenSicherstellen()
    Dim ws As Worksheet, k As Variant, sp As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(BLATT_LIEFERORTE)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    If CStr(ws.Cells(1, SP_LO_LAND).Value) = "Land" Then Exit Sub
    sp = SP_LO_STRASSE
    For Each k In Array("Straße", "PLZ", "Ort", "Land")
        Select Case CStr(ws.Cells(1, sp).Value)
            Case CStr(k)
            Case "Geändert am": ws.Columns(sp).Insert               ' Mappe mit Verwaltungsspalten
            Case "", "Strasse": ws.Cells(1, sp).Value = ""          ' leer oder Feldname aus BlattLaden
            Case Else: Exit Sub                                     ' unbekannte Überschrift: nichts überschreiben
        End Select
        With ws.Cells(1, sp)
            .Value = CStr(k)
            .Font.Bold = True
            .Font.Color = ws.Cells(1, 1).Font.Color
            .Interior.Color = ws.Cells(1, 1).Interior.Color
        End With
        ws.Columns(sp).NumberFormat = "@"
        ws.Columns(sp).ColumnWidth = IIf(k = "Straße", 28, IIf(k = "Ort", 22, 8))
        sp = sp + 1
    Next k
    If ws.Cells(1, SP_LO_STRASSE).Comment Is Nothing Then
        ws.Cells(1, SP_LO_STRASSE).AddComment "Anschrift des Lieferorts (Straße, PLZ, Ort, Land). Beim Anlegen aus der Rechnung gefüllt. " & _
            "Hier gepflegte Werte (z. B. eine fehlende PLZ) gelten für alle weiteren Rechnungen an diesen Lieferort."
    End If
End Sub

' Artikelnummer eines Pfandartikels für die E-Rechnung (BT-155). Im Leergut-Konto
' der BSI-Rechnung steht eine kurze Nummer (22), in der Rückgabeliste und in BSI die
' lange (99022). Einstellung "Pfand-Artikelnummer Basis" (z. B. 99000): reine
' Ziffernfolgen kleiner als die Basis werden um sie erhöht (22 -> 99022), damit die
' Nummer zur Artikeltabelle beim Empfänger passt (REWE). Leer = Nummer unverändert.
' Intern (Blatt Pfandartikel, GTIN) bleibt die kurze Nummer.
Public Function PfandArtikelnummer(ByVal artNr As String) As String
    Dim basis As String
    artNr = Trim$(artNr)
    PfandArtikelnummer = artNr
    basis = Replace(Replace(Trim$(EinstellungOderLeer("Pfand-Artikelnummer Basis")), ".", ""), " ", "")
    If Len(basis) = 0 Or Len(artNr) = 0 Then Exit Function
    If basis Like "*[!0-9]*" Or artNr Like "*[!0-9]*" Or Len(basis) > 9 Or Len(artNr) > 9 Then Exit Function
    If CLng(artNr) < CLng(basis) Then PfandArtikelnummer = CStr(CLng(basis) + CLng(artNr))
End Function

' GTIN eines Pfandartikels aus dem Blatt "Pfandartikel", leer wenn unbekannt
Public Function PfandGtin(ByVal artNr As String) As String
    Dim z As Long
    On Error Resume Next
    z = TabellenZeile(BLATT_PFANDARTIKEL, artNr)
    If z > 0 Then PfandGtin = Replace(Trim$(CStr(ThisWorkbook.Worksheets(BLATT_PFANDARTIKEL).Cells(z, 3).Value)), " ", "")
End Function

' Sondervorgaben des aktuellen Rechnungsempfängers (Blatt "Empfaenger", Spalte
' "Vorgaben"), z. B. REWE. Leer = keine.
Public Function EmpfaengerVorgabe() As String
    Dim z As Long
    z = TabellenZeile("Empfaenger", EmpfaengerSchluessel())
    If z > 0 Then EmpfaengerVorgabe = UCase$(Trim$(CStr(ThisWorkbook.Worksheets("Empfaenger").Cells(z, SP_E_VORGABEN).Value)))
End Function

' Ältere Arbeitsmappen: Überschrift der Spalte "Vorgaben" ergänzen
Private Sub VorgabenSpalteSicherstellen()
    With ThisWorkbook.Worksheets("Empfaenger").Cells(1, SP_E_VORGABEN)
        If Len(.Value) = 0 Then
            .Value = "Vorgaben"
            .Font.Bold = True
            .Interior.Color = ThisWorkbook.Worksheets("Empfaenger").Cells(1, 1).Interior.Color
            .Font.Color = ThisWorkbook.Worksheets("Empfaenger").Cells(1, 1).Font.Color
            .AddComment "Sondervorgaben des Empfängers: REWE = Vorgaben der REWE-Zentralregulierung " & _
                        "(Hinweis Entgeltminderungen, Pflicht: RE-GLN, Lieferort-GLN, USt-IdNr.); " & _
                        "EDEKA = Pfand getrennt, GTIN je Pfandartikel Pflicht; " & _
                        "G5 = G5-Zentralregulierung (ZR-Nummer, G5-Lieferantennummer, zentrale E-Mail-Adresse); " & _
                        "GLN = Kunde verlangt GLNs (Lieferort-GLN, Lieferanten-GLN), z. B. Getränke Hoffmann; " & _
                        "EDI = Kunde bekommt die Rechnung per EDIFACT aus BSI, keine ZUGFeRD-Datei; " & _
                        "GUTSCHRIFT = Minus-Rechnungen als Gutschrift (Typ 381, positive Beträge)"
            .ColumnWidth = 14
        End If
    End With
End Sub

' Vorgabe GUTSCHRIFT beim Empfänger (Gessner 07.12.2026, Verleger Waldhoff):
' Minus-Rechnungen gehen als Gutschrift (BT-3 = 381) mit positiven Beträgen in
' die E-Rechnung, das Vorzeichen dreht der Adapter. Andere Empfänger bekommen
' Minus-Rechnungen wie gedruckt (380, negativer Betrag).
' Ab 1.37.1 ebenso jede Minus-Rechnung, die BSI mit der Überschrift GUTSCHRIFT
' druckt (TitelGutschrift, Spool 261201 RE 2606995): die E-Rechnung folgt dem Beleg.
Private Sub GutschriftSetzen()
    If EmpfaengerVorgabe() <> "GUTSCHRIFT" And Not TitelGutschrift Then Exit Sub
    If Not IsNumeric(Feld("f_PDF_Brutto").Value) Or Len(CStr(Feld("f_PDF_Brutto").Value)) = 0 Then Exit Sub
    If CCur(Feld("f_PDF_Brutto").Value) >= 0 Then Exit Sub
    Feld("f_RechArt").Value = "381"
    If TitelGutschrift Then
        Protokoll "Info", "Beleg ist mit der Überschrift GUTSCHRIFT gedruckt: Minus-Rechnung als Gutschrift (Typ 381) mit positiven Beträgen in der E-Rechnung."
        Exit Sub
    End If
    Protokoll "Info", "Empfänger wünscht Gutschriften (Vorgabe GUTSCHRIFT): Minus-Rechnung als Gutschrift (Typ 381) mit positiven Beträgen in der E-Rechnung."
End Sub
