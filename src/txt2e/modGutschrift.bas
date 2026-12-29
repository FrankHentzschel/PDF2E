Attribute VB_Name = "modGutschrift"
'==============================================================================
' TXT2E - Gutschriften als Textdatei (ab TXT2E 1.27.0, Gessner 15.12.2026)
'
' Gessner rechnet die Gratisware der Treueaktion (Treuepässe, Bonus- und
' Gratisscheine) monatlich je Händler mit einer Excel-Gutschrift ab. Der
' Anwender speichert das Blatt "Gutschrift" in Excel als Text:
'   "Text (Tabstopp-getrennt)" (.txt, ANSI)      empfohlen
'   "Text (MS-DOS)" (.txt, OEM/Codepage 850)     geht auch (EUR-Zeichen wird "?")
'   "Unicode-Text" (.txt, UTF-16)                geht auch
' Formatierter Text (.prn) schneidet Werte ab und wird nicht unterstützt.
'
' Steuerlich ist das eine Gutschrift im Sinne von § 14 Abs. 2 Satz 2 UStG
' (Abrechnung durch den Leistungsempfänger, laut Gessners Steuerberater):
' E-Rechnung mit Rechnungsart 389, Verkäufer = Händler, Käufer = Brauerei
' (Rollentausch im Adapter, IstSelbstGutschrift). Händlerdaten (E-Mail, USt-IdNr.,
' Steuernummer, IBAN) stehen im Blatt "Empfaenger" unter der Kundennummer des Händlers;
' gefunden wird er über die Spalte "Name" (wie auf der Gutschrift). Nie Name als Kundennummer.
'
' Das Layout ist je Händler verschieden (Artikel, Spalten, Abzüge je Liter oder
' Kasten). Gelesen wird deshalb nach Beschriftungen, nicht nach Spalten:
'   An / Anschrift bis zur Leerzeile, "Ort, TT.MM.JJJJ", "Steuer - Nr.: ...",
'   Titel "Gutschrift für ... <Monat> <Jahr>" (Leistungszeitraum),
'   "Gutschrift Nr. ...", Spaltenkopf "Artikel ... Preis Betrag",
'   Artikelzeilen (Menge "38 Ka." / "0 Fa."), "Warenwert...", Abzüge "./. ...",
'   "Zwischensumme", "+ 19 % MwSt", "Gutschrift" (Endbetrag), danach Text
'   (Hinweis auf Entgeltminderungen, BT-22 AAK).
' Das PDF entsteht aus denselben Zeilen als Text (GutschriftDruckText) auf dem
' Briefpapier, wie bei den Spool-Rechnungen (modProdukt.QuellPdfErstellen).
'==============================================================================
Option Explicit

Private Const DRUCKBREITE As Long = 96          ' Zeichen je Zeile (wie modProdukt ZEICHEN_NORMAL)
Private Const NAME_MIN As Long = 30             ' Mindestbreite der Artikelspalte im PDF
Private Const MONATE As String = "januar,februar,märz,april,mai,juni,juli,august,september,oktober,november,dezember"

' Ist die Datei eine als Text gespeicherte Gutschrift (Tabulatoren, "Gutschrift Nr.",
' Spaltenkopf "Artikel")? Fehler beim Lesen = Nein.
Public Function IstGutschriftText(ByVal pfad As String) As Boolean
    Dim t As String
    On Error GoTo Ende
    If Not DateiVorhanden(pfad) Then Exit Function
    If FileLen(pfad) > 2000000 Then Exit Function       ' Spool-Dateien mit vielen Rechnungen
    t = TextLesen(pfad)
    If InStr(t, vbTab) = 0 Then Exit Function
    IstGutschriftText = NeuesRegex("(^|\n)\s*Gutschrift\s*-?\s*Nr").Test(t) And NeuesRegex("(^|\n)\s*Artikel\t").Test(t)
Ende:
End Function

' Gutschrift lesen und in die Blätter "Rechnung" und "Positionen" schreiben
Public Sub GutschriftEinlesen(ByVal pfad As String)
    Dim zeilen As Collection, z As Variant, c0 As String, txt As String, m As Object
    Dim phase As Long, anschrift As Collection, imAn As Boolean, i As Long
    Dim spMenge As Long, spPreis As Long, spBetrag As Long
    Dim menge As Double, einheit As String, preis As Currency, betrag As Variant
    Dim summeWare As Currency, warenwert As Currency, hatWW As Boolean
    Dim netto As Variant, mwst As Variant, brutto As Variant, satz As Double
    Dim nr As String, datum As Variant, von As Date, bis As Date, hatZeitraum As Boolean
    Dim rest As String, nWare As Long, nNull As Long, nAbzug As Long, name As String

    Set zeilen = TextZeilen(TextLesen(pfad))
    Set anschrift = New Collection
    datum = Empty: netto = Empty: mwst = Empty: brutto = Empty
    satz = 19

    For Each z In zeilen
        c0 = Zelle(z, 0)
        txt = ZeilenText(z)
        Select Case phase
        Case 0                                          ' Kopf bis zum Spaltenkopf "Artikel"
            If c0 = "An" And Len(txt) = 2 Then
                imAn = True
            ElseIf imAn And Len(c0) > 0 Then
                anschrift.Add c0
            ElseIf imAn And Len(txt) = 0 Then
                If anschrift.Count > 0 Then imAn = False
            ElseIf c0 = "Artikel" Then
                For i = 1 To UBound(z)
                    Select Case True
                        Case Zelle(z, i) Like "Kasten*", Zelle(z, i) Like "Menge*", Zelle(z, i) Like "Anzahl*": spMenge = i
                        Case Zelle(z, i) Like "Preis*": spPreis = i
                        Case Zelle(z, i) Like "Betrag*": spBetrag = i
                    End Select
                Next i
                phase = 1
            Else
                imAn = False                    ' Zeile ohne Text links (Datum, Steuernummer) beendet die Anschrift
                Set m = Treffer(NeuesRegex(",\s*(\d{1,2}\.\d{1,2}\.\d{4})"), txt)
                If Not m Is Nothing And IsEmpty(datum) Then datum = DatumDE(m.SubMatches(0))
                Set m = Treffer(NeuesRegex("Steuer\s*-?\s*Nr\.?\s*:?\s*(\d[\d/ ]{6,}\d)"), txt)
                If Not m Is Nothing Then StNrBeleg = Trim$(m.SubMatches(0))
                Set m = Treffer(NeuesRegex("^Gutschrift\s*-?\s*Nr\.?\s*:?\s*(.*)$"), txt)
                If Not m Is Nothing Then nr = Trim$(m.SubMatches(0))
                If LCase$(Left$(txt, 14)) = "gutschrift f" & ChrW(252) & "r" Or LCase$(Left$(txt, 13)) = "gutschrift fu" Then
                    hatZeitraum = ZeitraumAusTitel(txt, von, bis)
                End If
            End If
        Case 1                                          ' Tabelle bis zum Endbetrag "Gutschrift"
            If Len(c0) = 0 Then
                ' Summenzeile ohne Text (Warenwert gesamt) oder Leerzeile
            ElseIf LCase$(Left$(c0, 9)) = "warenwert" Then
                betrag = LetzterBetrag(z)
                If Not IsEmpty(betrag) Then warenwert = warenwert + betrag: hatWW = True
            ElseIf Left$(c0, 3) = "./." Then
                AbzugAnhaengen z, nAbzug
            ElseIf LCase$(c0) = "zwischensumme" Then
                netto = LetzterBetrag(z)
            ElseIf InStr(1, c0, "MwSt", vbTextCompare) > 0 Then
                mwst = LetzterBetrag(z)
                Set m = Treffer(NeuesRegex("(\d{1,2}(?:,\d+)?)\s*%"), c0)
                If Not m Is Nothing Then satz = CDbl(ZahlDE(m.SubMatches(0)))
            ElseIf LCase$(c0) = "gutschrift" Or LCase$(c0) = "gutschriftsbetrag" Then
                brutto = LetzterBetrag(z)
                phase = 2
            Else
                betrag = Empty
                If spBetrag > 0 Then betrag = BetragAus(Zelle(z, spBetrag))
                If IsEmpty(betrag) Then betrag = LetzterBetrag(z)
                MengeLesen Zelle(z, spMenge), menge, einheit
                preis = 0
                If spPreis > 0 Then If Not IsEmpty(BetragAus(Zelle(z, spPreis))) Then preis = BetragAus(Zelle(z, spPreis))
                If IsEmpty(betrag) Then
                    Protokoll "Info", "Nicht übernommen: " & txt
                ElseIf menge = 0 And betrag = 0 Then
                    nNull = nNull + 1                   ' Artikel ohne eingereichte Kästen
                Else
                    PositionAnhaengen "Ware", "", OhneDoppelLeer(c0), menge, einheit, preis, CCur(betrag), ""
                    summeWare = summeWare + betrag
                    nWare = nWare + 1
                End If
            End If
        Case 2                                          ' Text nach dem Endbetrag
            If Len(txt) > 0 Then rest = rest & txt & vbLf
        End Select
    Next z

    If phase = 0 Then Err.Raise vbObjectError + 74, , "In der Gutschrift wurde der Spaltenkopf 'Artikel ... Preis Betrag' nicht gefunden: " & pfad
    If IsEmpty(brutto) Then Err.Raise vbObjectError + 75, , "In der Gutschrift wurde der Endbetrag (Zeile 'Gutschrift') nicht gefunden: " & pfad

    ' Kopf
    Feld("f_RechArt").Value = "389"
    Feld("f_RechNr").Value = "'" & nr
    If Not IsEmpty(datum) Then Feld("f_RechDatum").Value = datum
    AnschriftSetzen anschrift
    If hatZeitraum Then
        Feld("f_Zeitraum").Value = "'" & Format$(von, "dd.mm.yyyy") & " - " & Format$(bis, "dd.mm.yyyy")
        Feld("f_LSDatum").Value = bis
    ElseIf Not IsEmpty(datum) Then
        Feld("f_LSDatum").Value = datum
        Protokoll "Warnung", "Gutschrift: kein Abrechnungsmonat im Titel gefunden. Leistungsdatum = Gutschriftsdatum; bei Bedarf im Blatt 'Rechnung' ändern."
    End If

    ' Summen laut Beleg (Abgleich in RechnungPruefen)
    If IsEmpty(netto) Then netto = brutto - IIf(IsEmpty(mwst), 0, mwst)
    If IsEmpty(mwst) Then mwst = brutto - netto
    Feld("f_PDF_Warenwert").Value = CCur(netto)
    Feld("f_PDF_Pfand").Value = 0
    Feld("f_PDF_Netto").Value = CCur(netto)
    Feld("f_PDF_MwSt").Value = CCur(mwst)
    Feld("f_PDF_Brutto").Value = CCur(brutto)
    UStSetzen satz
    If hatWW And warenwert <> summeWare Then
        Protokoll "Warnung", "Gutschrift: Summe der Artikel " & Format$(summeWare, "#,##0.00") & " weicht vom Warenwert laut Beleg " & _
                             Format$(warenwert, "#,##0.00") & " ab. Bitte Artikelzeilen prüfen."
    End If
    If Len(rest) > 0 Then EntgeltHinweisLesen rest

    name = CStr(Feld("f_KName").Value)
    Protokoll "Info", "Gutschrift (Treueaktion) gelesen: " & name & ", " & nWare & " Artikel" & _
                      IIf(nNull > 0, " (" & nNull & " ohne Menge weggelassen)", "") & ", " & nAbzug & " Abzüge, Betrag " & _
                      Format$(brutto, "#,##0.00") & " EUR. E-Rechnung als Gutschrift nach § 14 Abs. 2 Satz 2 UStG (Typ 389)."
    If Len(nr) = 0 Then Protokoll "Warnung", "Gutschrift-Nr. fehlt auf dem Beleg: im Blatt 'Rechnung' ins Feld Rechnungsnummer eintragen, dann 'Prüfen'."
End Sub

' Text der Gutschrift für das PDF (Courier, feste Breite). Anschrift links oben, Datum
' und Steuernummer rechtsbündig, Tabelle in Spalten, Gutschrift-Nr. und Leistungszeitraum
' aus dem Blatt "Rechnung" (dort ggf. von Hand ergänzt).
Public Function GutschriftDruckText(ByVal pfad As String) As String
    Dim zeilen As Collection, z As Variant, c0 As String, txt As String, out As String
    Dim phase As Long, breite() As Long, maxSp As Long, i As Long, nameBreite As Long, s As String
    Dim teile() As String, k As Long, leer As Long, zeitraum As String

    Set zeilen = TextZeilen(TextLesen(pfad))
    If NameVorhanden("f_Zeitraum") Then zeitraum = Trim$(CStr(Feld("f_Zeitraum").Value))

    ' Spaltenbreiten der Tabelle (ab Spaltenkopf "Artikel")
    For Each z In zeilen
        If Zelle(z, 0) = "Artikel" Then phase = 1
        If phase = 1 Then If UBound(z) > maxSp Then maxSp = UBound(z)
    Next z
    ReDim breite(0 To IIf(maxSp < 1, 1, maxSp))
    phase = 0
    For Each z In zeilen
        If Zelle(z, 0) = "Artikel" Then phase = 1
        If phase = 1 Then
            For i = 1 To UBound(z)
                If Len(Wert(Zelle(z, i))) > 0 And Len(Wert(Zelle(z, i))) + 2 > breite(i) Then breite(i) = Len(Wert(Zelle(z, i))) + 2
            Next i
            If LCase$(Zelle(z, 0)) = "gutschrift" Then Exit For
        End If
    Next z
    nameBreite = DRUCKBREITE
    For i = 1 To maxSp
        nameBreite = nameBreite - breite(i)
    Next i
    If nameBreite < NAME_MIN Then nameBreite = NAME_MIN

    phase = 0
    For Each z In zeilen
        c0 = Zelle(z, 0)
        txt = ZeilenText(z)
        If Len(txt) = 0 Then
            leer = leer + 1
            If leer <= 2 Then out = out & vbLf
            GoTo weiter
        End If
        leer = 0
        If phase = 0 And c0 = "Artikel" Then phase = 1
        If phase = 0 Then
            If c0 = "An" And Len(txt) = 2 Then GoTo weiter
            If NeuesRegex("^Gutschrift\s*-?\s*Nr").Test(txt) Then
                out = out & "Gutschrift Nr. " & Trim$(CStr(Feld("f_RechNr").Value)) & vbLf
            ElseIf InStr(1, txt, "Lieferdatum", vbTextCompare) > 0 And Len(c0) = 0 Then
                If Len(zeitraum) > 0 Then out = out & RechtsBuendig("Leistungszeitraum: " & zeitraum) & vbLf
            ElseIf Len(c0) = 0 Then
                out = out & RechtsBuendig(txt) & vbLf      ' Ort/Datum, Steuernummer
            Else
                out = out & txt & vbLf
            End If
        ElseIf phase = 1 Then
            ' Tabelle: Artikeltext links (mehrzeilig möglich), Werte in ihren Spalten rechtsbündig
            s = vbNullString
            If Len(c0) > 0 Then
                teile = Split(Replace(c0, vbCr, ""), vbLf)
                For k = 0 To UBound(teile) - 1
                    out = out & Left$(OhneDoppelLeer(teile(k)), DRUCKBREITE) & vbLf
                Next k
                s = Left$(OhneDoppelLeer(teile(UBound(teile))), nameBreite - 1)
            End If
            s = s & Space$(nameBreite - Len(s))
            For i = 1 To maxSp
                If i <= UBound(z) Then
                    s = s & Space$(breite(i) - Len(Wert(Zelle(z, i)))) & Wert(Zelle(z, i))
                Else
                    s = s & Space$(breite(i))
                End If
            Next i
            out = out & RTrim$(s) & vbLf
            If LCase$(c0) = "gutschrift" Then phase = 2
        Else
            out = out & txt & vbLf
        End If
weiter:
    Next z
    GutschriftDruckText = out
End Function

'------------------------------------------------------------------------------
' Lesen
'------------------------------------------------------------------------------
' Datei als Text: UTF-16 (BOM FF FE), UTF-8 (BOM), sonst Windows-1252 oder OEM 850
' ("Text (MS-DOS)"), erkannt an der Kodierung der Umlaute
Private Function TextLesen(ByVal pfad As String) As String
    Dim st As Object, b() As Byte, i As Long, nAnsi As Long, nOem As Long, cs As String
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.LoadFromFile pfad
    If st.Size = 0 Then st.Close: Exit Function
    b = st.Read
    If UBound(b) >= 1 Then
        If b(0) = &HFF And b(1) = &HFE Then cs = "Unicode"
    End If
    If Len(cs) = 0 And UBound(b) >= 2 Then
        If b(0) = &HEF And b(1) = &HBB And b(2) = &HBF Then cs = "UTF-8"
    End If
    If Len(cs) = 0 Then
        For i = 0 To UBound(b)
            Select Case b(i)
                Case &HE4, &HF6, &HFC, &HDF, &HC4, &HD6, &HDC: nAnsi = nAnsi + 1     ' ä ö ü ß Ä Ö Ü in Windows-1252
                Case &H84, &H94, &H81, &HE1, &H8E, &H99, &H9A: nOem = nOem + 1       ' dieselben in Codepage 850
            End Select
        Next i
        If nOem > nAnsi Then cs = "ibm850" Else cs = "Windows-1252"
    End If
    st.Position = 0
    st.Type = 2
    On Error Resume Next
    st.Charset = cs
    If Err.Number <> 0 Then                 ' Zeichensatz auf diesem PC unbekannt
        Err.Clear
        st.Charset = "Windows-1252"
        Protokoll "Warnung", "Gutschrift: Zeichensatz " & cs & " nicht verfügbar, gelesen als Windows-1252 (Umlaute prüfen)."
    End If
    On Error GoTo 0
    TextLesen = st.ReadText(-1)
    st.Close
    If Left$(TextLesen, 1) = ChrW(&HFEFF) Then TextLesen = Mid$(TextLesen, 2)
End Function

' Zeilen mit Zellen (Tabulator-getrennt). Zellen in Anführungszeichen dürfen
' Zeilenumbrüche und Tabulatoren enthalten ("" = ein Anführungszeichen).
Private Function TextZeilen(ByVal t As String) As Collection
    Dim erg As New Collection, zellen As Collection, s As String, i As Long, ch As String
    Dim inQ As Boolean, n As Long
    t = Replace(t, vbCrLf, vbLf)
    t = Replace(t, vbCr, vbLf)
    Set zellen = New Collection
    n = Len(t)
    i = 1
    Do While i <= n
        ch = Mid$(t, i, 1)
        If inQ Then
            If ch = """" Then
                If Mid$(t, i + 1, 1) = """" Then
                    s = s & """": i = i + 1
                Else
                    inQ = False
                End If
            Else
                s = s & ch
            End If
        ElseIf ch = """" And Len(s) = 0 Then
            inQ = True
        ElseIf ch = vbTab Then
            zellen.Add s: s = vbNullString
        ElseIf ch = vbLf Then
            zellen.Add s: s = vbNullString
            erg.Add ZellenArray(zellen)
            Set zellen = New Collection
        Else
            s = s & ch
        End If
        i = i + 1
    Loop
    If Len(s) > 0 Or zellen.Count > 0 Then
        zellen.Add s
        erg.Add ZellenArray(zellen)
    End If
    Set TextZeilen = erg
End Function

Private Function ZellenArray(ByVal c As Collection) As Variant
    Dim a() As String, i As Long
    ReDim a(0 To c.Count - 1)
    For i = 1 To c.Count
        a(i - 1) = c(i)
    Next i
    ZellenArray = a
End Function

' Zelle i einer Zeile, ohne Leerzeichen am Rand; fehlt sie, leer
Private Function Zelle(ByVal z As Variant, ByVal i As Long) As String
    If i < 0 Or i > UBound(z) Then Exit Function
    Zelle = Trim$(Replace(z(i), Chr$(160), " "))
End Function

' Alle Zellen einer Zeile mit einem Leerzeichen dazwischen (Zeilenumbrüche als Leerzeichen)
Private Function ZeilenText(ByVal z As Variant) As String
    Dim i As Long, s As String
    For i = 0 To UBound(z)
        If Len(Zelle(z, i)) > 0 Then s = s & " " & Zelle(z, i)
    Next i
    ZeilenText = OhneDoppelLeer(s)
End Function

Private Function OhneDoppelLeer(ByVal s As String) As String
    s = Trim$(Replace(Replace(Replace(s, vbLf, " "), vbCr, " "), vbTab, " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    OhneDoppelLeer = s
End Function

' Zellwert für das PDF: Euro-Zeichen ("?" aus dem MS-DOS-Text) wiederherstellen
Private Function Wert(ByVal s As String) As String
    s = OhneDoppelLeer(s)
    If Right$(s, 1) = "?" Then
        If NeuesRegex("^(-|-?[\d.]+,\d+)\s*\?$").Test(s) Then s = Left$(s, Len(s) - 1) & ChrW(8364)
    End If
    Wert = s
End Function

Private Function RechtsBuendig(ByVal s As String) As String
    If Len(s) >= DRUCKBREITE Then RechtsBuendig = s Else RechtsBuendig = Space$(DRUCKBREITE - Len(s)) & s
End Function

' Betrag aus einer Zelle: "1.372,33 €", "10,29 ?", "-   €" (= 0). Empty = kein Betrag.
Private Function BetragAus(ByVal s As String) As Variant
    s = Replace(Replace(Replace(Replace(s, ChrW(8364), ""), "?", ""), "EUR", ""), " ", "")
    If s = "-" Then BetragAus = CCur(0): Exit Function
    If NeuesRegex("^-?(\d{1,3}(\.\d{3})+|\d+)(,\d+)?-?$").Test(s) Then BetragAus = ZahlDE(s)
End Function

' Letzter Betrag einer Zeile (Spalte Betrag); Prozentwerte zählen nicht
Private Function LetzterBetrag(ByVal z As Variant) As Variant
    Dim i As Long, v As Variant
    For i = UBound(z) To 1 Step -1
        If InStr(Zelle(z, i), "%") = 0 Then
            v = BetragAus(Zelle(z, i))
            If Not IsEmpty(v) Then LetzterBetrag = v: Exit Function
        End If
    Next i
End Function

' "38 Ka." -> 38, Kasten (XCR); "0 Fa." -> Fass (XKG); sonst Einstellung "Einheit Ware"
Private Sub MengeLesen(ByVal s As String, ByRef menge As Double, ByRef einheit As String)
    Dim m As Object
    menge = 0
    einheit = EinstellungOderLeer("Einheit Ware")
    If Len(einheit) = 0 Then einheit = "C62"
    Set m = Treffer(NeuesRegex("^(-?[\d.]*\d(?:,\d+)?)\s*([A-Za-z]*)"), Trim$(s))
    If m Is Nothing Then Exit Sub
    menge = CDbl(ZahlDE(m.SubMatches(0)))
    Select Case LCase$(m.SubMatches(1))
        Case "ka", "kasten", "ki", "kiste": einheit = "XCR"
        Case "fa", "fass", "fs": einheit = "XKG"
        Case "fl", "flasche", "flaschen": einheit = "XBO"
        Case "l", "liter", "ltr": einheit = "LTR"
    End Select
End Sub

' Abzug "./. Abholvergütung Flaschenbier | 1320,00 Liter | 0,02 € | 26,40 €" oder
' "./. Skonto | 1.372,33 € | 3,4% | 46,66 €" als Nachlass auf Belegebene (BG-20).
' Abzüge mit 0 entfallen. Menge x Satz wird gegen den Betrag geprüft.
Private Sub AbzugAnhaengen(ByVal z As Variant, ByRef n As Long)
    Dim bez As String, betrag As Variant, mitte As Collection, i As Long, s As String
    Dim a As Variant, b As Variant, erwartet As Currency, m As Object
    betrag = LetzterBetrag(z)
    bez = OhneDoppelLeer(Mid$(Zelle(z, 0), 4))
    If IsEmpty(betrag) Then Protokoll "Info", "Nicht übernommen: " & ZeilenText(z): Exit Sub
    If betrag = 0 Then Exit Sub
    Set mitte = New Collection
    For i = 1 To UBound(z)
        s = Zelle(z, i)
        If Len(s) > 0 Then mitte.Add Wert(s)
    Next i
    If mitte.Count > 0 Then mitte.Remove mitte.Count           ' letzter Wert = Betrag
    If InStr(1, bez, "Skonto", vbTextCompare) > 0 And mitte.Count = 2 Then
        a = BetragAus(mitte(1))
        Set m = Treffer(NeuesRegex("(\d+(?:,\d+)?)\s*%"), mitte(2))
        If Not IsEmpty(a) And Not m Is Nothing Then
            bez = bez & " " & m.SubMatches(0) & " % auf " & Format$(a, "#,##0.00") & " EUR"
            erwartet = RundenKfm(CCur(a) * ZahlDE(m.SubMatches(0)) / 100)
        End If
    ElseIf mitte.Count = 2 Then
        a = ErsteZahl(mitte(1)): b = BetragAus(mitte(2))
        bez = bez & " " & mitte(1) & " x " & Replace(Replace(mitte(2), ChrW(8364), ""), " ", "") & " EUR"
        If Not IsEmpty(a) And Not IsEmpty(b) Then erwartet = RundenKfm(CCur(a) * CCur(b))
    End If
    PositionAnhaengen "Nachlass", "", bez, 1, "", CCur(betrag), -CCur(betrag), ""
    n = n + 1
    If erwartet <> 0 And erwartet <> CCur(betrag) Then
        Protokoll "Warnung", bez & ": berechnet " & Format$(erwartet, "#,##0.00") & ", laut Beleg " & Format$(betrag, "#,##0.00") & "."
    End If
End Sub

' Erste Zahl einer Zelle ("1320,00 Liter" -> 1320; "94 Ka." -> 94), Empty = keine
Private Function ErsteZahl(ByVal s As String) As Variant
    Dim m As Object
    Set m = Treffer(NeuesRegex("^-?(\d{1,3}(\.\d{3})+|\d+)(,\d+)?"), Trim$(s))
    If Not m Is Nothing Then ErsteZahl = ZahlDE(m.Value)
End Function

' USt-Satz und Kategorie für alle Zeilen (Gutschriften: ein Satz, Normalsatz S)
Private Sub UStSetzen(ByVal satz As Double)
    Dim ws As Worksheet, z As Long
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    For z = 2 To ws.Cells(ws.Rows.Count, SP_TYP).End(xlUp).Row
        ws.Cells(z, SP_USTSATZ).Value = satz
        ws.Cells(z, SP_USTKAT).Value = IIf(satz = 0, "Z", "S")
    Next z
End Sub

' Anschrift: letzte Zeile "PLZ Ort", davor Straße, davor Name (mehrzeilig). Name
' (Leerzeichen vereinheitlicht) ist zugleich der Schlüssel im Blatt "Empfaenger".
Private Sub AnschriftSetzen(ByVal a As Collection)
    Dim i As Long, p As Long, m As Object, name As String, nameBis As Long
    For i = a.Count To 1 Step -1
        Set m = Treffer(NeuesRegex("^(\d{4,5})\s+(.+)$"), OhneDoppelLeer(a(i)))
        If Not m Is Nothing Then p = i: Exit For
    Next i
    If p = 0 Then
        Protokoll "Warnung", "Gutschrift: Anschrift ohne Zeile 'PLZ Ort' gefunden. Bitte Name, Straße, PLZ und Ort im Blatt 'Rechnung' prüfen."
        nameBis = 1
        If a.Count >= 2 Then Feld("f_KStrasse").Value = OhneDoppelLeer(a(2))
    Else
        Feld("f_KPLZ").Value = "'" & Right$("0" & m.SubMatches(0), 5)
        Feld("f_KOrt").Value = Trim$(m.SubMatches(1))
        If p >= 3 Then
            Feld("f_KStrasse").Value = OhneDoppelLeer(a(p - 1))
            nameBis = p - 2
        Else
            nameBis = p - 1                         ' nur Name und PLZ Ort
        End If
    End If
    For i = 1 To nameBis
        If i <= a.Count Then name = name & " " & OhneDoppelLeer(a(i))
    Next i
    name = OhneDoppelLeer(name)
    If Len(name) = 0 Then Err.Raise vbObjectError + 76, , "In der Gutschrift wurde keine Anschrift (nach 'An') gefunden."
    Feld("f_KName").Value = name
    Feld("f_KundenNr").Value = "'" & KundenNrZuName(name)  ' leer = Händler fehlt (Fehler beim Prüfen)
    Feld("f_KLand").Value = "DE"
End Sub

' "Gutschrift für Abrechnung ... - November 2026" -> 01.11.2026 bis 30.11.2026
Private Function ZeitraumAusTitel(ByVal t As String, ByRef von As Date, ByRef bis As Date) As Boolean
    Dim m As Object, monat As Long, namen() As String, i As Long
    Set m = Treffer(NeuesRegex("([A-Za-z" & ChrW(228) & "]+)\s+(\d{4})\s*$"), Trim$(t))
    If m Is Nothing Then Set m = Treffer(NeuesRegex("([A-Za-z" & ChrW(228) & "]+)\s+(\d{4})"), t)
    If m Is Nothing Then Exit Function
    namen = Split(MONATE, ",")
    For i = 0 To UBound(namen)
        If LCase$(m.SubMatches(0)) = namen(i) Then monat = i + 1: Exit For
    Next i
    If monat = 0 Then Exit Function
    von = DateSerial(CInt(m.SubMatches(1)), monat, 1)
    bis = DateSerial(CInt(m.SubMatches(1)), monat + 1, 0)
    ZeitraumAusTitel = True
End Function

' Beim Prüfen (modEinlesen.EmpfaengerNachtragen über ProduktAufruf): Kundennummer fehlt noch,
' weil der Händler erst nach dem Einlesen im Blatt Empfaenger angelegt wurde: erneut suchen
Public Sub GutschriftHaendlerNachsuchen()
    Dim kd As String
    On Error Resume Next
    If Len(Trim$(CStr(Feld("f_KundenNr").Value))) > 0 Then Exit Sub
    kd = KundenNrZuName(CStr(Feld("f_KName").Value))
    If Len(kd) = 0 Then Exit Sub
    Feld("f_KundenNr").Value = "'" & kd
    Protokoll "Info", "Gutschrift: Händler '" & Feld("f_KName").Value & "' im Blatt 'Empfaenger' gefunden, Kundennummer " & kd & "."
End Sub

' Die Gutschrift enthält keine Kundennummer: Händler über die Spalte "Name" im Blatt
' "Empfaenger" suchen (Groß-/Kleinschreibung und Leerzeichen egal) und dessen Kundennummer
' nehmen, z. B. die echte BSI-Kundennummer (ab 1.27.2). Gibt es den Namen mehrfach (z. B.
' zwei Kundennummern für denselben Händler), gewinnt die Zeile mit Steuernummer oder
' Kunden-IBAN, also die als Gutschrift-Händler gepflegte (ab 1.27.3). Nicht gefunden = leer
' (ab 1.27.4, Frank: kein Name als Kundennummer; GutschriftPruefen meldet dann einen Fehler).
Private Function KundenNrZuName(ByVal name As String) As String
    Dim ws As Worksheet, z As Long, letzte As Long, such As String
    Dim erste As String, gepflegt As String, anzahl As Long, nGepflegt As Long, kd As String
    On Error GoTo Ende
    Set ws = ThisWorkbook.Worksheets("Empfaenger")
    such = LCase$(OhneDoppelLeer(name))
    letzte = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For z = 2 To letzte
        kd = Trim$(CStr(ws.Cells(z, 1).Value))
        If Len(kd) > 0 And LCase$(OhneDoppelLeer(CStr(ws.Cells(z, 2).Value))) = such Then
            anzahl = anzahl + 1
            If anzahl = 1 Then erste = kd
            If ZeileGepflegt(ws, z) Then
                nGepflegt = nGepflegt + 1
                If nGepflegt = 1 Then gepflegt = kd
            End If
        End If
    Next z
    If nGepflegt > 0 Then
        KundenNrZuName = gepflegt
        If nGepflegt > 1 Then Protokoll "Warnung", "Gutschrift: '" & name & "' steht mehrfach mit Steuernummer/Kunden-IBAN im Blatt 'Empfaenger'. Verwendet wird Kundennr. " & gepflegt & "."
    ElseIf anzahl > 0 Then
        KundenNrZuName = erste
        If anzahl > 1 Then Protokoll "Warnung", "Gutschrift: '" & name & "' steht " & anzahl & "-mal im Blatt 'Empfaenger'. Verwendet wird Kundennr. " & erste & _
                                              ". Für eine eindeutige Zuordnung beim richtigen Eintrag Steuernummer oder Kunden-IBAN eintragen."
    Else
        KundenNrZuName = KundenNrZuStNr(ws, letzte, name)
    End If
Ende:
End Function

' Name nicht gefunden: über die Steuernummer laut Beleg suchen (ab 1.29.6). Mehrere
' Firmen können unter einer Kundennummer laufen (Gessner 16.12.2026: alle Sagasser-GmbHs
' = 29009, gleiche Steuernummer). Vergleich nur der Ziffern (StNrNormal).
Private Function KundenNrZuStNr(ByVal ws As Worksheet, ByVal letzte As Long, ByVal name As String) As String
    Dim sp As Long, spStNr As Long, z As Long, such As String, kd As String, anzahl As Long
    such = StNrNormal(StNrBeleg)
    If Len(such) = 0 Then Exit Function
    For sp = 1 To ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        If CStr(ws.Cells(1, sp).Value) = "Steuernummer" Or CStr(ws.Cells(1, sp).Value) = "StNr" Then spStNr = sp: Exit For
    Next sp
    If spStNr = 0 Then Exit Function
    For z = 2 To letzte
        kd = Trim$(CStr(ws.Cells(z, 1).Value))
        If Len(kd) > 0 And StNrNormal(CStr(ws.Cells(z, spStNr).Value)) = such Then
            anzahl = anzahl + 1
            If anzahl = 1 Then KundenNrZuStNr = kd
        End If
    Next z
    If anzahl = 0 Then Exit Function
    Protokoll "Info", "Gutschrift: '" & name & "' über die Steuernummer " & StNrBeleg & " gefunden, Kundennr. " & KundenNrZuStNr & "."
    If anzahl > 1 Then Protokoll "Warnung", "Gutschrift: Steuernummer " & StNrBeleg & " steht " & anzahl & "-mal im Blatt 'Empfaenger'. Verwendet wird Kundennr. " & KundenNrZuStNr & "."
End Function

' Hat die Empfänger-Zeile eine Steuernummer oder Kunden-IBAN (Spaltenköpfe geprüft)?
Private Function ZeileGepflegt(ByVal ws As Worksheet, ByVal z As Long) As Boolean
    Dim sp As Long
    For sp = 1 To ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        Select Case CStr(ws.Cells(1, sp).Value)
            Case "Steuernummer", "Kunden-IBAN", "StNr", "KIBAN"     ' auch Feldnamen (ältere Versionen nach BlattLaden)
                If Len(Trim$(CStr(ws.Cells(z, sp).Value))) > 0 Then ZeileGepflegt = True: Exit Function
        End Select
    Next sp
End Function
