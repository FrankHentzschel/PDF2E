Attribute VB_Name = "modParserXL"
'==============================================================================
' Einlese-Vorlage für Excel-Rechnungen aus der BSI-Software (Blatt "PA400_00").
'
' Aufbau (alle Werte als Text mit Leerzeichen, deutsches Zahlenformat):
'   D4..D7   Anschrift, letzte Zeile "PLZ Ort"
'   I.. "Kun-Nr.    RechNr", darunter "11104   2602271"; K darunter: Datum
'   Ab "Art-Nr": B Art-Nr, D Bezeichnung, H Ka/Fa, I Flaschen, J Liter,
'                K Preis, L Betrag. Fässer: Preis je 100 Liter.
'   "LEERGUT-KONTO:": A Stock-Nr, B Bezeichnung, F alter Saldo, G geliefert,
'                H zurück, I neuer Saldo, J Differenz, K Pfandsatz, L Betrag
'   Summen in G/I/L: Zwischensumme (incl. ... Pfand), "+ 19,00 % MwSt",
'                RECHNUNGSBETRAG bzw. "G U T - S C H R I F T" (negative Beträge,
'                ab 1.16.1; bleibt Rechnungsart 380 mit negativen Beträgen wie die
'                Minus-Rechnung in PDF2E)
'   Zwischen WARENWERT und Leergut (ab 1.16.2): Nachlasszeilen wie
'                "Skontoabzug 14 Tage | Vergütungssortiment | 470,00 | EU | 2,00 | -9,40"
'                (D Text, F Zusatz, I Basis, K Prozent, L Betrag) als Nachlass auf
'                Belegebene, "NETTOWERT:" ersetzt den Warenwert für den Abgleich.
'   Zahlungsfrist: "Zahlbar innerhalb 14 Tagen ...", "Zahlbar sofort", "... nach
'                n Tagen ... fällig" -> ZielTageRechnung (Zahlungskondition wie PDF2E)
'   Lieferort ohne "Lieferort:" (ab 1.16.3): Zeile "GW 77 Eibenstock, Schneeberger
'                Str. 13c" in Spalte D zwischen WARENWERT und Leergut (Filiale des
'                Rechnungsempfängers, RE 2602557) -> Name, Straße, Ort = letztes Wort
'                des Namens (keine PLZ auf der Rechnung)
'   Ab 1.16.4: Rückware (Betrag negativ, Menge positiv, danach "** Rückware **")
'                -> negative Menge; jede "Lieferschein:"-Zeile beendet einen
'                vorherigen Block "Leergutrückgabe:"; "SEPA-Basislastschrift" im
'                Hinweistext -> Zahlungskondition mit Lastschrift (Zahlungsart 59)
'   Ab 1.16.5: Mehrseitige Rechnung: "ÜBERTRAG" am Seitenende, Folgeseite mit
'                Anschrift, Kopf (Kun-Nr), "Art-Nr" und "ÜBERTRAG" wird übersprungen,
'                der Abschnitt läuft weiter. Rabattzeile unter einer Position
'                ("./. 2,00% Rabatt", nur Betrag in L) als Nachlass auf Belegebene.
'   Ab 1.16.6: "CO2-Mietabrechnung:" nach NETTOWERT: Zeilen B Flaschen-Nr, D
'                geliefert am, G zurück, J Tage, K Satz, L Betrag -> Position (Einheit
'                DAY), erhöht den Warenwert für den Abgleich (wie PDF2E)
'   Ab 1.16.7: Zeile mit Preis und Betrag nach "Leergutrückgabe:" ist eine Ware
'                und beendet den Leergut-Block.
'   Ab 1.29.0: alle Lieferscheine mit Datum ins Feld f_Lieferscheine ("229437 vom
'                27.11.2026; 229446 vom 27.11.2026"), Hinweis "Es bestehen
'                Vereinbarungen ... Minderungen des Entgeltes ..." ins Feld f_Hinweis.
' Zeilensprung: "GoTo naechste" zählt selbst eine Zeile weiter, deshalb springt
' der Code davor nur um die zu überspringenden Zeilen minus eins.
' Python-Nachbau zum Testen: tests/xl_parser_test.py
'==============================================================================
Option Explicit

Private Enum Abschnitt
    abKopf = 0
    abPositionen = 1
    abLeergutInfo = 2
    abLeergut = 3
    abSummen = 4
    abCO2 = 5
End Enum

Public Sub ParseXL(ByVal ws As Worksheet)
    Dim z As Long, letzte As Long, modus As Abschnitt, m As Object, kopfZeile As Long
    Dim a As String, b As String, d As String, g As String, i As String, k As String, l As String
    Dim reLS As Object, reInkl As Object, reSatz As Object, gKurz As String
    Dim steuerSaetze As New Collection, mwstSumme As Currency
    Dim seitenEnde As Boolean, neueSeite As Boolean, letzteBez As String
    Dim lsListe As String, hinweisText As String

    Set reLS = NeuesRegex("Lieferschein:\s+(\d+)\s+vom\s+(\d{1,2}\.\d{1,2}\.\d{4})")
    Set reInkl = NeuesRegex("\(incl\.\s+(-?[\d.,]+-?)\s+Pfand\)")
    Set reSatz = NeuesRegex("([\d,]+)\s*%\s*MwSt")

    letzte = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    z = 1
    Do While z <= letzte
        a = ZellText(ws, z, 1): b = ZellText(ws, z, 2): d = ZellText(ws, z, 4)
        g = ZellText(ws, z, 7): gKurz = UCase$(Replace(Replace(g, " ", ""), "-", "")): i = ZellText(ws, z, 9): k = ZellText(ws, z, 11): l = ZellText(ws, z, 12)

        ' Mehrseitig: von "ÜBERTRAG" bis zum Kopf der nächsten Seite nichts auswerten
        If seitenEnde Then
            If InStr(i, "Kun-Nr") > 0 Then
                seitenEnde = False
                neueSeite = True
                z = z + 1
            End If
            GoTo naechste
        End If
        If UCase$(d) = "ÜBERTRAG" Then
            If neueSeite Then neueSeite = False Else seitenEnde = True
            GoTo naechste
        End If
        If neueSeite And b = "Art-Nr" Then GoTo naechste      ' Abschnitt der Vorseite läuft weiter

        If InStr(i, "Kun-Nr") > 0 And kopfZeile > 0 Then
            z = z + 1                                    ' Kopf einer Folgeseite ohne ÜBERTRAG: nur überspringen
            neueSeite = True
            GoTo naechste
        ElseIf InStr(i, "Kun-Nr") > 0 Then
            KopfLesen ws, z
            kopfZeile = z
            z = z + 1                                    ' Wertezeile überspringen (bis 1.16.0: + 2, dann fehlte "Art-Nr" direkt darunter)
            GoTo naechste
        End If

        If b = "Art-Nr" Then
            modus = abPositionen
        ElseIf Left$(b, 13) = "LEERGUT-KONTO" Then
            modus = abLeergut
            z = z + 1                                    ' zweite Überschriftenzeile überspringen (bis 1.16.0: + 2, dann fehlte die erste Leergutzeile)
            GoTo naechste
        ElseIf Left$(b, 1) = ChrW(&H2500) Then          ' Trennlinie
            If modus = abLeergut Then modus = abSummen
            If modus = abLeergutInfo Then modus = abPositionen
        ElseIf d = "WARENWERT:" Then
            Feld("f_PDF_Warenwert").Value = ZahlDE(l)
            modus = abSummen
        ElseIf g = "Zwischensumme" Then
            Set m = Treffer(reInkl, i)
            If Not m Is Nothing Then Feld("f_PDF_Pfand").Value = ZahlDE(m.SubMatches(0))
            Feld("f_PDF_Netto").Value = ZahlDE(l)
        ElseIf Left$(g, 1) = "+" And InStr(g, "MwSt") > 0 Then
            Set m = Treffer(reSatz, g)
            If Not m Is Nothing Then steuerSaetze.Add CDbl(ZahlDE(m.SubMatches(0)))
            mwstSumme = mwstSumme + ZahlDE(l)
        ElseIf Len(l) = 0 And ZahlungszielZeile(d) Then
            ' Zahlungsfrist erkannt (Text ist der Zahlungshinweis)
        ElseIf modus = abSummen And d = "NETTOWERT:" Then
            Feld("f_PDF_Warenwert").Value = ZahlDE(l)     ' Warenwert nach Nachlässen, ersetzt WARENWERT für den Abgleich
        ElseIf modus = abSummen And Len(d) > 0 And Len(k) > 0 And Len(l) > 0 Then
            NachlassLesen ws, z
        ElseIf gKurz = "RECHNUNGSBETRAG" Or gKurz = "MINUSRECHNUNGSBETRAG" Or gKurz = "GUTSCHRIFT" Then
            Feld("f_PDF_Brutto").Value = ZahlDE(l)
        ElseIf modus = abPositionen Or modus = abLeergutInfo Then
            Set m = Treffer(reLS, d)
            If Not m Is Nothing Then
                modus = abPositionen                     ' neuer Lieferschein: "Leergutrückgabe:" davor ist zu Ende
                If Len(Feld("f_LSNr").Value) = 0 Then
                    Feld("f_LSNr").Value = "'" & m.SubMatches(0)
                    Feld("f_LSDatum").Value = DatumDE(m.SubMatches(1))
                Else
                    Protokoll "Info", "Weiterer Lieferschein " & m.SubMatches(0) & " vom " & m.SubMatches(1) & _
                                      ". Alle Lieferscheine stehen mit Datum als Freitext in der E-Rechnung."
                End If
                ' alle Lieferscheine mit Liefertag (Fiedler 07.12.2026, Hauptzollamt; ab 1.29.0)
                lsListe = lsListe & IIf(Len(lsListe) > 0, "; ", "") & m.SubMatches(0) & " vom " & m.SubMatches(1)
                ' Sofortrechnung (Fiedler, Programm 200): in Spalte B steht die eigene
                ' Auftragsnummer, die Lieferscheinnummer ist eine andere (ab XL2E 1.42.0)
                If IsNumeric(b) And b <> m.SubMatches(0) Then
                    lsListe = lsListe & " (Auftrag " & b & ")"
                    Protokoll "Info", "Sofortrechnung: Auftragsnummer " & b & " zu Lieferschein " & m.SubMatches(0) & _
                                      " steht als Freitext in der E-Rechnung."
                End If
            ElseIf Left$(d, 10) = "Lieferort:" Then
                Feld("f_LName").Value = Trim$(Mid$(d, 11))
            ElseIf d = "Leergutrückgabe:" Then
                modus = abLeergutInfo
            ElseIf Len(k) > 0 And Len(l) > 0 Then
                ' Mit Preis und Betrag ist es eine Ware, auch direkt nach "Leergutrückgabe:"
                ' (dort stehen nur Mengen; RE 2602572: Kohlensäure-Gutschrift ohne neuen Lieferschein)
                modus = abPositionen
                PositionLesen ws, z
                letzteBez = Application.WorksheetFunction.Trim(ZellText(ws, z, 2) & " " & d)
            ElseIf modus = abPositionen And Len(b) = 0 And Len(k) = 0 And Len(l) > 0 And Len(d) > 0 Then
                ' "./.    2,00% Rabatt" unter einer Position, nur Betrag: Nachlass auf Belegebene
                RabattLesen Application.WorksheetFunction.Trim(Replace(d, "./.", "")), ZahlDE(l), letzteBez
            ElseIf InStr(1, d, "Rückware", vbTextCompare) > 0 Then
                Protokoll "Info", "Rückware: die Position darüber geht mit negativer Menge in die E-Rechnung."
            ElseIf Len(b) > 0 Or Len(d) > 0 Or HatZahl(l) Then
                Protokoll "Info", IIf(modus = abLeergutInfo And Not HatZahl(l), "Leergutrückgabe (nur Information): ", "Nicht übernommen: ") & _
                                  "Zeile " & z & ": " & Application.WorksheetFunction.Trim(b & " " & d) & IIf(HatZahl(l), " | Betrag " & l, "")
            End If
        ElseIf modus = abSummen And Left$(d, 18) = "CO2-Mietabrechnung" Then
            modus = abCO2
        ElseIf modus = abCO2 Then
            If Len(k) > 0 And Len(l) > 0 And b <> "Nr" Then
                CO2Lesen ws, z
            ElseIf HatZahl(l) And b <> "Nr" Then
                Protokoll "Info", "Nicht übernommen: Zeile " & z & " (CO2-Miete): " & Application.WorksheetFunction.Trim(b & " " & d) & " | Betrag " & l
            End If
        ElseIf modus = abLeergut Then
            If Len(k) > 0 Then
                PfandLesen ws, z
            ElseIf HatZahl(l) Then
                Protokoll "Info", "Nicht übernommen: Zeile " & z & " (Leergut): " & Application.WorksheetFunction.Trim(b & " " & d) & " | Betrag " & l
            End If
        ElseIf modus = abSummen And HatZahl(l) Then
            Protokoll "Info", "Nicht übernommen: Zeile " & z & " (Summenblock): " & Application.WorksheetFunction.Trim(b & " " & d & " " & g) & " | Betrag " & l
        ElseIf modus = abSummen And Len(d) > 0 Then
            If Not LieferortZeile(d) Then
                Protokoll "Info", "Hinweis auf der Rechnung: " & d
                hinweisText = hinweisText & d & vbLf
            End If
        End If
naechste:
        z = z + 1
    Loop

    If kopfZeile = 0 Then Err.Raise vbObjectError + 40, , "Rechnungskopf (Kun-Nr./RechNr) nicht gefunden. Ist das eine BSI-Excel-Rechnung?"
    AnschriftLesen ws, kopfZeile
    If Len(Trim$(CStr(Feld("f_LName").Value))) = 0 And (Len(Trim$(CStr(Feld("f_LZeile2").Value))) > 0 Or _
       Len(Trim$(CStr(Feld("f_LGLN").Value))) > 0) Then Feld("f_LName").Value = Feld("f_KName").Value
    If NameVorhanden("f_Lieferscheine") Then Feld("f_Lieferscheine").Value = "'" & lsListe
    EntgeltHinweisXL hinweisText
    Feld("f_PDF_MwSt").Value = mwstSumme
    SteuersatzSetzen steuerSaetze
End Sub

' Hinweis auf Entgeltminderungen aus den Textzeilen unter der Rechnung (ab 1.29.0,
' Fiedler 07.12.2026): "Es bestehen Vereinbarungen, aus denen sich nachträgliche /
' Minderungen des Entgeltes ergeben können." Der Satz steht über zwei Zeilen und
' endet am Punkt (höchstens 3 Zeilen). Ergebnis im Feld f_Hinweis, in der
' E-Rechnung als Freitext mit Code AAK (BT-21/BT-22), wie bei PDF2E.
Private Sub EntgeltHinweisXL(ByVal text As String)
    Dim z() As String, i As Long, j As Long, h As String
    If Not NameVorhanden("f_Hinweis") Or Len(text) = 0 Then Exit Sub
    z = Split(text, vbLf)
    For i = 0 To UBound(z)
        h = Application.WorksheetFunction.Trim(z(i))
        If InStr(1, h, "Es bestehen Vereinbarungen", vbTextCompare) > 0 Or _
           InStr(1, h, "Bez" & ChrW(252) & "glich der Entgeltminderung", vbTextCompare) > 0 Then
            j = i
            Do While Right$(h, 1) <> "." And j < i + 2 And j < UBound(z)
                j = j + 1
                h = h & " " & Application.WorksheetFunction.Trim(z(j))
            Loop
            Feld("f_Hinweis").Value = Trim$(h)
            Protokoll "Info", "Hinweis auf Entgeltminderungen übernommen (BT-22, Code AAK): " & Trim$(h)
            Exit Sub
        End If
    Next i
End Sub

' "Kun-Nr.    RechNr" / "Datum" in Zeile z, Werte in der Zeile darunter
Private Sub KopfLesen(ByVal ws As Worksheet, ByVal z As Long)
    Dim t() As String, s As String
    s = Application.WorksheetFunction.Trim(ZellText(ws, z + 1, 9))
    t = Split(s, " ")
    If UBound(t) < 1 Then Err.Raise vbObjectError + 41, , "Kundennummer und Rechnungsnummer nicht lesbar: '" & s & "'"
    Feld("f_KundenNr").Value = "'" & t(0)
    Feld("f_RechNr").Value = "'" & t(1)
    Feld("f_RechDatum").Value = DatumDE(ZellText(ws, z + 1, 11))
End Sub

' Anschrift in Spalte D oberhalb des Rechnungskopfs: Name (eine oder mehrere
' Zeilen), Straße, "PLZ Ort"
Private Sub AnschriftLesen(ByVal ws As Worksheet, ByVal bisZeile As Long)
    Dim z As Long, zeilen As New Collection, n As Long, name As String, m As Object, zusatz As String, mz As Object
    Dim plz4 As Boolean
    For z = 1 To bisZeile - 1
        If Len(ZellText(ws, z, 4)) > 0 Then zeilen.Add Application.WorksheetFunction.Trim(ZellText(ws, z, 4))
    Next z
    For n = zeilen.Count To 1 Step -1
        Set m = Treffer(NeuesRegex("^(\d{5})\s+(.+)$"), zeilen(n))
        If Not m Is Nothing Then Exit For
    Next n
    If m Is Nothing And zeilen.Count >= 3 And Not OhneERechnung() Then
        ' Vierstellige PLZ in der letzten Zeile: alte Postleitzahl (vor 1993) oder
        ' fehlende führende Null ("9212 Limbach" statt "09212") im BSI-Kundenstamm.
        ' Anschrift wie gedruckt übernehmen und warnen (wie PDF2E 1.64.19, ab XL2E 1.56.18)
        Set m = Treffer(NeuesRegex("^(\d{4})\s+([^\d\s].*)$"), zeilen(zeilen.Count))
        If Not m Is Nothing Then
            n = zeilen.Count
            plz4 = True
        End If
    End If
    If m Is Nothing Or n < 3 Then
        ' Interne Belege (Haustrunk, Vernichtung, Barverkauf ...) haben oft keine
        ' Anschrift mit PLZ; sie bekommen keine E-Rechnung (ab XL2E 1.42.0)
        If OhneERechnung() Then
            For z = 1 To zeilen.Count
                If InStr(1, Replace(zeilen(z), " ", ""), "nichtversenden", vbTextCompare) = 0 Then name = name & IIf(Len(name) > 0, " ", "") & zeilen(z)
            Next z
            Feld("f_KName").Value = name
            Exit Sub
        End If
        Err.Raise vbObjectError + 42, , "Anschrift (Name, Straße, PLZ Ort) in Spalte D nicht erkannt."
    End If
    ' Ortsteil ("OT Groß Kienitz") ist Adresszusatz (BT-51), kein Teil der Firmierung
    For z = 1 To n - 2
        ' Mitgliedsnummer ("Mitgl. Nr: 270 0040", G5) -> ZR-Nummer, nicht in den Namen (wie PDF2E)
        Set mz = Treffer(NeuesRegex("^[Mm]itgl(?:ieds)?\.?\s*-?\s*[Nn]r\.?\s*:?\s*(\d[\d ]*\d)$"), zeilen(z))
        If z > 1 And Not mz Is Nothing Then
            ZRNummerRechnung = Replace(mz.SubMatches(0), " ", "")
            Protokoll "Info", "Mitgliedsnummer " & ZRNummerRechnung & " aus der Anschrift gelesen (ZR-Nummer), nicht in den Namen."
        ElseIf z > 1 And Not Treffer(NeuesRegex("^(OT|Ortsteil)\s+\S"), zeilen(z)) Is Nothing Then
            zusatz = zusatz & IIf(Len(zusatz) > 0, ", ", "") & zeilen(z)
        Else
            name = name & IIf(Len(name) > 0, " ", "") & zeilen(z)
        End If
    Next z
    If Len(zusatz) > 0 And NameVorhanden("f_KZusatz") Then
        Feld("f_KZusatz").Value = zusatz
        Protokoll "Info", "Ortsteil als Adresszusatz übernommen, nicht in den Namen: " & zusatz
    ElseIf Len(zusatz) > 0 Then
        name = name & " " & zusatz              ' ältere Mappe ohne Feld f_KZusatz
    End If
    Feld("f_KName").Value = name
    Feld("f_KStrasse").Value = zeilen(n - 1)
    Feld("f_KPLZ").Value = "'" & m.SubMatches(0)
    Feld("f_KOrt").Value = Trim$(m.SubMatches(1))
    If plz4 Then
        Protokoll "Warnung", "PLZ '" & m.SubMatches(0) & "' des Rechnungsempfängers hat nur 4 Stellen (alte Postleitzahl " & _
            "vor 1993 oder fehlende führende Null, z. B. 9212 statt 09212). Die Anschrift wurde so übernommen, wie sie auf " & _
            "der Rechnung steht. Bitte die Anschrift im BSI-Kundenstamm korrigieren und für diese Rechnung im Blatt " & _
            "'Rechnung' die richtige PLZ eintragen."
    End If
End Sub

' Warenposition. Menge = Ka/Fa, wenn Ka/Fa x Preis den Betrag ergibt; sonst
' Hektoliter (Liter / 100), weil Fassbier je 100 Liter berechnet wird.
Private Sub PositionLesen(ByVal ws As Worksheet, ByVal z As Long)
    Dim artNr As String, bez As String, ka As Double, liter As Double, fl As String
    Dim preis As Currency, betrag As Currency, vz As Long

    artNr = ZellText(ws, z, 2)
    bez = Application.WorksheetFunction.Trim(ZellText(ws, z, 4))
    ka = CDbl(ZahlDE(ZellText(ws, z, 8)))
    fl = ZellText(ws, z, 9)
    liter = CDbl(ZahlDE(ZellText(ws, z, 10)))
    preis = ZahlDE(ZellText(ws, z, 11))
    betrag = ZahlDE(ZellText(ws, z, 12))

    vz = IIf(betrag < 0, -1, 1)                  ' Rückware: Betrag negativ, Mengen positiv gedruckt
    If betrag < 0 And Len(artNr) = 0 Then
        PositionAnhaengen "Nachlass", "", bez, 1, "", -betrag, betrag, ""
    ElseIf ka <> 0 And RundenKfm(CCur(Abs(ka)) * preis) = Abs(betrag) Then
        PositionAnhaengen "Ware", artNr, bez, vz * Abs(ka), Einstellung("Einheit Ware"), preis, betrag, IIf(Len(fl) > 0, fl & " Fl.", "") & IIf(vz < 0, IIf(Len(fl) > 0, ", ", "") & "Rückware", "")
    ElseIf liter <> 0 And RundenKfm(CCur(Abs(liter)) / 100 * preis) = Abs(betrag) Then
        PositionAnhaengen "Ware", artNr, bez, vz * Abs(liter) / 100, "HLT", preis, betrag, Abs(ka) & " Fass, Preis je hl" & IIf(vz < 0, ", Rückware", "")
    ElseIf liter <> 0 And RundenKfm(CCur(Abs(liter)) * preis) = Abs(betrag) Then
        ' Menge in Spalte Liter, Preis je Einheit (Fiedler: Lauge pro Liter, Treber; ab XL2E 1.43.0)
        If InStr(1, bez, "Liter", vbTextCompare) > 0 Or InStr(1, bez, "Ltr", vbTextCompare) > 0 Then
            PositionAnhaengen "Ware", artNr, bez, vz * Abs(liter), "LTR", preis, betrag, IIf(vz < 0, "Rückware", "")
        ElseIf InStr(1, bez, "Treber", vbTextCompare) > 0 Then
            ' Treber in Tonnen (S. Fiedler 15.12.2026; ab XL2E 1.46.4)
            PositionAnhaengen "Ware", artNr, bez, vz * Abs(liter), "TNE", preis, betrag, IIf(vz < 0, "Rückware", "")
        Else
            PositionAnhaengen "Ware", artNr, bez, vz * Abs(liter), "C62", preis, betrag, IIf(vz < 0, "Rückware", "")
            Protokoll "Info", "Position " & artNr & " " & bez & ": Menge " & liter & " aus Spalte Liter, Einheit 'Stück' (C62). Bei Bedarf im Blatt Positionen ändern."
        End If
    ElseIf IsNumeric(fl) And Len(fl) > 0 And ka = 0 And liter = 0 Then
        If CDbl(fl) <> 0 And RundenKfm(CCur(Abs(CDbl(fl))) * preis) = Abs(betrag) Then
            ' Menge in Spalte Flaschen (Fiedler: Glas-Bruch bzw. Fehlmenge; ab XL2E 1.43.0)
            PositionAnhaengen "Ware", artNr, bez, vz * Abs(CDbl(fl)), "XBO", preis, betrag, IIf(vz < 0, "Rückware", "")
        Else
            PositionAnhaengen "Ware", artNr, bez, ka, Einstellung("Einheit Ware"), preis, betrag, "Menge prüfen"
            Protokoll "Warnung", "Position " & artNr & " " & bez & ": Weder Ka/Fa noch Flaschen oder Liter ergeben mit dem Preis den Betrag."
        End If
    Else
        PositionAnhaengen "Ware", artNr, bez, ka, Einstellung("Einheit Ware"), preis, betrag, "Menge prüfen"
        Protokoll "Warnung", "Position " & artNr & " " & bez & ": Weder Ka/Fa noch Flaschen oder Liter ergeben mit dem Preis den Betrag."
    End If
End Sub

' Zeile des Leergutkontos. Lieferung und Rücknahme als getrennte Positionen
' (Einstellung "Pfand aufteilen" = Ja, Standard), sonst die Differenz.
Private Sub PfandLesen(ByVal ws As Worksheet, ByVal z As Long)
    Dim artNr As String, bez As String, einheit As String
    Dim lief As Double, zur As Double, satz As Currency, betrag As Currency

    artNr = ZellText(ws, z, 1)
    bez = "Pfand " & Application.WorksheetFunction.Trim(ZellText(ws, z, 2))
    lief = CDbl(ZahlDE(ZellText(ws, z, 7)))
    zur = CDbl(ZahlDE(ZellText(ws, z, 8)))
    satz = ZahlDE(ZellText(ws, z, 11))
    betrag = ZahlDE(ZellText(ws, z, 12))
    einheit = Einstellung("Einheit Pfand")
    If satz = 0 Or (lief = 0 And zur = 0) Then Exit Sub

    If RundenKfm(CCur(lief - zur) * satz) <> betrag Then
        Protokoll "Warnung", "Leergut " & bez & ": (geliefert - zurück) x Pfandsatz ergibt nicht den Betrag " & Format$(betrag, "#,##0.00")
    End If
    If UCase$(EinstellungOderLeer("Pfand aufteilen")) = "NEIN" Then
        If lief <> zur Then PositionAnhaengen "Pfand", artNr, bez, lief - zur, einheit, satz, betrag, ""
    Else
        If lief <> 0 Then PositionAnhaengen "Pfand", artNr, bez & " Lieferung", lief, einheit, satz, RundenKfm(CCur(lief) * satz), ""
        If zur <> 0 Then PositionAnhaengen "Pfand", artNr, bez & " Rücknahme", -zur, einheit, satz, RundenKfm(CCur(-zur) * satz), ""
    End If
End Sub

' CO2-Mietabrechnung: "22008523 | 31.07.2026 | 30.11.2026 | ... | 1 | 0,66 | 0,66"
' (B Nr, D geliefert am, G zurück, J Tage, K Satz je Tag, L Betrag). Steht nach
' NETTOWERT, zählt also nicht zum Warenwert laut Rechnung: dort für den Abgleich addieren.
Private Sub CO2Lesen(ByVal ws As Worksheet, ByVal z As Long)
    Dim nr As String, von As String, bis As String, tage As Double, satz As Currency, betrag As Currency, bez As String
    nr = ZellText(ws, z, 2)
    If IsDate(ws.Cells(z, 4).Value) Then von = Format$(ws.Cells(z, 4).Value, "dd.mm.yyyy") Else von = ZellText(ws, z, 4)
    bis = ZellText(ws, z, 7)
    tage = CDbl(ZahlDE(ZellText(ws, z, 10)))
    satz = ZahlDE(ZellText(ws, z, 11))
    betrag = ZahlDE(ZellText(ws, z, 12))
    bez = "CO2-Miete Flasche " & nr & ", " & von & IIf(Len(bis) > 0, "-" & bis, "")
    If tage = 0 Then tage = 1
    If RundenKfm(CCur(tage) * satz) <> betrag Then
        Protokoll "Warnung", bez & ": " & tage & " Tage x " & Format$(satz, "#,##0.00") & " ergibt nicht den Betrag " & Format$(betrag, "#,##0.00") & "."
        PositionAnhaengen "Ware", "", bez, 1, "LS", betrag, betrag, tage & " Tage"
    Else
        PositionAnhaengen "Ware", "", bez, tage, "DAY", satz, betrag, ""
    End If
    If Len(CStr(Feld("f_PDF_Warenwert").Value)) > 0 Then Feld("f_PDF_Warenwert").Value = CCur(Feld("f_PDF_Warenwert").Value) + betrag
    Protokoll "Info", bez & " als Position übernommen: " & tage & " Tage x " & Format$(satz, "#,##0.00") & " = " & Format$(betrag, "#,##0.00")
End Sub

' Rabatt auf die Position darüber ("./. 2,00% Rabatt", -3,70). Ist im WARENWERT
' schon abgezogen; in der E-Rechnung als Nachlass auf Belegebene (BG-20).
Private Sub RabattLesen(ByVal text As String, ByVal wert As Currency, ByVal artikel As String)
    Dim bez As String
    bez = text & IIf(Len(artikel) > 0, " auf " & artikel, "")
    If wert < 0 Then
        PositionAnhaengen "Nachlass", "", bez, 1, "", -wert, wert, ""
        Protokoll "Info", bez & " als Nachlass auf Belegebene übernommen: " & Format$(wert, "#,##0.00")
    ElseIf wert > 0 Then
        PositionAnhaengen "Ware", "", bez, 1, "LS", wert, wert, ""
        Protokoll "Info", bez & " als Position übernommen (erhöht den Betrag): " & Format$(wert, "#,##0.00")
    End If
End Sub

' Nachlass unter WARENWERT, z. B. "Skontoabzug 14 Tage", Zusatz "Vergütungssortiment",
' Basis 470,00, "EU", 2,00 %, -9,40. Negativ = Nachlass auf Belegebene (BG-20),
' positiv = Position (die E-Rechnung kennt Abschläge nur mit positivem Betrag).
Private Sub NachlassLesen(ByVal ws As Worksheet, ByVal z As Long)
    Dim bez As String, zusatz As String, basis As Currency, prozent As Currency, wert As Currency
    bez = Application.WorksheetFunction.Trim(ZellText(ws, z, 4))
    zusatz = Application.WorksheetFunction.Trim(ZellText(ws, z, 6))
    basis = ZahlDE(ZellText(ws, z, 9))
    prozent = ZahlDE(ZellText(ws, z, 11))
    wert = ZahlDE(ZellText(ws, z, 12))
    ' "Transportkosten / Kasten | 80 | Ka | 0,60 | 48,00": Menge x Satz je Kasten statt Prozent (Fiedler, ab XL2E 1.43.0)
    If UCase$(ZellText(ws, z, 10)) = "KA" And basis <> 0 And prozent <> 0 Then
        If RundenKfm(Abs(basis) * prozent) = Abs(wert) Then
            If wert > 0 Then
                PositionAnhaengen "Ware", "", bez, Abs(basis), Einstellung("Einheit Ware"), prozent, wert, ""
                Protokoll "Info", bez & " als Position übernommen: " & Format$(Abs(basis), "#,##0") & " Ka x " & Format$(prozent, "#,##0.00") & " = " & Format$(wert, "#,##0.00") & _
                                  IIf(Len(zusatz) > 0, " (Zusatz '" & zusatz & "' nicht in der E-Rechnung)", "")
            Else
                bez = bez & " " & Format$(Abs(basis), "#,##0") & " Ka x " & Format$(prozent, "#,##0.00") & " EUR"
                PositionAnhaengen "Nachlass", "", bez, 1, "", -wert, wert, ""
                Protokoll "Info", bez & " als Nachlass auf Belegebene übernommen: " & Format$(wert, "#,##0.00")
            End If
            Exit Sub
        End If
    End If
    If basis <> 0 And prozent <> 0 Then
        bez = bez & " " & Format$(prozent, "0.00") & " % auf " & Format$(basis, "#,##0.00") & " EUR"
        If RundenKfm(Abs(basis) * prozent / 100) <> Abs(wert) Then
            Protokoll "Warnung", bez & ": berechnet " & Format$(RundenKfm(Abs(basis) * prozent / 100), "#,##0.00") & _
                                 ", laut Rechnung " & Format$(wert, "#,##0.00") & "."
        End If
        If Len(CStr(Feld("f_PDF_Warenwert").Value)) > 0 Then
            If basis <> CCur(Feld("f_PDF_Warenwert").Value) Then
                ' mit Zusatz (z. B. "Vergütungssortiment") gilt der Nachlass nur für einen Teil der Ware
                Protokoll IIf(Len(zusatz) > 0, "Info", "Warnung"), bez & ": Basis weicht vom Warenwert " & _
                          Format$(Feld("f_PDF_Warenwert").Value, "#,##0.00") & " ab" & IIf(Len(zusatz) > 0, " (gilt nur für " & zusatz & ").", ".")
            End If
        End If
    End If
    ' Zusatz (z. B. "Vergütungssortiment") nicht in die Bezeichnung: Fiedler 14.12.2026 zu RE 2389
    ' ("nur Selbstabholer"); bleibt im Protokoll (ab XL2E 1.43.0)
    If Len(zusatz) > 0 Then Protokoll "Info", bez & ": Zusatz '" & zusatz & "' steht auf der Rechnung, nicht in der E-Rechnung."
    If wert < 0 Then
        PositionAnhaengen "Nachlass", "", bez, 1, "", -wert, wert, ""
        Protokoll "Info", bez & " als Nachlass auf Belegebene übernommen: " & Format$(wert, "#,##0.00")
    ElseIf wert > 0 Then
        PositionAnhaengen "Ware", "", bez, 1, "LS", wert, wert, ""
        Protokoll "Info", bez & " als Position übernommen (erhöht den Betrag): " & Format$(wert, "#,##0.00")
    End If
End Sub

' Zahlungsfrist aus einer Textzeile (Spalte D): setzt ZielTageRechnung und
' ZahlungstextRechnung (modEinlesen), die Zahlungskondition folgt daraus wie in PDF2E.
Private Function ZahlungszielZeile(ByVal d As String) As Boolean
    Dim m As Object, l As String
    l = Application.WorksheetFunction.Trim(d)
    If Len(l) = 0 Or ZielTageRechnung >= 0 Then Exit Function
    Set m = Treffer(NeuesRegex("^[Zz]ahlbar\s+innerhalb\s+(?:von\s+)?(\d{1,3})\s+Tag"), l)
    If m Is Nothing Then Set m = Treffer(NeuesRegex("nach\s+(\d{1,3})\s+Tag(?:en)?\b.*f(?:ae|" & ChrW(228) & ")llig"), l)
    If Not m Is Nothing Then
        ZielTageRechnung = CLng(m.SubMatches(0))
    ElseIf NeuesRegex("^[Zz]ahlbar\s+sofort\b").Test(l) Then
        ZielTageRechnung = 0
    ElseIf NeuesRegex("SEPA.*[Ll]astschrift|[Ll]astschrift.*(erhoben|eingezogen|abgebucht)").Test(l) Then
        ZielTageRechnung = 0
        ' "SEPA-Basislastschrift nach 10 Tagen" (Fiedler): Einzug n Tage nach Rechnungsdatum (ab XL2E 1.42.0)
        Set m = Treffer(NeuesRegex("nach\s+(\d{1,3})\s+Tag"), l)
        If Not m Is Nothing Then ZielTageRechnung = CLng(m.SubMatches(0))                    ' "Betrag wird durch SEPA-Basislastschrift erhoben": Kondition mit Lastschrift (Zahlungsart 59)
    Else
        Exit Function
    End If
    ZahlungstextRechnung = l
    Protokoll "Info", "Zahlungsfrist laut Rechnung: " & ZielTageRechnung & " Tage ('" & l & "')."
    ZahlungszielZeile = True
End Function

' Lieferort (Filiale) als Textzeile unter der Rechnung, ohne Kennwort. Formen:
'   "GW 77 Eibenstock, Schneeberger Str. 13c"            Name, Straße
'   "Markgrafen 09116 Chemnitz, Zwickauer Straße 156"    Name PLZ Ort, Straße
'   "bilgro Schwarzenberg Sachsenfelder Str. 10"         Name Straße (ohne Komma)
'   "GLN 4013118000035 Wilkauer Str.19 08064 Zwickau"     GLN Straße PLZ Ort
'   "Simmelmarkt Grüna, Chemn. Str. 93  ILN  431 431 850 180 4"
' GLN/ILN (13 Ziffern, auch mit Leerzeichen) wird zur Warenempfänger-GLN (BT-71).
' Ohne PLZ gilt als Ort das letzte Wort des Namens (Annahme, im Protokoll vermerkt).
' Nur wenn noch kein Lieferort gelesen ist.
Private Function LieferortZeile(ByVal d As String) As Boolean
    Dim m As Object, re As Object, l As String, ort As String, teile() As String
    Dim gln As String, name As String, strasse As String, plz As String, bu As String
    If Len(Trim$(CStr(Feld("f_LName").Value))) > 0 Or Len(Trim$(CStr(Feld("f_LZeile2").Value))) > 0 Then Exit Function
    bu = "A-Za-z" & ChrW(223) & ChrW(228) & ChrW(246) & ChrW(252) & ChrW(196) & ChrW(214) & ChrW(220)
    l = Application.WorksheetFunction.Trim(d)
    Set m = Treffer(NeuesRegex("^(?:Lieferung\s+nach|Lieferort|Lieferanschrift)\s*:?\s*"), l)
    If Not m Is Nothing Then l = Trim$(Mid$(l, m.Length + 1))

    ' GLN/ILN herauslösen (ab XL2E 1.43.0, Fiedler)
    Set m = Treffer(NeuesRegex("\b(?:GLN|ILN)\s*:?\s*((?:\d ?){12}\d)\b"), l)
    If Not m Is Nothing Then
        gln = Replace(m.SubMatches(0), " ", "")
        l = Application.WorksheetFunction.Trim(Replace(l, m.Value, " "))
        l = Trim$(l)
        If Right$(l, 1) = "," Then l = Trim$(Left$(l, Len(l) - 1))
    End If

    Set m = Treffer(NeuesRegex("^(.+?)\s+(\d{5})\s+([^,]+),\s*([^,]*\d[^,]*)$"), l)
    If Not m Is Nothing Then                                     ' Name PLZ Ort, Straße
        name = m.SubMatches(0): plz = m.SubMatches(1): ort = m.SubMatches(2): strasse = m.SubMatches(3)
    Else
        Set m = Treffer(NeuesRegex("^([^,]*[" & bu & "][^,]*\d+\s*[a-zA-Z]?)\s+(\d{5})\s+(.+)$"), l)
        If Not m Is Nothing Then                                 ' Straße PLZ Ort (Name fehlt)
            strasse = m.SubMatches(0): plz = m.SubMatches(1): ort = m.SubMatches(2)
        Else
            Set m = Treffer(NeuesRegex("^([^,]+),\s*([^,]*[" & bu & "][^,]*\d[^,]*)$"), l)
            If m Is Nothing Then
                Set re = NeuesRegex("^(.+?)\s+(\S+\s+(?:Str\.|Stra" & ChrW(223) & "e|Strasse)\s*\d+\s*[a-z]?|\S+(?:str\.|stra" & ChrW(223) & "e|strasse|platz|weg|gasse|ring|allee)\s*\d+\s*[a-z]?)$")
                re.IgnoreCase = True
                Set m = Treffer(re, l)
            End If
            If Not m Is Nothing Then                             ' Name, Straße / Name Straße
                name = m.SubMatches(0): strasse = m.SubMatches(1)
            End If
        End If
    End If
    If m Is Nothing And Len(gln) = 0 Then Exit Function

    If Len(gln) > 0 Then
        Feld("f_LGLN").Value = "'" & gln
        Protokoll "Info", "GLN des Lieferorts von der Rechnung: " & gln
    End If
    If m Is Nothing Then
        Protokoll "Info", "Lieferort von der Rechnung: nur GLN ('" & Application.WorksheetFunction.Trim(d) & "')."
        LieferortZeile = True
        Exit Function
    End If
    Feld("f_LName").Value = Trim$(name)                         ' leer: Name des Kunden (nach dem Einlesen der Anschrift)
    Feld("f_LZeile2").Value = Trim$(strasse)
    If Len(Trim$(CStr(Feld("f_LLand").Value))) = 0 Then Feld("f_LLand").Value = "DE"
    If Len(plz) > 0 Then
        Feld("f_LPLZ").Value = "'" & plz
        Feld("f_LOrt").Value = Trim$(ort)
        Protokoll "Info", "Lieferort von der Rechnung: " & Application.WorksheetFunction.Trim(d)
    Else
        teile = Split(Trim$(name), " ")
        ort = teile(UBound(teile))
        If UBound(teile) > 0 And Not ort Like "*#*" Then
            Feld("f_LOrt").Value = ort
            Protokoll "Info", "Lieferort von der Rechnung: " & l & " (Ort '" & ort & "' aus dem Namen abgeleitet, PLZ steht nicht auf der Rechnung; bei Bedarf im Blatt Rechnung korrigieren)."
        Else
            Protokoll "Info", "Lieferort von der Rechnung: " & l & " (ohne Ort und PLZ)."
        End If
    End If
    LieferortZeile = True
End Function

Private Function ZellText(ByVal ws As Worksheet, ByVal z As Long, ByVal sp As Long) As String
    ZellText = Trim$(CStr(ws.Cells(z, sp).Value))
End Function

' Zelle enthält eine Ziffer (Trennlinien aus Strichzeichen in Spalte L sind kein Betrag)
Private Function HatZahl(ByVal s As String) As Boolean
    HatZahl = s Like "*#*"
End Function
