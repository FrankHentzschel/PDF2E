Attribute VB_Name = "modParserBSI"
'==============================================================================
' Einlese-Vorlage für Rechnungen, die mit der BSI-Software gedruckt werden.
' Erwartet den Text aus PdfZuText (pdftotext -layout).
'
' variante: Kennung aus Einstellungen "Layout-Variante". Weichen die
' BSI-Rechnungen eines Kunden im Detail ab, wird die Abweichung hier per
' Select Case variante behandelt, statt ein eigenes Modul anzulegen.
' "STANDARD" = Layout wie in den Mustern RE 2603976, 2603894, 2603816, 2603587.
' Minus-Rechnung mit Rückware und Bruttobeträgen ("ENTHALTENE MWSt.") wie RE 2603475:
' Mengen der Rückware negativ, Preise und Pfand werden in netto umgerechnet.
' Tabellen-Layout (Spalte Pos., MwSt je Zeile, RE 2604269): ParseBSITabelle unten,
' Text mit pdftotext -raw; Auswahl in modProdukt.QuelleEinlesen (IstBSITabelle).
' Abweichungen im Layout RE 2625576 (ab 1.17.0, ohne eigene Variante erkannt):
' Trennlinien aus "_" und "=", Kopfzeile "1034927 Liefertag: 3.12.2026 Nr: 27630 4000"
' statt "Lieferschein: ... vom ...", Spalten Flaschen/Liter und in der Zeile
' WARENWERT zuerst die Litersumme (1,350), dann der Betrag (58,81).
' Barverkauf ohne Anschrift ("-Barverkauf-"): Hinweis statt "Anschrift nicht erkannt".
' Layout mit Spalten Flaschen/Liter (ab 1.18.0, RE 2625469, 2625393, 2625340, 2625058):
' pdftotext -layout (Xpdf, Windows) verschiebt dort die Positionsspalten. Kopf,
' Anschrift und "Lieferung an:" kommen deshalb aus dem -layout-Text, Positionen,
' Leergut und Summen aus dem -raw-Text (Parameter rumpf, siehe IstBSIFlaschenLiter).
' Dazu: Leergut-Konto mit kurzen Artikelnummern, Vergütung Flaschenbier (hl) und
' Skonto als Nachlass ohne NETTOWERT-Zeile, CO2-Mietabrechnung als Position,
' Folgezeilen ("5 Flaschen mit Glas") an die Bezeichnung angehängt, ILN im Kopf = Käufer-GLN.
'==============================================================================
Option Explicit

' EU-Mitgliedstaaten außer DE (ISO 3166, Griechenland = GR) für die steuerfreie
' innergemeinschaftliche Lieferung (USt-Kategorie K)
Private Const EU_LAENDER As String = "|AT|BE|BG|CY|CZ|DK|EE|ES|FI|FR|GR|HR|HU|IE|IT|LT|LU|LV|MT|NL|PL|PT|RO|SE|SI|SK|"

' WARENWERT, wie er auf der Rechnung steht (vor Vergütungen darunter); Skonto
' darf sich auf ihn beziehen ("Rückvergütung ... 49,20-", "Skonto 447,70 EU", Spool)
Private mWarenwertZeile As Currency

' Leergut-Konto ohne Spalten ALTER/NEUER SALDO (Barverkauf, RE 2600013 Saalfeld):
' vor MENGE DIFF. stehen nur LIEFERUNG und ZURÜCK (ab 1.61.11)
Private mLgOhneSaldo As Boolean

Private Enum Abschnitt
    abPositionen = 1
    abLeergut = 2
    abSummen = 3
End Enum

' Zahlungsfrist aus dem Rechnungstext (ab 1.26.0, RE 2621941):
' "Rechnung wird nach 27 Tagen auch ohne Mahnung fällig" -> 27,
' "Zahlbar sofort rein netto!" -> 0. Ergebnis in ZielTageRechnung und
' ZahlungstextRechnung (modEinlesen), die Zeile selbst wird der Zahlungstext (BT-20).
Public Sub ZahlungszielLesen(ByVal text As String)
    Dim reNach As Object, reSofort As Object, reZiel As Object, z As Variant, l As String, m As Object, zielUnklar As String
    Set reNach = NeuesRegex("nach\s+(\d{1,3})\s+Tag(?:en)?\b.*f(?:ae|" & ChrW(228) & ")llig")
    Set reSofort = NeuesRegex("^[Zz]ahlbar\s+sofort\b")
    ' Spool (TXT2E 1.5.0): "Zahlungsziel: 18 Tage, 2 % Skonto" -> 18; Skonto bleibt Text (BT-20)
    ' auch mit Wörtern vor der Zahl "Zahlungsziel: Monatsrechnung 30 Tage, 3 % Skonto" und
    ' ohne Leerzeichen "Zahlungsziel: 30Tage" (PDF2E 1.63.10 / TXT2E 1.35.10); Tage zählen ab Rechnungsdatum
    Set reZiel = NeuesRegex("^Zahlungsziel:?\s*(?:[^\d\r\n]*?\s)?(\d{1,3})\s*Tag(?:e|en)?\b")
    For Each z In Split(text, vbLf)
        l = Trim$(Replace(CStr(z), vbCr, ""))
        Do While InStr(l, "  ") > 0
            l = Replace(l, "  ", " ")
        Loop
        Set m = Treffer(reNach, l)
        If m Is Nothing Then Set m = Treffer(reZiel, l)
        If Not m Is Nothing Then
            ZielTageRechnung = CLng(m.SubMatches(0))
            ZahlungstextRechnung = l
            Exit For
        End If
        If reSofort.Test(l) Then
            ZielTageRechnung = 0
            ZahlungstextRechnung = l
            Exit For
        End If
        If Len(zielUnklar) = 0 And Left$(l, 12) = "Zahlungsziel" Then zielUnklar = l
    Next z
    If ZielTageRechnung >= 0 Then
        Protokoll "Info", "Zahlungsfrist laut Rechnung: " & ZielTageRechnung & " Tage ('" & ZahlungstextRechnung & "')."
    ElseIf Len(zielUnklar) > 0 Then
        ' Zahlungsziel steht auf der Rechnung, die Tage sind aber nicht lesbar: nicht still
        ' die Kondition aus dem Blatt nehmen (PDF2E 1.63.10 / TXT2E 1.35.10, RE 2607448)
        Protokoll "Warnung", "Zahlungsziel auf der Rechnung nicht erkannt ('" & zielUnklar & "'). Verwendet wird die Zahlungskondition " & _
                             "aus dem Blatt 'Empfaenger' bzw. die Standard-Kondition. Bitte Fälligkeit und Zahlungsbedingung prüfen."
    End If
    EntgeltHinweisLesen text
End Sub

' Layout mit Spalten Flaschen und Liter (z. B. RE 2625469): Positionen mit -raw lesen.
' Auch in Großbuchstaben "FASS/KA   FLASCHEN   LITER" (Spool-Datei, TXT2E 1.0.0)
Public Function IstBSIFlaschenLiter(ByVal text As String) As Boolean
    Dim z As Variant
    For Each z In Split(text, vbLf)
        If InStr(z, "ARTNR") > 0 And InStr(z, "BEZEICHNUNG") > 0 Then
            IstBSIFlaschenLiter = (InStr(1, z, "Flaschen", vbTextCompare) > 0 And InStr(1, z, "Liter", vbTextCompare) > 0)
            Exit Function
        End If
    Next z
End Function

' text: pdftotext -layout. rumpf (optional): pdftotext -raw derselben PDF; ist er
' angegeben, werden Positionen, Leergut und Summen daraus gelesen (Layout Flaschen/Liter).
' kopfAusLayout (TXT2E, Spool-Datei): Anschrift und Lieferort aus dem Layout-Text
' lesen, nicht aus rumpf (der Spool-Text hat feste Spalten, rumpf ist dort nur der
' Text mit zusammengefassten Leerzeichen).
Public Sub ParseBSI(ByVal text As String, ByVal variante As String, Optional ByVal rumpf As String = "", _
                    Optional ByVal kopfAusLayout As Boolean = False)
    Dim seiten() As String, zeilen() As String
    Dim i As Long, j As Long, p As Long, start As Long
    Dim l As String, s As String, modus As Abschnitt
    Dim m As Object
    Dim anzahlLS As Long, lsListe As String, lgOffen As String, z As String
    Dim lsNr As String, lsDatum As String
    Dim flLayout As Boolean, letzte As String, vorher As String
    Dim reStk As Object, reOhneBetrag As Object, reGratis As Object, reRueckgabe As Object, letzteBez As String
    Dim reOhnePreis As Object, reGratisVermerk As Object, reBestell As Object, reTitelGS As Object
    Dim reVerg As Object, reCO2 As Object, reLG0 As Object, reKopfILN As Object
    Dim einheit As String, liter As Currency, reSkonto As Object, zv As Variant
    Dim reArtNr As Object, reLGRest As Object
    Dim steuerSaetze As New Collection, mwstSumme As Currency, lgKonto As Boolean

    ' Muster (VBScript-RegExp)
    Dim reKopf As Object, reLS As Object, reLT As Object, rePos As Object, reAkt As Object, reLG As Object
    Dim reAktProz As Object
    Dim reWW As Object, reZS As Object, reSt As Object, reRB As Object
    Dim reMarkt As Object, reILN As Object, reMail As Object, rePLZ As Object, reREGLN As Object
    Dim reNachlass As Object, reNW As Object, reSepaBetrag As Object, reSepaMandat As Object, reSepaHinweis As Object
    Dim reWWLeer As Object, reIG As Object, reUStId As Object, igLieferung As Boolean, reFiliale As Object
    Dim reMinusRB As Object, reEnthalten As Object, reRueckware As Object, reTelefon As Object
    Dim bruttoBetraege As Boolean, lgRueckgabe As Boolean, menge As Double, betrag As Currency
    Set reKopf = NeuesRegex("(\d+)\s+(\d{5,})\s+(\d{1,2}\.\d{1,2}\.\d{4})\s*$")
    Set reLS = NeuesRegex("^\s*\d+\s+Lieferschein:\s+(\d+)\s+vom\s+(\d{1,2}\.\d{1,2}\.\d{4})")
    ' "1034927 Liefertag: 3.12.2026 Nr:    27630    4000" (RE 2625576): Gruppen 0 Datum, 1 Lieferschein-Nr.
    ' auch "Lf-Nr:" (RE 2625469), auch ohne Nummer davor "Liefertag: 26.11.2026 Nr: 6490" (Spool)
    Set reLT = NeuesRegex("^\s*(?:\d+\s+)?Liefertag:\s+(\d{1,2}\.\d{1,2}\.\d{4})\s+(?:Lf-)?Nr:\s+(\d+)")
    ' Position: ArtNr, Bezeichnung, Ka/Fa, Hl./Fl. (fehlt z. B. bei Paletten), Preis, Betrag,
    ' am Ende optional ein "*" (z. B. "136 EURO-Palette  29  12,000  348,00 *")
    ' Menge auch negativ, z. B. "59 Rabatt   1-   15,000   15,00-*" (RE 2604315)
    Set rePos = NeuesRegex("^\s*(\d+)\s+(.+?)\s+(\d+-?)\s+(?:([\d.,]+)\s+)?([\d.,]+)\s+([\d.,]+-?)(?:\s*\*)?\s*$")
    Set reAkt = NeuesRegex("^\s*Aktion\s+(.+?)\s+(\d+)\s+Ka/F\s+([\d.,]+)\s+([\d.,]+)-\s*$")
    ' Prozent-Nachlass über WARENWERT (im Warenwert schon abgezogen), z. B.
    ' "Aktion   Eigenbier Flasche   368,00 EU   7,00   25,76-" (RE 2604587)
    ' Gruppen wie reNachlass: 0 Art, 1 Text, 2 Basis, 3 Prozent, 4 Betrag
    Set reAktProz = NeuesRegex("^\s*([^\d\s]\S*)\s+(?:(.*?)\s+)?([\d.]*\d,\d{2})\s+EUR?\s+(\d+,\d{2})\s+([\d.]*\d,\d{2})-\s*$")
    Set reLG = NeuesRegex("^\s*(\d{5})\s+(\S+(?: \S+)*)\s{2,}(?:(.*\S)\s+)?(-?\d+-?)\s+(\d+,\d{2})\s+([\d.]*\d,\d{2}-?)\s*$")
    ' Betrag = letzte Zahl mit 2 Nachkommastellen; davor kann die Litersumme stehen
    ' ("WARENWERT:   1,350   58,81", RE 2625576)
    Set reWW = NeuesRegex("WARENWERT:\s+(?:\S+\s+)*([\d.]*\d,\d{2}-?)\s*$")
    Set reZS = NeuesRegex("Zwischensumme\s+\(incl\.\s+([\d.,]+-?)\s+Pfand\)\s+([\d.,]+-?)")
    Set reSt = NeuesRegex("([\d,]+)\s*%\s*MwSt\s+\(auf\s+([\d.,]+-?)\s*\)\s+([\d.,]+-?)")
    Set reRB = NeuesRegex("RECHNUNGSBETRAG\s+EUR\s+([\d.,]+-?)")
    ' Minus-Rechnung mit Bruttobeträgen, z. B.
    ' "MINUS-RECHNUNGSBETRAG    incl.   440,50- Pfand) EUR    772,50-"
    ' "ENTHALTENE MWSt. 19,00 % (aus   772,50-)    123,34-"
    ' auch ohne MINUS mit Klammer: "RECHNUNGSBETRAG (incl.   43,40 Pfand) EUR   244,40" (RE 2603531)
    Set reMinusRB = NeuesRegex("RECHNUNGSBETRAG\s+\(?incl\.\s+([\d.,]+-?)\s+Pfand\)\s+EUR\s+([\d.,]+-?)")
    Set reEnthalten = NeuesRegex("ENTHALTENE\s+MWSt\.?\s+([\d,]+)\s*%\s*\(aus\s+([\d.,]+-?)\s*\)\s+([\d.,]+-?)")
    ' auch mit Grund davor: "010 ** Rückware **" (RE 2623455)
    ' "** Rückware **" und "006 ** leihweise / vermietet **" (Leihgerät, RE 2619917)
    Set reRueckware = NeuesRegex("^(?:\d+\s+)?\*+\s*(?:R" & ChrW(252) & "ckware|leihweise[^*]*?)\s*\*+$")
    ' Nachlass auf den Warenwert, z. B.
    ' "Skonto     Gesamtes Vergütung     299,75 EU     3,00     8,99-",
    ' auf Minus-Rechnungen mit Vorzeichen "Skonto  Gesamtes Vergütung  8,60-EU  2,00  0,17" (RE 2604747)
    ' Gruppen: 0 Art, 1 Text, 2 Basis, 3 Prozent, 4 Betrag (beide mit Vorzeichen)
    Set reNachlass = NeuesRegex("^\s*(\S+)\s+(?:(.*?)\s+)?([\d.]*\d,\d{2}-?)\s*EUR?\s+(\d+,\d{2})\s+([\d.]*\d,\d{2}-?)\s*$")
    Set reNW = NeuesRegex("NETTOWERT:\s+([\d.,]+-?)")
    ' ohne Betrag, höchstens mit Litersumme ("WARENWERT:   30,000", Gratisrechnung RE 2604427):
    ' Warenwert 0, z. B. reine Leergutrückgabe oder Gratisware
    Set reWWLeer = NeuesRegex("WARENWERT:\s*(?:[\d.]*\d,\d{3}-?\s*)?$")
    ' Steuerfreie innergemeinschaftliche Lieferung mit USt-IdNr. des Empfängers
    ' auch "** Steuerfreie Lieferung nach Italien ab Brauereihof **" (RE 2604314)
    Set reIG = NeuesRegex("[Ss]teuerfreie\s+(?:innergemeinschaftliche\s+)?Lieferung")
    ' "USt-ID: IT…", auch "UST - ID: IT…" (RE 2604314)
    Set reUStId = NeuesRegex("^\s*U[Ss][Tt]\s*-?\s*ID(?:\s*-?\s*Nr\.?)?\s*:?\s+([A-Za-z]{2}[\w .-]*\w)\s*$")
    ' SEPA-Lastschrift (Text unter dem Rechnungsbetrag)
    Set reSepaBetrag = NeuesRegex("Forderung von\s+([\d.,]+)\s+ziehen wir mit einer SEPA-Lastschrift")
    Set reSepaMandat = NeuesRegex("^\s*(\S+)\s+und mit der Gl(?:ae|" & ChrW(228) & ")ubiger-ID\s+(\S+)\s+am\s+(\d{1,2}\.\d{1,2}\.\d{4})\s+ein")
    Set reSepaHinweis = NeuesRegex("^\s*F(?:ae|" & ChrW(228) & ")llt der Termin auf ein Wochenende")
    Set reMarkt = NeuesRegex("Marktnummer:\s*(\d+)")
    Set reILN = NeuesRegex("(?:ILN|GLN):\s*(\d{13})")
    ' Abweichende Lieferanschrift unter dem Nettowert, z. B.
    ' "+ Lieferfiliale: 95233 Helmbrechts, Frankenstr. 13 *"   Gruppen: 0 PLZ, 1 Ort, 2 Straße
    Set reFiliale = NeuesRegex("Lieferfiliale:\s*(\d{5})\s+([^,]+?)\s*,\s*(.+?)(?:\s*\*)?\s*$")
    Set reREGLN = NeuesRegex("^RE-GLN:\s*([\d ]+)$")
    Set reMail = NeuesRegex("([\w.+-]+@[\w-]+(?:\.[\w-]+)+)")
    ' "96450 Coburg" oder mit Länderkennzeichen "I- 39012 Meran", "A-6020 Innsbruck"
    ' Gruppen: 0 Kennzeichen, 1 PLZ mit Kennzeichen, 2 PLZ ohne, 3 Ort
    Set rePLZ = NeuesRegex("^(?:([A-Z]{1,3})\s*-\s*(\d{4,5})|(\d{5}))\s+(.+)$")
    Set reArtNr = NeuesRegex("^\d{5}\s")
    ' Telefonnummer im Anschriftenblock, z. B. "0170-4383514" (Barverkauf ab Rampe, RE 2603531)
    Set reTelefon = NeuesRegex("^(?:Tel\.?:?\s*)?\+?\d[\d \-/()]{5,}\d$")
    Set reLGRest = NeuesRegex("\d+,\d{2}\s+[\d.]*\d,\d{2}-?\s*$")
    ' "ILN: 4313865000006" links im Kopf = GLN des Rechnungsempfängers (RE 2625340)
    ' Spool-Datei (TXT2E): "ILN-Nr.: 4300175000000" bzw. leer "ILN-Nr.:"
    Set reKopfILN = NeuesRegex("^ILN(?:-Nr\.)?:\s*(\d{13})?$")

    flLayout = (Len(rumpf) > 0)
    If flLayout Then
        ' Position: ArtNr, Bezeichnung, Ka/Fa, [Flaschen] Liter (3 Nachkommastellen), Preis, Betrag
        ' am Ende optional "*" (Preis mit Nachlass, Folgezeile "15 % Preisnachlass", Spool RE 2607448)
        ' "108 Saalfelder Premium 20/0,5 BV 15 300 150,000 10,35 155,25", Rücknahme mit "-"
        Set rePos = NeuesRegex("^\s*(\d+)\s+(.+?)\s+(\d[\d.]*-?)\s+((?:\d[\d.]*-?\s+)?[\d.]*\d,\d{3}-?)\s+([\d.]*\d,\d{2,3})\s+([\d.]*\d,\d{2}-?)(?:\s*\*)?\s*$")
        ' Leergut-Konto mit kurzer Artikelnummer und einfachen Leerzeichen (-raw):
        ' "10 Ka. 20x0,5l 707 5 14 698 9- 1,50 13,50-"  Gruppen wie reLG
        Set reLG = NeuesRegex("^\s*(\d{1,5})\s+(.+?)\s+((?:-?\d[\d.]*-?\s+)*)(-?\d+-?)\s+(\d+,\d{2})\s+([\d.]*\d,\d{2}-?)\s*$")
        ' ohne Pfandbetrag (Differenz 0): Gruppen 0 ArtNr, 1 Bez., 2 Mengen, 3 Satz
        ' Veranstaltung (RE 2619917): Stückartikel ohne Liter "8821 Doppelspüle 2 27,00 54,00",
        ' Artikel ohne Betrag (Leihgerät, Ausgabe) "8860 Schanktisch 3", "001 ** gratis ** 48,45-",
        ' "Rückgabe-Datum: 14.08.26" und "Nr: 416215" (Flaschen- bzw. Lieferscheinnummer)
        Set reStk = NeuesRegex("^\s*(\d+)\s+(.+?)\s+(\d[\d.]*-?)\s+([\d.]*\d,\d{2})\s+([\d.]*\d,\d{2}-?)(?:\s*\*)?\s*$")
        Set reOhneBetrag = NeuesRegex("^\s*(\d{2,5})\s+(.+?)\s+(\d[\d.]*-?)\s*$")
        Set reGratis = NeuesRegex("^(?:\d+\s+)?\*+\s*gratis\s*\*+\s+([\d.]*\d,\d{2}-?)\s*$")
        ' Gratisware ohne Preis und Betrag (Spool, TXT2E 1.5.0): "8003 Gessner Premium 30 l 1 30,000",
        ' "8000 Gessner Premium 20/0,5 1 20 10,000" -> Position mit Preis 0,00
        ' Gruppen: 0 ArtNr, 1 Bez., 2 Ka/Fa, 3 Flaschen (optional), 4 Liter
        Set reOhnePreis = NeuesRegex("^\s*(\d{2,6})\s+(.+?)\s+(\d[\d.]*-?)((?:\s+\d[\d.]*-?)*)\s+([\d.]*\d,\d{3}-?)\s*$")
        ' Vermerk "** gratis **" bzw. "001 ** gratis **" ohne Betrag unter der Position
        Set reGratisVermerk = NeuesRegex("^(?:\d+\s+)?\*+\s*gratis\s*\*+$")
        Set reRueckgabe = NeuesRegex("^(?:R" & ChrW(252) & "ckgabe-Datum:\s*[\d.]+|Nr\.?:\s*\d+)$")
        Set reLG0 = NeuesRegex("^\s*(\d{1,5})\s+(.+?)\s+((?:-?\d[\d.]*-?\s+)*-?\d[\d.]*-?)\s+(\d+,\d{2})\s*$")
        ' "Vergütung Flaschenbier 6,83000 hl 9,90 67,62-", je Kasten "... 15 Ka 0,35 5,25-" (RE 2623955),
        ' auf Minus-Rechnungen mit Vorzeichen "Vergütung Fassbier 0,90000-hl 13,00 11,70" (RE 2623455)
        ' Gruppen: 0 Text, 1 Menge, 2 Einheit, 3 Satz, 4 Betrag (mit Vorzeichen)
        Set reVerg = NeuesRegex("^\s*(\D.*?)\s+([\d.]*\d(?:,\d+)?-?)\s*(hl|Ka)\s+([\d.]*\d,\d{2}-?)\s+([\d.]*\d,\d{2}-?)\s*$")
        ' Skonto mit Vorzeichen: "Skonto 342,78 EU 3,00 10,28-", "Skonto 1.248,29-EU 2,00 24,97"
        ' Gruppen wie reNachlass: 0 Art, 1 Text, 2 Basis, 3 Prozent, 4 Betrag (mit Vorzeichen)
        Set reSkonto = NeuesRegex("^\s*(\S+)\s+(?:(.*?)\s+)?([\d.]*\d,\d{2}-?)\s*EUR?\s+(\d+,\d{2})\s+([\d.]*\d,\d{2}-?)\s*$")
        ' CO2-Miete "9731877 17.03.2025 1.10.2026-30.11.2026 61 0,10 6,10", mit Rückgabedatum
        ' "2534991 5.06.2024 4.11.2026 22.10.2026- 4.11.2026 14 0,10 1,40" (RE 2623455):
        ' 0 Flaschen-Nr., 1 geliefert, 2 Rückgabe (optional), 3 von, 4 bis, 5 Tage, 6 Satz, 7 Betrag
        Set reCO2 = NeuesRegex("^\s*(\d+)\s+(\d{1,2}\.\d{1,2}\.\d{4})\s+(?:(\d{1,2}\.\d{1,2}\.\d{4})\s+)?(\d{1,2}\.\d{1,2}\.\d{4})\s*-\s*(\d{1,2}\.\d{1,2}\.\d{4})\s+(\d+)\s+(\d+,\d{2})\s+([\d.]*\d,\d{2}-?)\s*$")
    End If
    ' Bestellnummer des Kunden: "Be.Nr.: 7100384616", "Be.Nr: 7100384871" (Spool, Gessner)
    Set reBestell = NeuesRegex("^Be\.?\s*Nr\.?\s*:\s*(\S+)$")

    Select Case UCase$(variante)
        Case "STANDARD"
        Case Else
            Protokoll "Warnung", "Layout-Variante '" & variante & "' unbekannt, verwende STANDARD."
    End Select

    mWarenwertZeile = 0
    mLgOhneSaldo = False
    seiten = Split(text, Chr$(12))

    ' ---- Kopf, Rechnungsempfänger und Lieferort (Seite 1) ----
    zeilen = Split(seiten(0), vbLf)
    Dim links As New Collection, einzug As Long
    ' Überschrift GUTSCHRIFT im Kopf (Spool 261201 RE 2606995, Verleger Waldhoff; gesperrt
    ' "G U T - S C H R I F T"): Minus-Rechnung wird Gutschrift 381 (GutschriftSetzen, ab 1.37.1)
    Set reTitelGS = NeuesRegex("(?:^|\s)(?:GUTSCHRIFT|G U T - S C H R I F T)(?:\s|$)")
    For i = 0 To UBound(zeilen)
        l = zeilen(i)
        If Not TitelGutschrift Then TitelGutschrift = Not Treffer(reTitelGS, l) Is Nothing
        Set m = Treffer(reKopf, l)
        If Not m Is Nothing And Len(Feld("f_RechNr").Value) = 0 Then
            Feld("f_KundenNr").Value = m.SubMatches(0)
            Feld("f_RechNr").Value = m.SubMatches(1)
            Feld("f_RechDatum").Value = DatumDE(m.SubMatches(2))
        End If
        If InStr(l, "Wir lieferten an:") > 0 Then
            If kopfAusLayout Then
                LieferortBlockLesen zeilen, i, rePLZ
                ' Spool (RE 2603569): Kopfzeile "Diska   12082  2603569  24.06.2026" steht erst
                ' im Lieferort-Block, rechts neben dem Namen des Lieferorts
                If Len(Feld("f_RechNr").Value) = 0 Then
                    For j = i + 1 To UBound(zeilen)
                        If InStr(zeilen(j), "ARTNR") > 0 And InStr(zeilen(j), "BEZEICHNUNG") > 0 Then Exit For
                        Set m = Treffer(reKopf, zeilen(j))
                        If Not m Is Nothing Then
                            Feld("f_KundenNr").Value = m.SubMatches(0)
                            Feld("f_RechNr").Value = m.SubMatches(1)
                            Feld("f_RechDatum").Value = DatumDE(m.SubMatches(2))
                            Exit For
                        End If
                    Next j
                End If
            Else
                LieferortLesen zeilen, i
            End If
            Exit For
        End If
        If InStr(l, "Lieferung an:") > 0 Then
            LieferungAnLesen zeilen, i, rePLZ
            Exit For
        End If
        If InStr(l, "ARTNR") > 0 And InStr(l, "BEZEICHNUNG") > 0 Then Exit For
        ' Linke Spalte: Text mit geringem Einzug, bis zur ersten großen Lücke
        s = LTrim$(l)
        einzug = Len(l) - Len(s)
        If Len(s) > 0 And einzug < 30 Then
            If InStr(s, "     ") > 0 Then s = Left$(s, InStr(s, "     ") - 1)
            Set m = Treffer(reREGLN, Trim$(s))
            If Not m Is Nothing Then
                Feld("f_KGLN").Value = "'" & Replace(m.SubMatches(0), " ", "")
            ElseIf Not Treffer(reKopfILN, Trim$(s)) Is Nothing Then
                Set m = Treffer(reKopfILN, Trim$(s))
                If Len(m.SubMatches(0) & "") > 0 Then
                    Feld("f_KGLN").Value = "'" & m.SubMatches(0)
                    Protokoll "Info", "GLN des Rechnungsempfängers aus dem Kopf übernommen: " & m.SubMatches(0)
                End If
            ElseIf links.Count = 0 And (AnredeZeile(Trim$(s)) Or Trim$(s) = "An") Then
                ' "Herr", "Frau", "Firma" über dem Namen gehören nicht zum Namen (RE 2625393),
                ' ebenso "An" (Spool-Datei, TXT2E)
            ElseIf Trim$(s) Like "Rechnungsemp*-ILN" Then
                ' Beschriftung unter "ILN-Nr.:" (Spool-Datei, TXT2E)
            ElseIf kopfAusLayout And Trim$(s) Like "#############" Then
                ' Spool: GLN ohne Beschriftung unter der Anschrift (RE 2603549)
                If Len(Feld("f_KGLN").Value) = 0 Then
                    Feld("f_KGLN").Value = "'" & Trim$(s)
                    Protokoll "Info", "GLN des Rechnungsempfängers aus der Anschrift übernommen: " & Trim$(s)
                End If
            ElseIf Not Treffer(reTelefon, Trim$(s)) Is Nothing Then
                Protokoll "Info", "Telefonnummer im Anschriftenblock nicht als Name übernommen: " & Trim$(s)
            ElseIf LCase$(Left$(s, 4)) <> "per " Then
                links.Add Trim$(s)
            End If
        End If
    Next i
    If flLayout And Not kopfAusLayout Then
        ' Anschrift aus dem -raw-Text: Xpdf -layout schiebt Teile des Namens in die
        ' Zeile der Anrede ("Herr   GmbH", RE 2623455); -raw hat die Zeilen vollständig
        Set links = New Collection
        For Each zv In Split(Split(rumpf, Chr$(12))(0), vbLf)
            s = Trim$(zv)
            If InStr(s, "(Bei Zahlung") > 0 Or InStr(s, "ARTNR") > 0 Then Exit For
            s = Trim$(Replace(Replace(s, "R E C H N U N G", ""), "LIEFERSCHEIN/RECHNUNG", ""))
            If Len(s) > 0 Then
                If s Like "Lieferanten*Nr*#" Then
                    ' "Lieferanten Nr 415518" (Kaufland, RE 2622627) steht zwischen Name und Postfach
                    Protokoll "Info", "Lieferantennummer beim Empfänger (nicht in die E-Rechnung übernommen): " & s
                ElseIf Not (links.Count = 0 And AnredeZeile(s)) Then
                    links.Add s
                End If
            End If
        Next zv
    End If
    EmpfaengerSetzen links, rePLZ
    If flLayout Then seiten = Split(rumpf, Chr$(12))

    ' ---- Positionen, Leergut, Summen (alle Seiten) ----
    modus = abPositionen
    For p = 0 To UBound(seiten)
        zeilen = Split(seiten(p), vbLf)
        start = -1
        For i = 0 To UBound(zeilen)
            If InStr(zeilen(i), "ARTNR") > 0 And InStr(zeilen(i), "BEZEICHNUNG") > 0 Then start = i + 1: Exit For
        Next i
        If start >= 0 Then
            For i = start To UBound(zeilen)
                l = zeilen(i)
                s = Trim$(l)
                If Len(s) = 0 Then GoTo weiter
                vorher = letzte: letzte = ""        ' Art der vorigen Zeile für Folgezeilen
                ' Trennlinie: Rahmenlinie (U+2500/U+2550) oder nur "_" bzw. "=" (RE 2625576)
                If Left$(s, 1) = ChrW(&H2500) Or Left$(s, 1) = ChrW(&H2550) Or _
                   Len(Replace(Replace(Replace(s, "_", ""), "=", ""), "-", "")) = 0 Then
                    LeergutAbschliessen lgOffen, reArtNr
                    lgRueckgabe = False
                    GoTo weiter
                End If
                If Left$(s, 8) = "ÜBERTRAG" Then GoTo weiter
                If Left$(s, 13) = "LEERGUT-KONTO" Then
                    modus = abLeergut: lgKonto = True
                    mLgOhneSaldo = (InStr(s, "SALDO") = 0 And InStr(s, "ALTER") = 0 And InStr(s, "NEUER") = 0)
                    GoTo weiter
                End If
                If modus = abLeergut And (Left$(s, 5) = "SALDO" Or Left$(s, 9) = "LIEFERUNG") Then GoTo weiter

                Set m = Treffer(reLS, l)
                If Not m Is Nothing Then
                    lsNr = m.SubMatches(0): lsDatum = m.SubMatches(1)
                Else
                    Set m = Treffer(reLT, l)
                    If Not m Is Nothing Then lsNr = m.SubMatches(1): lsDatum = m.SubMatches(0)
                End If
                If Not m Is Nothing Then
                    anzahlLS = anzahlLS + 1
                    lsListe = lsListe & IIf(anzahlLS > 1, "; ", "") & lsNr & " vom " & lsDatum
                    If anzahlLS = 1 Then
                        Feld("f_LSNr").Value = lsNr
                        Feld("f_LSDatum").Value = DatumDE(lsDatum)
                    End If
                    GoTo weiter
                End If

                Set m = Treffer(reAkt, l)
                If Not m Is Nothing Then
                    PositionAnhaengen "Nachlass", "", "Aktion " & Trim$(m.SubMatches(0)), CDbl(m.SubMatches(1)), "", _
                        ZahlDE(m.SubMatches(2)), -ZahlDE(m.SubMatches(3)), ""
                    GoTo weiter
                End If
                If modus = abPositionen Then
                    Set m = Treffer(reAktProz, l)
                    If Not m Is Nothing Then NachlassAnhaengen m, False: GoTo weiter
                End If

                Set m = Treffer(reWW, l)
                If Not m Is Nothing Then Feld("f_PDF_Warenwert").Value = ZahlDE(m.SubMatches(0)): mWarenwertZeile = ZahlDE(m.SubMatches(0)): modus = abSummen: GoTo weiter
                If Not Treffer(reWWLeer, l) Is Nothing Then Feld("f_PDF_Warenwert").Value = 0: modus = abSummen: GoTo weiter
                Set m = Treffer(reZS, l)
                If Not m Is Nothing Then
                    Feld("f_PDF_Pfand").Value = ZahlDE(m.SubMatches(0))
                    Feld("f_PDF_Netto").Value = ZahlDE(m.SubMatches(1))
                    GoTo weiter
                End If
                Set m = Treffer(reSt, l)
                If Not m Is Nothing Then
                    steuerSaetze.Add CDbl(ZahlDE(m.SubMatches(0)))
                    mwstSumme = mwstSumme + ZahlDE(m.SubMatches(2))
                    GoTo weiter
                End If
                Set m = Treffer(reMinusRB, l)
                If Not m Is Nothing Then
                    Feld("f_PDF_Pfand").Value = ZahlDE(m.SubMatches(0))
                    Feld("f_PDF_Brutto").Value = ZahlDE(m.SubMatches(1))
                    GoTo weiter
                End If
                Set m = Treffer(reEnthalten, l)
                If Not m Is Nothing Then
                    steuerSaetze.Add CDbl(ZahlDE(m.SubMatches(0)))
                    mwstSumme = mwstSumme + ZahlDE(m.SubMatches(2))
                    bruttoBetraege = True
                    GoTo weiter
                End If
                Set m = Treffer(reRB, l)
                If Not m Is Nothing Then Feld("f_PDF_Brutto").Value = ZahlDE(m.SubMatches(0)): GoTo weiter

                If modus = abSummen Then
                    If flLayout Then
                        ' Skonto mit Vorzeichen; ohne NETTOWERT-Zeile mindert er den Warenwert laut Rechnung (RE 2625058)
                        Set m = Treffer(reSkonto, l)
                        If Not m Is Nothing Then SkontoAnhaengen m: GoTo weiter
                    Else
                        Set m = Treffer(reNachlass, l)
                        If Not m Is Nothing Then NachlassAnhaengen m, True: GoTo weiter
                    End If
                    If flLayout Then
                        Set m = Treffer(reVerg, l)
                        If Not m Is Nothing Then VerguetungAnhaengen m, True: letzte = "Nachlass": GoTo weiter
                        Set m = Treffer(reCO2, l)
                        If Not m Is Nothing Then CO2Anhaengen m: GoTo weiter
                        If Left$(s, 19) = "CO2-Mietabrechnung:" Then Protokoll "Info", s: GoTo weiter
                        If Left$(s, 9) = "FlascheNr" Then GoTo weiter
                    End If
                    ' Warenwert nach Nachlässen: ersetzt den WARENWERT für den Abgleich
                    Set m = Treffer(reNW, l)
                    If Not m Is Nothing Then Feld("f_PDF_Warenwert").Value = ZahlDE(m.SubMatches(0)): GoTo weiter
                End If

                Set m = Treffer(reSepaBetrag, l)
                If Not m Is Nothing Then
                    If Len(Feld("f_PDF_Brutto").Value) > 0 Then
                        If ZahlDE(m.SubMatches(0)) <> CCur(Feld("f_PDF_Brutto").Value) Then
                            Protokoll "Warnung", "SEPA-Lastschrift über " & m.SubMatches(0) & " weicht vom Rechnungsbetrag ab."
                        End If
                    End If
                    GoTo weiter
                End If
                Set m = Treffer(reSepaMandat, l)
                If Not m Is Nothing Then
                    Feld("f_Mandat").Value = "'" & m.SubMatches(0)
                    Feld("f_GlaeubigerId").Value = "'" & m.SubMatches(1)
                    Feld("f_Einzug").Value = DatumDE(m.SubMatches(2))
                    Protokoll "Info", "SEPA-Lastschrift erkannt: Mandat " & m.SubMatches(0) & ", Gläubiger-ID " & _
                                      m.SubMatches(1) & ", Einzug am " & m.SubMatches(2) & ". Zahlungsart in der E-Rechnung: Lastschrift (59)."
                    GoTo weiter
                End If
                If Not Treffer(reSepaHinweis, l) Is Nothing Then GoTo weiter
                ' "** Rückware **" unter einer Position: Menge ist dort schon negativ übernommen
                If Not Treffer(reRueckware, s) Is Nothing Then GoTo weiter
                ' "Leergutrückgabe:" mit Mengen ohne Betrag; das Pfand steht im LEERGUT-KONTO
                If modus = abPositionen And s = "Leergutr" & ChrW(252) & "ckgabe:" Then lgRueckgabe = True: GoTo weiter

                If Not Treffer(reIG, l) Is Nothing Then
                    igLieferung = True
                    Protokoll "Info", "Steuerfreie innergemeinschaftliche Lieferung: USt-Kategorie K, 0 %, Befreiungsgrund VATEX-EU-IC."
                    GoTo weiter
                End If
                Set m = Treffer(reUStId, l)
                If Not m Is Nothing Then
                    Feld("f_KUstId").Value = "'" & UStIdBereinigt(m.SubMatches(0))
                    Protokoll "Info", "USt-IdNr. des Empfängers aus der Rechnung übernommen: " & UStIdBereinigt(m.SubMatches(0))
                    GoTo weiter
                End If

                If modus = abPositionen Then
                    ' Vergütung unter einer Position: im WARENWERT schon abgezogen (RE 2623955)
                    If flLayout Then
                        Set m = Treffer(reVerg, l)
                        If Not m Is Nothing Then VerguetungAnhaengen m, False: letzte = "Nachlass": GoTo weiter
                    End If
                    Set m = Treffer(rePos, l)
                    If Not m Is Nothing Then
                        menge = CDbl(ZahlDE(m.SubMatches(2)))    ' "1-" = -1 (Rabatt)
                        betrag = ZahlDE(m.SubMatches(5))
                        If betrag < 0 And menge > 0 Then menge = -menge   ' Rückware: "4  80  14,000  56,00-"
                        If betrag > 0 And menge < 0 Then menge = RueckwareMinus(menge, m.SubMatches(1))
                        einheit = Einstellung("Einheit Ware")
                        ' Fassbier: Preis je hl, Menge = Liter / 100 ("30 Saalfelder Hell 30l 4 120,000 161,50 193,80", RE 2625393)
                        If flLayout And RundenKfm(CCur(menge) * ZahlDE(m.SubMatches(4))) <> betrag Then
                            liter = Abs(ZahlDE(Mid$(Trim$(m.SubMatches(3)), InStrRev(" " & Trim$(m.SubMatches(3)), " ")))) / 100 * Sgn(menge)
                            If RundenKfm(liter * ZahlDE(m.SubMatches(4))) = betrag Then
                                menge = CDbl(liter)
                                einheit = "HLT"
                                Protokoll "Info", "Preis je Hektoliter: Menge " & Format$(liter, "0.0###") & " hl statt Ka/Fa bei " & Trim$(m.SubMatches(1))
                            Else
                                ' Teil eines Kastens ("223 Zitrone 20/0,5  1  10  5,000  8,23  4,12": 10 von 20 Flaschen)
                                menge = TeilKasten(m, menge, betrag)
                            End If
                        End If
                        PositionAnhaengen "Ware", m.SubMatches(0), Trim$(m.SubMatches(1)), menge, _
                            einheit, ZahlDE(m.SubMatches(4)), betrag, Trim$(m.SubMatches(3) & "")
                        letzte = "Ware": letzteBez = Trim$(m.SubMatches(1))
                        GoTo weiter
                    End If
                    If flLayout Then
                        ' Stückartikel ohne Liter (Leihgerät mit Mietpreis, CO2-Flasche, fehlende Gläser)
                        Set m = Treffer(reStk, l)
                        If Not m Is Nothing Then
                            menge = CDbl(ZahlDE(m.SubMatches(2)))
                            betrag = ZahlDE(m.SubMatches(4))
                            If betrag < 0 And menge > 0 Then menge = -menge
                            If betrag > 0 And menge < 0 Then menge = RueckwareMinus(menge, m.SubMatches(1))
                            PositionAnhaengen "Ware", m.SubMatches(0), Trim$(m.SubMatches(1)), menge, _
                                Einstellung("Einheit Ware"), ZahlDE(m.SubMatches(3)), betrag, ""
                            letzte = "Ware": letzteBez = Trim$(m.SubMatches(1))
                            GoTo weiter
                        End If
                        ' Gratisware ohne Preis: Position mit Preis 0,00 (Menge = Ka/Fa)
                        Set m = Treffer(reOhnePreis, l)
                        If Not m Is Nothing Then
                            PositionAnhaengen "Ware", m.SubMatches(0), Trim$(m.SubMatches(1)), CDbl(ZahlDE(m.SubMatches(2))), _
                                Einstellung("Einheit Ware"), 0, 0, Trim$(m.SubMatches(3) & " " & m.SubMatches(4))
                            Protokoll "Info", "Ohne Preis (gratis) als Position mit Preis 0,00 übernommen: " & s
                            letzte = "Ware": letzteBez = Trim$(m.SubMatches(1))
                            GoTo weiter
                        End If
                        ' "** gratis **" ohne Betrag: Vermerk an die Bezeichnung der Position davor
                        If vorher = "Ware" And Not Treffer(reGratisVermerk, s) Is Nothing Then
                            BezeichnungErgaenzen "(gratis)"
                            letzte = vorher
                            GoTo weiter
                        End If
                        ' "001 ** gratis ** 48,45-" unter einer Position: Nachlass auf Belegebene
                        Set m = Treffer(reGratis, s)
                        If Not m Is Nothing Then BelegAbschlag "gratis (" & letzteBez & ")", ZahlDE(m.SubMatches(0)): GoTo weiter
                        If Not Treffer(reRueckgabe, s) Is Nothing Then GoTo weiter
                        ' Leihgerät, Ausgabe oder Rücknahme ohne Betrag: nicht in die E-Rechnung
                        If Not Treffer(reOhneBetrag, s) Is Nothing Then
                            Protokoll "Info", "Ohne Betrag, nicht in die E-Rechnung: " & s
                            letzte = "OhneBetrag"
                            GoTo weiter
                        End If
                    End If
                    If lgRueckgabe And Not Treffer(reArtNr, s) Is Nothing Then GoTo weiter
                    ' CO2-Flaschennummer unter "Rückgabe CO2-Flasche" (RE 2625393)
                    If lgRueckgabe And (Left$(s, 3) = "Nr:" Or Left$(s, 4) = "Nr.:") Then GoTo weiter
                ElseIf modus = abLeergut Then
                    Set m = Treffer(reLG, l)
                    If Not m Is Nothing Then LeergutAbschliessen lgOffen, reArtNr: PfandAnhaengen m: GoTo weiter
                    If flLayout Then
                        ' -raw: Zeilen sind vollständig, kein Zusammenfügen nötig
                        Set m = Treffer(reLG0, l)
                        If Not m Is Nothing Then PfandOhneDifferenz m: GoTo weiter
                    End If
                    ' pdftotext (Xpdf, Windows) verteilt eine Leergutzeile teils auf zwei Zeilen,
                    ' der Teil mit dem Pfandbetrag steht dabei VOR der Artikelnummer:
                    '   "                    36    1459-    16-  3,10    49,60-"
                    '   "99001 Euro 0,5   1443-  20"
                    ' Beide Teile werden spaltengenau übereinandergelegt.
                    If Len(lgOffen) > 0 Then
                        z = Ueberlagern(lgOffen, l)
                        If Len(z) > 0 Then
                            Set m = Treffer(reLG, z)
                            If Not m Is Nothing Then lgOffen = "": PfandAnhaengen m: GoTo weiter
                        End If
                    End If
                    ' Artikelzeile ohne Pfandbetrag (Kontostand) oder Teilzeile: für die nächste Zeile merken
                    If Not Treffer(reArtNr, s) Is Nothing Or Not Treffer(reLGRest, s) Is Nothing Then
                        LeergutAbschliessen lgOffen, reArtNr
                        lgOffen = l
                        GoTo weiter
                    End If
                End If

                ' Alles andere: Zusatzangaben auswerten, sonst als Hinweis protokollieren
                Set m = Treffer(reBestell, s)
                If Not m Is Nothing Then BestellNrSetzen m.SubMatches(0): GoTo weiter
                Set m = Treffer(reMarkt, l)
                If Not m Is Nothing Then Feld("f_Marktnr").Value = m.SubMatches(0): GoTo weiter
                Set m = Treffer(reFiliale, l)
                If Not m Is Nothing Then
                    If Len(Feld("f_LName").Value) = 0 Then Feld("f_LName").Value = Feld("f_KName").Value
                    Feld("f_LZeile2").Value = Trim$(m.SubMatches(2))
                    Feld("f_LPLZ").Value = "'" & m.SubMatches(0)
                    Feld("f_LOrt").Value = Trim$(m.SubMatches(1))
                    Protokoll "Info", "Lieferfiliale als Lieferort übernommen: " & m.SubMatches(0) & " " & _
                                      Trim$(m.SubMatches(1)) & ", " & Trim$(m.SubMatches(2))
                    GoTo weiter
                End If
                Set m = Treffer(reILN, l)
                If Not m Is Nothing Then
                    If Len(Feld("f_LGLN").Value) = 0 Then
                        Feld("f_LGLN").Value = "'" & m.SubMatches(0)
                    ElseIf Feld("f_LGLN").Value <> m.SubMatches(0) Then
                        Protokoll "Warnung", "Abweichende GLN im Text: " & s
                    End If
                    GoTo weiter
                End If
                Set m = Treffer(reMail, l)
                If Not m Is Nothing Then Feld("f_KEmail").Value = m.SubMatches(0): GoTo weiter
                ' Folgezeile einer Position oder Vergütung, z. B. "5 Flaschen mit Glas", "Preisausgleich"
                ' Hinweise gehören nicht dazu: Sätze mit Punkt am Ende ("Es gelten die Konditionen ...")
                ' und Zeilen mit Doppelpunkt ("Wochenendbereitschaftstelefon: 0151-...", RE 2621600)
                If flLayout And Len(vorher) > 0 And Right$(s, 1) <> "." And InStr(s, ":") = 0 Then
                    If vorher = "OhneBetrag" Then
                        Protokoll "Info", "Ohne Betrag, nicht in die E-Rechnung: " & s
                    Else
                        BezeichnungErgaenzen s
                        Protokoll "Info", "Folgezeile an die Bezeichnung angehängt: " & s
                    End If
                    letzte = vorher                 ' mehrere Folgezeilen ("mit Premix-Anlage", "SLF-BS 131")
                    GoTo weiter
                End If
                Protokoll "Info", "Nicht übernommen: " & s
weiter:
            Next i
        End If
    Next p

    LeergutAbschliessen lgOffen, reArtNr
    ' Ohne LEERGUT-KONTO steht das Pfand nur in "Zwischensumme (incl. 42,00- Pfand)"
    ' (Spool-Datei, TXT2E): eine Pfand-Position mit dem Saldo, wie beim Tabellen-Layout
    If flLayout And Not lgKonto And Len(CStr(Feld("f_PDF_Pfand").Value)) > 0 Then
        If CCur(Feld("f_PDF_Pfand").Value) <> 0 Then
            PositionAnhaengen "Pfand", "", "Pfand (Saldo laut Rechnung)", Sgn(Feld("f_PDF_Pfand").Value), Einstellung("Einheit Pfand"), _
                              Abs(CCur(Feld("f_PDF_Pfand").Value)), CCur(Feld("f_PDF_Pfand").Value), ""
            Protokoll "Info", "Pfand als Saldo laut Rechnung übernommen (" & Format$(Feld("f_PDF_Pfand").Value, "#,##0.00") & _
                              " EUR), die Rechnung enthält kein Leergut-Konto mit Lieferung und Rücknahme je Pfandartikel."
        End If
    End If
    LieferscheineMerken anzahlLS, lsListe
    Feld("f_PDF_MwSt").Value = mwstSumme
    SteuernAbschliessen igLieferung, steuerSaetze, mwstSumme, bruttoBetraege
End Sub

' MwSt-Sätze bzw. Steuerbefreiung auf die Positionen anwenden (beide Layouts)
Private Sub SteuernAbschliessen(ByVal igLieferung As Boolean, steuerSaetze As Collection, _
                                ByVal mwstSumme As Currency, ByVal bruttoBetraege As Boolean)
    Dim nullSatz As Double
    If igLieferung And InStr(EU_LAENDER, "|" & UCase$(Trim$(CStr(Feld("f_KLand").Value))) & "|") = 0 Then
        Protokoll "Fehler", "Steuerfreie Lieferung, aber Land des Empfängers '" & Feld("f_KLand").Value & _
                         "' ist kein anderes EU-Land. Ausfuhrlieferungen in Drittländer werden noch nicht unterstützt; bitte 'USt-Satz' und 'USt-Kat.' im Blatt Positionen prüfen."
    ElseIf igLieferung Then
        If steuerSaetze.Count > 0 Then Protokoll "Warnung", "Innergemeinschaftliche Lieferung, aber MwSt auf der Rechnung. Bitte prüfen."
        SteuerfreiSetzen "K"
        LieferortVomEmpfaenger
    ElseIf steuerSaetze.Count = 0 And Not bruttoBetraege And _
           InStr(EU_LAENDER, "|" & UCase$(Trim$(CStr(Feld("f_KLand").Value))) & "|") > 0 And _
           Len(Trim$(CStr(Feld("f_KUstId").Value))) > 0 Then
        ' Keine MwSt, Empfänger in einem anderen EU-Land mit USt-IdNr. (RE 2615039, Italien)
        Protokoll "Warnung", "Keine MwSt und kein Hinweis auf die Steuerbefreiung auf der Rechnung. Empfänger in " & _
            Feld("f_KLand").Value & " mit USt-IdNr. " & Feld("f_KUstId").Value & ": als steuerfreie innergemeinschaftliche " & _
            "Lieferung (USt-Kat. K, VATEX-EU-IC) übernommen. Bitte prüfen. Die Rechnung selbst muss den Hinweis " & _
            "'Steuerfreie innergemeinschaftliche Lieferung' (§ 14 Abs. 4 Nr. 8 UStG) und beide USt-IdNrn. (§ 14a Abs. 3 UStG) enthalten. In der E-Rechnung steht der Befreiungsgrund (VATEX-EU-IC)."
        SteuerfreiSetzen "K"
        LieferortVomEmpfaenger
    ElseIf steuerSaetze.Count = 0 And NullBeleg() Then
        nullSatz = CDbl(Val(Replace(EinstellungOderLeer("MwSt-Satz Nullbeleg"), ",", ".")))
        If nullSatz <= 0 Then nullSatz = 19
        steuerSaetze.Add nullSatz
        SteuersatzSetzen steuerSaetze
        Protokoll "Info", "Beleg ohne Betrag und ohne MwSt-Zeile (z. B. Gratisware, Umtausch): Positionen mit " & nullSatz & _
                          " % MwSt, Rechnungsbetrag 0,00 (Einstellung 'MwSt-Satz Nullbeleg', leer = 19)."
    ElseIf steuerSaetze.Count = 0 And BelegOhneBetrag() Then
        Protokoll "Info", "Keine berechneten Positionen und Rechnungsbetrag 0,00 (z. B. nur Rücknahme von Leihgeräten): keine E-Rechnung nötig."
    ElseIf steuerSaetze.Count = 0 Then
        Protokoll "Fehler", "Kein MwSt-Satz und kein Hinweis auf eine Steuerbefreiung gefunden. Bitte Spalten 'USt-Satz' und 'USt-Kat.' im Blatt Positionen ausfüllen."
    Else
        SteuersatzSetzen steuerSaetze
        If bruttoBetraege Then BruttoInNetto steuerSaetze, mwstSumme
    End If
End Sub

' Rechnung mit Bruttobeträgen ("ENTHALTENE MWSt."): Die E-Rechnung verlangt
' Nettopreise. Preise werden auf 4 Stellen netto umgerechnet, Beträge = Menge x
' Nettopreis. Damit Nettosumme, MwSt und Zahlbetrag genau der Rechnung
' entsprechen (Vorgabe Frank 25.11.2026), wird die Rundungsdifferenz zur
' Nettosumme laut Rechnung (Rechnungsbetrag - enthaltene MwSt) centweise auf die
' Positionen mit dem größten Rundungsrest verteilt; deren Nettopreis wird passend
' neu berechnet. Nur was so nicht aufgeht (selten), wird Rundungsbetrag (BT-114).
' Mit tests/parser_test.py (brutto_in_netto) abgleichen.
Private Sub BruttoInNetto(saetze As Collection, ByVal mwstPdf As Currency)
    Dim ws As Worksheet, z As Long, letzte As Long, faktor As Double, i As Long, beste As Long
    Dim preis As Currency, betrag As Currency, summe As Currency, mwst As Currency, rundung As Currency
    Dim ziel As Currency, schritt As Currency, n As Long, verteilt As Long, menge As Currency
    Dim rest() As Double, gesperrt() As Boolean

    If saetze.Count <> 1 Then
        Protokoll "Fehler", "Bruttobeträge mit mehreren MwSt-Sätzen werden nicht unterstützt. Bitte Preise und Beträge im Blatt Positionen netto eintragen."
        Exit Sub
    End If
    faktor = 1 + saetze(1) / 100
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    letzte = LetzteZeile(ws, SP_TYP)
    If letzte < 2 Then Exit Sub
    ReDim rest(2 To letzte)
    ReDim gesperrt(2 To letzte)
    For z = 2 To letzte
        preis = Runden4(CDbl(ws.Cells(z, SP_PREIS).Value) / faktor)
        If ws.Cells(z, SP_TYP).Value = "Nachlass" Then
            betrag = RundenKfm(CDbl(ws.Cells(z, SP_BETRAG).Value) / faktor)
            gesperrt(z) = True
        Else
            betrag = RundenKfm(CCur(ws.Cells(z, SP_MENGE).Value) * preis)
        End If
        rest(z) = CDbl(ws.Cells(z, SP_BETRAG).Value) / faktor - CDbl(betrag)   ' genauer Nettobetrag - gerundeter
        ' Nettopreis mit 4 Stellen: als Double schreiben und 4 Stellen anzeigen. Ein
        ' Currency-Wert bzw. das Format mit 2 Stellen führte in Excel zu 11,76 statt
        ' 11,7647 und damit zu Fehlern "Menge x Preis" (Test 1.11.1).
        ws.Cells(z, SP_PREIS).NumberFormat = "#,##0.0000"
        ws.Cells(z, SP_PREIS).Value = CDbl(preis)
        ws.Cells(z, SP_BETRAG).Value = betrag
        summe = summe + betrag
    Next z

    If Len(CStr(Feld("f_PDF_Brutto").Value)) > 0 Then
        ziel = CCur(Feld("f_PDF_Brutto").Value) - mwstPdf
        Feld("f_PDF_Netto").Value = ziel
        ' Differenz centweise verteilen: jeweils auf die Position, deren Rundungsrest
        ' am weitesten in die nötige Richtung zeigt und deren Preis sich passend setzen lässt
        schritt = IIf(ziel > summe, 0.01, -0.01)
        n = CLng(Abs(ziel - summe) * 100)
        ' Nur echte Rundungsdifferenzen verteilen (höchstens 1 Cent je Position). Eine
        ' größere Differenz ist ein Lesefehler (z. B. fehlende Position) und darf nicht
        ' über die Preise kaschiert werden: dann bleibt sie stehen und die Prüfung meldet sie.
        If n > letzte - 1 Then
            Protokoll "Warnung", "Differenz zur Nettosumme der Rechnung " & Format$(ziel - summe, "0.00") & _
                                 " EUR ist keine Rundungsdifferenz und wird nicht verteilt. Fehlt eine Position?"
            n = 0
        End If
        Do While verteilt < n
            beste = 0
            For i = 2 To letzte
                If Not gesperrt(i) Then
                    If beste = 0 Then
                        beste = i
                    ElseIf rest(i) * Sgn(schritt) > rest(beste) * Sgn(schritt) Then
                        beste = i
                    End If
                End If
            Next i
            If beste = 0 Then Exit Do
            gesperrt(beste) = True
            menge = CCur(ws.Cells(beste, SP_MENGE).Value)
            If menge <> 0 Then
                betrag = CCur(ws.Cells(beste, SP_BETRAG).Value) + schritt
                preis = Runden4(CDbl(betrag) / CDbl(menge))
                If RundenKfm(menge * preis) = betrag Then
                    ws.Cells(beste, SP_PREIS).Value = CDbl(preis)
                    ws.Cells(beste, SP_BETRAG).Value = betrag
                    summe = summe + schritt
                    verteilt = verteilt + 1
                End If
            End If
        Loop
        mwst = RundenKfm(summe * saetze(1) / 100)
        rundung = CCur(Feld("f_PDF_Brutto").Value) - (summe + mwst)
    End If
    Feld("f_Rundung").Value = rundung
    Protokoll "Info", "Rechnung mit Bruttobeträgen (enthaltene MwSt " & saetze(1) & " %): Preise, Pfand und Nachlässe in netto umgerechnet" & _
                      IIf(verteilt > 0, ", Rundungsdifferenz " & Format$(verteilt * schritt, "0.00") & " EUR auf " & verteilt & " Position(en) verteilt", "") & "."
    If rundung <> 0 Then
        Protokoll "Info", "Restliche Rundungsdifferenz " & Format$(rundung, "0.00") & " EUR als Rundungsbetrag (BT-114)."
    End If
    If Abs(rundung) > 0.01 * (letzte - 1) Then
        Protokoll "Warnung", "Rundungsdifferenz " & Format$(rundung, "0.00") & " EUR ist größer als erwartet. Bitte Positionen prüfen."
    End If
End Sub

' Kaufmännisch auf 4 Stellen runden (Nettopreis)
Private Function Runden4(ByVal x As Double) As Currency
    Runden4 = Sgn(x) * Int(Abs(x) * 10000 + 0.5) / 10000
End Function

' Innergemeinschaftliche Lieferung (BR-IC-12): Lieferland ist Pflicht. Ohne
' eigenen Lieferort ("Wir lieferten an") gilt die Anschrift des Empfängers.
Private Sub LieferortVomEmpfaenger()
    If Len(Feld("f_LName").Value) > 0 Or Len(Feld("f_LOrt").Value) > 0 Then Exit Sub
    Feld("f_LName").Value = Feld("f_KName").Value
    Feld("f_LZeile2").Value = Feld("f_KStrasse").Value
    Feld("f_LPLZ").Value = "'" & Feld("f_KPLZ").Value
    Feld("f_LOrt").Value = Feld("f_KOrt").Value
    Feld("f_LLand").Value = Feld("f_KLand").Value
    Protokoll "Info", "Kein Lieferort auf der Rechnung: Anschrift des Empfängers als Lieferort übernommen (Lieferland " & Feld("f_KLand").Value & ")."
End Sub

' Nachlass auf den Warenwert (z. B. Skonto, bereits abgezogen) als Position vom
' Typ "Nachlass". Der Adapter macht daraus einen Abschlag auf Belegebene (BG-20)
' mit USt-Satz der Rechnung; das Pfand bleibt unberührt.
' Gruppen: 0 Art, 1 Text, 2 Basis, 3 Prozent, 4 Betrag
' nachWarenwert = False: Zeile steht über WARENWERT (z. B. "Aktion Eigenbier Flasche
' 368,00 EU 7,00 25,76-", RE 2604587), ist im Warenwert also schon abgezogen; das
' Minus steht dort außerhalb der Gruppe 4, der Betrag ist immer ein Nachlass.
' nachWarenwert = True: Basis und Betrag mit Vorzeichen. Auf einer Minus-Rechnung ist
' der Skonto positiv ("Skonto 8,60-EU 2,00 0,17", RE 2604747): er verringert die
' Gutschrift und wird wie im Layout Flaschen/Liter eine Position (BelegAbschlag), da
' die E-Rechnung einen Abschlag nur mit positivem Betrag kennt (ab PDF2E 1.65.2).
Private Sub NachlassAnhaengen(ByVal m As Object, ByVal nachWarenwert As Boolean)
    Dim basis As Currency, prozent As Currency, wert As Currency, bez As String

    basis = ZahlDE(m.SubMatches(2))
    prozent = ZahlDE(m.SubMatches(3))
    wert = ZahlDE(m.SubMatches(4))
    If Not nachWarenwert Then wert = -Abs(wert)
    bez = Trim$(m.SubMatches(0)) & " " & m.SubMatches(3) & " % auf " & m.SubMatches(2) & " EUR"

    If wert < 0 Then
        PositionAnhaengen "Nachlass", "", bez, 1, "", -wert, wert, Trim$(m.SubMatches(1) & "")
        Protokoll "Info", bez & " als Nachlass auf Belegebene übernommen: " & Format$(wert, "#,##0.00")
    Else
        If Len(Trim$(m.SubMatches(1) & "")) > 0 Then bez = bez & " (" & Trim$(m.SubMatches(1)) & ")"
        BelegAbschlag bez, wert
    End If
    If RundenKfm(Abs(basis) * prozent / 100) <> Abs(wert) Then
        Protokoll "Warnung", bez & ": berechnet " & Format$(RundenKfm(Abs(basis) * prozent / 100), "#,##0.00") & _
                             ", laut Rechnung " & m.SubMatches(4) & "."
    End If
    If Not nachWarenwert Then Exit Sub
    ' Basis auch = WARENWERT-Zeile oder Summe der Warenpositionen vor Aktionen
    ' ("Skonto ... 368,00 EU" bei WARENWERT 342,24 nach Aktion 7 %, RE 2604587)
    If Len(Feld("f_PDF_Warenwert").Value) > 0 Then
        If basis <> CCur(Feld("f_PDF_Warenwert").Value) And basis <> mWarenwertZeile And basis <> PositionenSumme("Ware") Then
            Protokoll "Warnung", bez & ": Basis weicht vom Warenwert " & Format$(Feld("f_PDF_Warenwert").Value, "#,##0.00") & " ab."
        End If
    End If
End Sub

' Mehrere Lieferscheine auf einer Rechnung (Saalfeld RE 2627322, 2627336) sind
' normal: alle mit Datum ins Feld f_Lieferscheine ("29352 vom 23.12.2026; 29426
' vom 23.12.2026"), daraus wird der Freitext BT-22 der E-Rechnung; BT-16 bleibt
' der erste. Deshalb nur Info, keine Warnung (ab PDF2E 1.64.6 / TXT2E 1.36.6).
Private Sub LieferscheineMerken(ByVal anzahlLS As Long, ByVal lsListe As String)
    If NameVorhanden("f_Lieferscheine") Then
        If anzahlLS > 1 Then Feld("f_Lieferscheine").Value = "'" & lsListe Else Feld("f_Lieferscheine").Value = ""
    End If
    If anzahlLS > 1 Then Protokoll "Info", anzahlLS & " Lieferscheine: " & lsListe & _
        ". Alle stehen als Freitext in der E-Rechnung, als Lieferschein-Nr. (BT-16) der erste."
End Sub

' Eine offene Teilzeile ohne Artikelnummer, die keinem Artikel zugeordnet werden
' konnte, wäre ein fehlender Pfandbetrag - deshalb als Warnung protokollieren.
' Eine vollständige Artikelzeile ohne Pfandbetrag (Differenz 0) wird hier
' ausgewertet: Lieferung und Rückgabe gleich groß, z. B. 5 geliefert, 5 zurück.
Private Sub LeergutAbschliessen(ByRef lgOffen As String, ByVal reArtNr As Object)
    Dim m As Object
    If Len(lgOffen) > 0 Then
        If Treffer(reArtNr, Trim$(lgOffen)) Is Nothing Then
            Protokoll "Warnung", "Leergutzeile keinem Artikel zugeordnet: " & Trim$(lgOffen)
        Else
            Set m = Treffer(NeuesRegex("^\s*(\d{5})\s+(\S+(?: \S+)*)\s{2,}(.*\S)\s+(\d+,\d{2})\s*$"), lgOffen)
            If Not m Is Nothing Then PfandOhneDifferenz m
        End If
    End If
    lgOffen = ""
End Sub

' Leergutzeile ohne Pfandbetrag: Gruppen 0 ArtNr, 1 Bezeichnung, 2 Mengen
' (ALTER SALDO, LIEFERUNG, ZURÜCK, NEUER SALDO; leere fehlen), 3 Pfandsatz.
' Sind Lieferung und Rückgabe gleich (Differenz 0), entstehen trotzdem zwei
' Positionen: +Menge und -Menge zum Pfandsatz. Saldiert wäre das 0,00 EUR, was
' z. B. EDEKA und REWE nicht annehmen. Zeilen ohne Bewegung (nur Saldo) entfallen.
Private Sub PfandOhneDifferenz(ByVal m As Object)
    Dim artNr As String, bez As String, einheit As String
    Dim satz As Currency, lief As Double, zur As Double

    If UCase$(EinstellungOderLeer("Pfand aufteilen")) = "NEIN" Then Exit Sub
    If Not LeergutAufteilen(CStr(m.SubMatches(2)), 0, lief, zur) Then
        Protokoll "Warnung", "Leergutzeile ohne Pfandbetrag nicht auswertbar: " & Trim$(m.Value)
        Exit Sub
    End If
    If lief = 0 And zur = 0 Then Exit Sub         ' keine Bewegung, nur Kontostand

    artNr = m.SubMatches(0)
    bez = "Pfand " & Trim$(m.SubMatches(1))
    einheit = Einstellung("Einheit Pfand")
    satz = ZahlDE(m.SubMatches(3))
    If lief <> 0 Then PositionAnhaengen "Pfand", artNr, bez & " Lieferung", lief, einheit, satz, RundenKfm(CCur(lief) * satz), ""
    If zur <> 0 Then PositionAnhaengen "Pfand", artNr, bez & " Rücknahme", -zur, einheit, satz, RundenKfm(CCur(-zur) * satz), ""
    Protokoll "Info", "Leergut mit Differenz 0 als Lieferung und Rücknahme übernommen: " & bez & " " & lief & " / " & zur
End Sub

' Legt zwei Textzeilen spaltengenau übereinander. Leer, wenn sich Zeichen überschneiden.
Private Function Ueberlagern(ByVal a As String, ByVal b As String) As String
    Dim n As Long, i As Long, ca As String, cb As String, erg As String
    n = Len(a)
    If Len(b) > n Then n = Len(b)
    a = a & Space$(n - Len(a))
    b = b & Space$(n - Len(b))
    For i = 1 To n
        ca = Mid$(a, i, 1)
        cb = Mid$(b, i, 1)
        If ca <> " " And cb <> " " Then Exit Function
        If ca <> " " Then erg = erg & ca Else erg = erg & cb
    Next i
    Ueberlagern = erg
End Function

' Leergutzeile übernehmen. Gruppen: 0 ArtNr, 1 Bezeichnung, 2 Mengen vor MENGE DIFF.,
' 3 MENGE DIFF., 4 Pfandsatz, 5 Pfandbetrag.
' Standard (Einstellung "Pfand aufteilen" = Ja): Lieferung und Rücknahme als zwei
' Positionen mit positiver bzw. negativer Menge, wie es z. B. REWE verlangt
' (keine Saldierung). Lässt sich die Zeile nicht eindeutig aufteilen, bleibt es
' bei einer Position mit der Differenz und einer Warnung im Protokoll.
Private Sub PfandAnhaengen(ByVal m As Object)
    Dim artNr As String, bez As String, einheit As String
    Dim diff As Double, satz As Currency, betrag As Currency, lief As Double, zur As Double

    artNr = m.SubMatches(0)
    bez = "Pfand " & Trim$(m.SubMatches(1))
    einheit = Einstellung("Einheit Pfand")
    diff = CDbl(ZahlDE(m.SubMatches(3)))
    satz = ZahlDE(m.SubMatches(4))
    betrag = ZahlDE(m.SubMatches(5))

    If UCase$(EinstellungOderLeer("Pfand aufteilen")) <> "NEIN" Then
        If LeergutAufteilen(CStr(m.SubMatches(2)), diff, lief, zur) Then
            If lief <> 0 Then PositionAnhaengen "Pfand", artNr, bez & " Lieferung", lief, einheit, satz, RundenKfm(CCur(lief) * satz), ""
            If zur <> 0 Then PositionAnhaengen "Pfand", artNr, bez & " Rücknahme", -zur, einheit, satz, RundenKfm(CCur(-zur) * satz), ""
            Exit Sub
        End If
        Protokoll "Warnung", "Pfand nicht in Lieferung und Rücknahme aufteilbar, Differenz übernommen: " & Trim$(m.Value)
    End If
    PositionAnhaengen "Pfand", artNr, bez, diff, einheit, satz, betrag, ""
End Sub

' Lieferung und Rücknahme aus den Mengen vor MENGE DIFF. bestimmen. "mitte" enthält
' eine Auswahl aus ALTER SALDO, LIEFERUNG, ZURÜCK (leere Spalten fehlen im Text)
' und als letzte Zahl NEUER SALDO. Es gilt LIEFERUNG - ZURÜCK = DIFF und
' ALT + DIFF = NEU. Gesucht ist die eindeutige Zuordnung, die beides erfüllt.
' Mit tests/parser_test.py (leergut_aufteilen) abgleichen.
Private Function LeergutAufteilen(ByVal mitte As String, ByVal diff As Double, _
                                  ByRef lief As Double, ByRef zur As Double) As Boolean
    Dim t() As String, w() As Double, n As Long, i As Long, k As Long, maske As Long, bits As Long
    Dim v(0 To 2) As Double, neu As Double, anzahl As Long, tL As Double, tZ As Double, s As Long

    mitte = Trim$(mitte)
    If Len(mitte) = 0 Then Exit Function
    Do While InStr(mitte, "  ") > 0: mitte = Replace(mitte, "  ", " "): Loop
    t = Split(mitte, " ")
    n = UBound(t)                       ' letzter Wert = NEUER SALDO
    ReDim w(0 To n)
    For i = 0 To n
        If Not t(i) Like "*#*" Then Exit Function
        w(i) = CDbl(ZahlDE(t(i)))
    Next i
    If mLgOhneSaldo Then
        ' Nur LIEFERUNG und ZURÜCK (leere fehlen): "1" bei DIFF 1- = Rückgabe 1,
        ' "2- 3" bei DIFF 5- = Lieferung -2 (Rückware), Rückgabe 3 (RE 2600013)
        If n > 1 Then Exit Function
        For maske = 1 To 3              ' Bit 0 = LIEFERUNG, 1 = ZURÜCK
            bits = (maske And 1) + ((maske And 2) \ 2)
            If bits = n + 1 Then
                i = 0
                If maske And 1 Then v(1) = w(i): i = i + 1 Else v(1) = 0
                If maske And 2 Then v(2) = w(i) Else v(2) = 0
                If v(1) - v(2) = diff Then
                    If anzahl = 0 Or v(1) <> tL Or v(2) <> tZ Then anzahl = anzahl + 1
                    tL = v(1): tZ = v(2)
                End If
            End If
        Next maske
        If anzahl = 1 Then lief = tL: zur = tZ: LeergutAufteilen = True
        Exit Function
    End If
    neu = w(n)

    ' Vorne kann ein Rest der Bezeichnung stehen ("202 Fass 30,00 EU 1  37  2  39  2 ...",
    ' die "1" gehört zur Bezeichnung, Spool). Höchstens ALT, LIEFERUNG, ZURÜCK vor NEU;
    ' passt keine eindeutige Zuordnung, die vorderen Werte nacheinander weglassen.
    For s = IIf(n > 3, n - 3, 0) To n - 1
        anzahl = 0
        For maske = 0 To 7              ' Bit 0 = ALT, 1 = LIEFERUNG, 2 = ZURÜCK
            bits = (maske And 1) + ((maske And 2) \ 2) + ((maske And 4) \ 4)
            If bits = n - s Then
                i = s
                For k = 0 To 2
                    If maske And (2 ^ k) Then v(k) = w(i): i = i + 1 Else v(k) = 0
                Next k
                If v(1) - v(2) = diff And v(0) + diff = neu Then
                    If anzahl = 0 Or v(1) <> tL Or v(2) <> tZ Then anzahl = anzahl + 1
                    tL = v(1): tZ = v(2)
                End If
            End If
        Next maske
        If anzahl = 1 Then lief = tL: zur = tZ: LeergutAufteilen = True: Exit Function
    Next s

    ' NEUER SALDO 0 druckt BSI leer ("15 Ka. 20x0,5l BV Sa  1  2  3  1-  1,50  1,50-",
    ' Saalfeld RE 2626888: ALT 1 + LIEFERUNG 2 - ZURÜCK 3 = 0). Dann sind alle Werte
    ' ALT, LIEFERUNG, ZURÜCK und es muss ALT + DIFF = 0 gelten.
    For s = IIf(n > 2, n - 2, 0) To n
        anzahl = 0
        For maske = 0 To 7
            bits = (maske And 1) + ((maske And 2) \ 2) + ((maske And 4) \ 4)
            If bits = n + 1 - s Then
                i = s
                For k = 0 To 2
                    If maske And (2 ^ k) Then v(k) = w(i): i = i + 1 Else v(k) = 0
                Next k
                If v(1) - v(2) = diff And v(0) + diff = 0 Then
                    If anzahl = 0 Or v(1) <> tL Or v(2) <> tZ Then anzahl = anzahl + 1
                    tL = v(1): tZ = v(2)
                End If
            End If
        Next maske
        If anzahl = 1 Then lief = tL: zur = tZ: LeergutAufteilen = True: Exit Function
    Next s
End Function

Private Sub LieferortLesen(zeilen() As String, ByVal i As Long)
    Dim z As Collection, s As String, m As Object
    Set z = New Collection
    z.Add Trim$(Mid$(zeilen(i), InStr(zeilen(i), "Wir lieferten an:") + 17))
    i = i + 1
    Do While i <= UBound(zeilen)
        s = Trim$(zeilen(i))
        If Len(s) = 0 Then Exit Do
        z.Add s
        i = i + 1
    Loop
    Feld("f_LName").Value = z(1)
    If z.Count >= 3 Then
        ' z. B. "GLN. 4388096598622 Henkerstegstraße 2a"
        Set m = Treffer(NeuesRegex("^GLN\.?:?\s*(\d{13})\s*(.*)$"), z(2))
        If m Is Nothing Then
            Feld("f_LZeile2").Value = z(2)
        Else
            Feld("f_LGLN").Value = "'" & m.SubMatches(0)
            Feld("f_LZeile2").Value = Trim$(m.SubMatches(1))
        End If
        Set m = Treffer(NeuesRegex("^(?:([A-Z]{1,3})\s*-\s*(\d{4,5})|(\d{5}))\s+(.+)$"), z(z.Count))
        If Not m Is Nothing Then
            Feld("f_LPLZ").Value = "'" & m.SubMatches(1) & m.SubMatches(2)
            Feld("f_LOrt").Value = Trim$(m.SubMatches(3))
            If Len(m.SubMatches(0) & "") > 0 Then Feld("f_LLand").Value = LandAusKennzeichen(m.SubMatches(0))
        End If
    End If
End Sub

' Lieferort aus der Spool-Datei (TXT2E, kopfAusLayout):
'   "Wir lieferten an:              14025   2606934   26.11.2026"   (Kopfzahlen rechts)
'   "Duphorn + Franke GmbH & Co. KG", Leerzeile, "Schloßstrasse 28-31", "39240  Calbe/Saale"
'   "ILN-Nr.: 4303146000009"          GLN des Lieferorts, beendet den Block
' Leerzeilen im Block werden übersprungen. Mit tests/parser_test.py (lieferort_block) abgleichen.
Private Sub LieferortBlockLesen(zeilen() As String, ByVal i As Long, rePLZ As Object)
    Dim z As New Collection, j As Long, k As Long, s As String, m As Object, name As String, reGLN As Object
    Set reGLN = NeuesRegex("^ILN(?:-Nr\.)?:\s*(\d{13})?")
    For j = i + 1 To UBound(zeilen)
        If InStr(zeilen(j), "ARTNR") > 0 And InStr(zeilen(j), "BEZEICHNUNG") > 0 Then Exit For
        s = Trim$(zeilen(j))
        If Len(s) > 0 Then
            Set m = Treffer(reGLN, s)
            If Not m Is Nothing Then
                If Len(m.SubMatches(0) & "") > 0 Then Feld("f_LGLN").Value = "'" & m.SubMatches(0)
                Exit For
            End If
            If InStr(s, "     ") > 0 Then s = Left$(s, InStr(s, "     ") - 1)
            If s Like "#############" Then
                ' GLN ohne "ILN-Nr.:" unter der Anschrift des Lieferorts (Spool, RE 2603569)
                Feld("f_LGLN").Value = "'" & s
                Exit For
            End If
            z.Add s
        End If
    Next j
    If z.Count = 0 Then Exit Sub                ' leerer Block: kein abweichender Lieferort
    For k = 1 To z.Count
        If Not Treffer(rePLZ, z(k)) Is Nothing Then Exit For
    Next k
    If k > z.Count Or k < 2 Then
        Feld("f_LName").Value = z(1)
        Protokoll "Warnung", "Lieferort ohne PLZ und Ort gelesen: " & z(1) & ". Bitte im Blatt 'Rechnung' prüfen."
        Exit Sub
    End If
    For j = 1 To IIf(k >= 3, k - 2, 1)
        name = name & IIf(Len(name) > 0, " ", "") & z(j)
    Next j
    Feld("f_LName").Value = name
    If k >= 3 Then Feld("f_LZeile2").Value = z(k - 1)
    Set m = Treffer(rePLZ, z(k))
    Feld("f_LPLZ").Value = "'" & m.SubMatches(1) & m.SubMatches(2)
    Feld("f_LOrt").Value = Trim$(m.SubMatches(3))
    If Len(m.SubMatches(0) & "") > 0 Then Feld("f_LLand").Value = LandAusKennzeichen(m.SubMatches(0))
    Protokoll "Info", "Lieferort übernommen: " & name & ", " & Feld("f_LZeile2").Value & ", " & _
                      Trim$(Feld("f_LPLZ").Value & " " & Feld("f_LOrt").Value)
End Sub

' Menge in Kästen, wenn nur ein Teil eines Kastens berechnet ist (Spool, TXT2E):
'   "223 Gessner Zitrone 20/0,5   1   10   5,000   8,23   4,12"   10 von 20 Flaschen = 0,5 Ka
'   "1115 Apfelschorle   10   5,000   10,59   5,30"                (Ka-Spalte leer)
' Flaschen: erste Zahl vor den Litern, sonst die Zahl in der Ka/Fa-Spalte. Flaschen je
' Kasten aus der Bezeichnung ("20/0,5", "20 x 0,33"), sonst übliche Größen. Passt keine
' Menge zum Betrag, bleibt die gelesene. Mit tests/parser_test.py (teil_kasten) abgleichen.
Private Function TeilKasten(ByVal m As Object, ByVal menge As Double, ByVal betrag As Currency) As Double
    Dim t() As String, preis As Currency, mp As Object, kandidat As Double, s As String
    Dim fl As Double, gr As Variant, groessen As Variant
    TeilKasten = menge
    preis = ZahlDE(m.SubMatches(4))
    s = Trim$(m.SubMatches(3) & "")
    Do While InStr(s, "  ") > 0: s = Replace(s, "  ", " "): Loop
    t = Split(s, " ")
    If UBound(t) >= 1 Then fl = Abs(CDbl(ZahlDE(t(0)))) Else fl = Abs(menge)
    Set mp = Treffer(NeuesRegex("(\d{1,2})\s*[/x]\s*0?,\d"), m.SubMatches(1))
    If mp Is Nothing Then groessen = Array(20, 24, 12, 6, 30, 10) Else groessen = Array(CLng(mp.SubMatches(0)))
    If fl = 0 Then Exit Function
    For Each gr In groessen
        If gr > 0 Then
            kandidat = Round(fl / gr, 4) * IIf(betrag < 0 Or menge < 0, -1, 1)
            If RundenKfm(CCur(kandidat) * preis) = betrag Then
                TeilKasten = kandidat
                Protokoll "Info", "Teil eines Kastens: " & fl & " Flaschen von " & gr & " = Menge " & _
                                  Format$(kandidat, "0.0###") & " bei " & Trim$(m.SubMatches(1))
                Exit Function
            End If
        End If
    Next gr
End Function

' Minus-Rechnung (Rückschreibung) mit Rückware: BSI druckt die Menge negativ, den Betrag
' aber positiv ("225 Gessner Cola 20/0,5  5-  100-  50,000-  7,90  39,50", RE 2607368).
' Der Betrag zählt (die Summen der Rechnung rechnen mit +39,50); die Menge bekommt
' dasselbe Vorzeichen, damit Menge x Preis = Betrag gilt (Preis darf nicht negativ sein).
Private Function RueckwareMinus(ByVal menge As Double, ByVal bezeichnung As String) As Double
    RueckwareMinus = -menge
    Protokoll "Info", "Menge negativ, Betrag positiv (Rückware in Minus-Rechnung): Menge " & _
                      Format$(-menge, "0.0###") & " übernommen bei " & Trim$(bezeichnung)
End Function

' "Herr", "Frau", "Herrn", "Firma" als eigene Zeile über dem Namen
Private Function AnredeZeile(ByVal s As String) As Boolean
    Select Case LCase$(s)
        Case "herr", "herrn", "herren", "frau", "firma", "familie"
            AnredeZeile = True
    End Select
End Function

' Text in Spalten zerlegen (Trenner: mindestens 3 Leerzeichen)
Private Function Spalten(ByVal s As String) As Collection
    Dim c As New Collection, teil As Variant
    s = Trim$(s)
    Do While InStr(s, "   ") > 0
        teil = Trim$(Left$(s, InStr(s, "   ") - 1))
        If Len(teil) > 0 Then c.Add teil
        s = Trim$(Mid$(s, InStr(s, "   ")))
    Loop
    If Len(s) > 0 Then c.Add s
    Set Spalten = c
End Function

' Lieferort aus dem -layout-Text (RE 2625469):
'   "Lieferung an: Markgrafen Getränkemarkt        Könitzerstraße 1b"
'   "              Markt: 300                      Kaulsdorf"
'   "         ILN: 4014418073002"
' Name links, Straße rechts; darunter Marktnummer, Ort (PLZ fehlt meist), GLN.
' Mehrzeiliger Name (RE 2600014, ab 1.61.11): eine Zeile über "Lieferung an:" und
' Zeilen darunter in der linken Spalte gehören zum Namen, der Ort steht rechts
' unter der Straße:
'   "                      Klaus-Martin"
'   "        Lieferung an: Stöcker                         Dorfstraße 4"
'   "                      SV Orlamünde e.V./ Abt. Darts   Eichenberg"
Private Sub LieferungAnLesen(zeilen() As String, ByVal i As Long, rePLZ As Object)
    Dim c As Collection, k As Long, j As Long, s As String, m As Object, von As Long
    Dim reMarktNr As Object, reGLN As Object, reGLNLeer As Object
    Dim namePos As Long, strPos As Long, pos As Long, name As String
    Set reMarktNr = NeuesRegex("^Markt(?:nummer)?:\s*(\d+)$")
    Set reGLN = NeuesRegex("^(?:ILN|GLN)\.?:\s*(\d{13})$")
    Set reGLNLeer = NeuesRegex("^(?:ILN|GLN)\.?:\s*\d*$")
    von = InStr(zeilen(i), "Lieferung an:") + 13
    Set c = Spalten(Mid$(zeilen(i), von))
    If c.Count >= 1 Then
        name = c(1)
        namePos = InStr(von, zeilen(i), c(1))
    End If
    If c.Count >= 2 Then
        Feld("f_LZeile2").Value = c(2)
        strPos = InStr(namePos + Len(c(1)), zeilen(i), c(2))
    End If
    ' Namensteile über der Zeile: allein in der Zeile und genau in der Namensspalte
    For j = i - 1 To IIf(i > 4, i - 4, 0) Step -1
        s = Trim$(zeilen(j))
        If Len(s) > 0 Then
            pos = Len(zeilen(j)) - Len(LTrim$(zeilen(j))) + 1
            If namePos = 0 Or Abs(pos - namePos) > 2 Or Spalten(zeilen(j)).Count <> 1 Then Exit For
            name = s & " " & name
        End If
    Next j
    For j = i + 1 To UBound(zeilen)
        If InStr(zeilen(j), "ARTNR") > 0 And InStr(zeilen(j), "BEZEICHNUNG") > 0 Then Exit For
        Set c = Spalten(zeilen(j))
        von = 1
        For k = 1 To c.Count
            s = c(k)
            pos = InStr(von, zeilen(j), s)
            von = pos + Len(s)
            Set m = Treffer(reMarktNr, s)
            If Not m Is Nothing Then
                Feld("f_Marktnr").Value = m.SubMatches(0)
            ElseIf Not Treffer(reGLN, s) Is Nothing Then
                Feld("f_LGLN").Value = "'" & Treffer(reGLN, s).SubMatches(0)
            ElseIf Not Treffer(reGLNLeer, s) Is Nothing Then
                ' "ILN:" ohne Nummer
            ElseIf Not Treffer(rePLZ, s) Is Nothing Then
                Set m = Treffer(rePLZ, s)
                Feld("f_LPLZ").Value = "'" & m.SubMatches(1) & m.SubMatches(2)
                Feld("f_LOrt").Value = Trim$(m.SubMatches(3))
            ElseIf strPos > 0 And pos < strPos - 5 Then
                name = name & " " & s          ' linke Spalte: Fortsetzung des Namens
            ElseIf Len(Feld("f_LOrt").Value) = 0 Then
                Feld("f_LOrt").Value = s
            End If
        Next k
    Next j
    Feld("f_LName").Value = name
    Protokoll "Info", "Lieferort übernommen: " & Feld("f_LName").Value & ", " & Feld("f_LZeile2").Value & ", " & _
                      Trim$(Feld("f_LPLZ").Value & " " & Feld("f_LOrt").Value) & _
                      IIf(Len(Feld("f_LPLZ").Value) = 0, " (ohne PLZ, steht nicht auf der Rechnung)", "")
End Sub

' Folgezeile an die Bezeichnung der zuletzt angehängten Position anhängen
Private Sub BezeichnungErgaenzen(ByVal zusatz As String)
    Dim ws As Worksheet, z As Long
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    z = LetzteZeile(ws, SP_TYP)
    If z < 2 Then Exit Sub
    ws.Cells(z, SP_BEZ).Value = ws.Cells(z, SP_BEZ).Value & ", " & zusatz
End Sub

' Warenwert laut Rechnung anpassen, wenn die Rechnung Nachlässe oder Zuschläge
' nach der Zeile WARENWERT ohne eigene Zwischensumme ausweist
Private Sub WarenwertAendern(ByVal delta As Currency)
    If Len(CStr(Feld("f_PDF_Warenwert").Value)) = 0 Then Exit Sub
    Feld("f_PDF_Warenwert").Value = CCur(Feld("f_PDF_Warenwert").Value) + delta
End Sub

' Betrag eines Nachlasses oder Zuschlags auf Belegebene mit Vorzeichen (negativ = Nachlass).
' Nachlass: Typ "Nachlass" (BG-20). Positiv (z. B. zurückgerechnete Vergütung auf einer
' Minus-Rechnung, RE 2623455): als Position (Einheit pauschal), da die E-Rechnung einen
' Abschlag nur mit positivem Betrag kennt.
Private Sub BelegAbschlag(ByVal bez As String, ByVal wert As Currency)
    If wert < 0 Then
        PositionAnhaengen "Nachlass", "", bez, 1, "", -wert, wert, ""
        Protokoll "Info", bez & " als Nachlass auf Belegebene übernommen: " & Format$(wert, "#,##0.00")
    Else
        PositionAnhaengen "Ware", "", bez, 1, "LS", wert, wert, ""
        Protokoll "Info", bez & " als Position übernommen (erhöht den Betrag): " & Format$(wert, "#,##0.00")
    End If
End Sub

' "Vergütung Flaschenbier 6,83000 hl 9,90 67,62-" bzw. "... 15 Ka 0,35 5,25-" als
' Nachlass auf Belegebene. nachWarenwert: steht unter WARENWERT, mindert ihn also noch;
' unter einer Position ist sie im WARENWERT schon abgezogen.
Private Sub VerguetungAnhaengen(ByVal m As Object, ByVal nachWarenwert As Boolean)
    Dim menge As Currency, satz As Currency, wert As Currency, bez As String
    menge = ZahlDE(m.SubMatches(1))
    satz = ZahlDE(m.SubMatches(3))
    wert = ZahlDE(m.SubMatches(4))
    bez = Trim$(m.SubMatches(0)) & " " & m.SubMatches(1) & " " & m.SubMatches(2) & " x " & m.SubMatches(3) & " EUR"
    BelegAbschlag bez, wert
    If nachWarenwert Then WarenwertAendern wert
    If Abs(RundenKfm(menge * satz)) <> Abs(wert) Then
        Protokoll "Warnung", bez & ": berechnet " & Format$(Abs(RundenKfm(menge * satz)), "#,##0.00") & _
                             ", laut Rechnung " & m.SubMatches(4) & "."
    End If
End Sub

' "Skonto 342,78 EU 3,00 10,28-" (auch mit Vorzeichen an der Basis): Nachlass, mindert den Warenwert
Private Sub SkontoAnhaengen(ByVal m As Object)
    Dim basis As Currency, prozent As Currency, wert As Currency, bez As String
    basis = ZahlDE(m.SubMatches(2))
    prozent = ZahlDE(m.SubMatches(3))
    wert = ZahlDE(m.SubMatches(4))
    bez = Trim$(m.SubMatches(0)) & " " & m.SubMatches(3) & " % auf " & m.SubMatches(2) & " EUR"
    If Len(Trim$(m.SubMatches(1) & "")) > 0 Then bez = bez & " (" & Trim$(m.SubMatches(1)) & ")"
    If Len(Feld("f_PDF_Warenwert").Value) > 0 Then
        ' Basis auch = Summe der Warenpositionen ohne Auf-/Abschläge (Spool 261201 RE 2606989:
        ' "Aufschlag RR" zählt nicht zur Skonto-Basis, ab 1.37.1)
        If basis <> CCur(Feld("f_PDF_Warenwert").Value) And basis <> mWarenwertZeile And basis <> PositionenSumme("Ware") Then
            Protokoll "Warnung", bez & ": Basis weicht vom Warenwert " & Format$(Feld("f_PDF_Warenwert").Value, "#,##0.00") & " ab."
        End If
    End If
    If RundenKfm(Abs(basis) * prozent / 100) <> Abs(wert) Then
        Protokoll "Warnung", bez & ": berechnet " & Format$(RundenKfm(Abs(basis) * prozent / 100), "#,##0.00") & _
                             ", laut Rechnung " & m.SubMatches(4) & "."
    End If
    BelegAbschlag bez, wert
    WarenwertAendern wert
End Sub

' CO2-Mietabrechnung: je Flasche eine Position (Tage x Satz), zählt zum Warenwert
Private Sub CO2Anhaengen(ByVal m As Object)
    Dim bez As String
    bez = "CO2-Miete Flasche " & m.SubMatches(0) & ", " & m.SubMatches(3) & "-" & m.SubMatches(4)
    PositionAnhaengen "Ware", "", bez, CDbl(m.SubMatches(5)), "DAY", ZahlDE(m.SubMatches(6)), _
                      ZahlDE(m.SubMatches(7)), "geliefert " & m.SubMatches(1) & _
                      IIf(Len(m.SubMatches(2) & "") > 0, ", zurück " & m.SubMatches(2), "")
    WarenwertAendern ZahlDE(m.SubMatches(7))
    Protokoll "Info", bez & " als Position übernommen: " & m.SubMatches(5) & " Tage x " & m.SubMatches(6) & " = " & m.SubMatches(7)
End Sub

Private Sub EmpfaengerSetzen(links As Collection, rePLZ As Object)
    ' Erwartet: Name (1-n Zeilen), Straße, "PLZ Ort"
    Dim k As Long, j As Long, name As String, m As Object, reOT As Object, zusatz As String
    Dim reVatZeile As Object, reLandName As Object, ort As String, reMitgl As Object
    Dim reAdr As Object, rePLZ4 As Object
    ' Gleiche Zeilen direkt hintereinander nur einmal ("Abteilung Streckenfaktura"
    ' doppelt bei EDEKA, RE 2603569)
    For k = links.Count To 2 Step -1
        If StrComp(links(k), links(k - 1), vbTextCompare) = 0 Then links.Remove k
    Next k
    For k = 1 To links.Count
        If Not Treffer(rePLZ, links(k)) Is Nothing Then Exit For
    Next k
    Set reAdr = rePLZ
    If k > links.Count Then
        ' Vierstellige alte PLZ (vor 1993) aus dem BSI-Kundenstamm: "3502 Melsungen"
        ' (Saalfeld RE 2627539, Kunde 32131). Nur die letzte Anschriftszeile, gleiche
        ' Gruppen wie rePLZ (0 Kennzeichen leer, 1 PLZ, 2 leer, 3 Ort), ab 1.64.19
        Set rePLZ4 = NeuesRegex("^()(\d{4})()\s+([^\d\s].*)$")
        If links.Count >= 3 Then
            If Not Treffer(rePLZ4, links(links.Count)) Is Nothing Then
                k = links.Count
                Set reAdr = rePLZ4
            End If
        End If
    End If
    If k > links.Count Or k < 3 Then
        If links.Count > 0 Then
            If InStr(1, links(1), "Barverkauf", vbTextCompare) > 0 Then
                Protokoll "Info", "Barverkauf ohne Anschrift des Käufers. Für eine E-Rechnung Name, Straße, PLZ und Ort " & _
                    "im Blatt 'Rechnung' eintragen. Kleinbetragsrechnungen bis 250 EUR brutto (§ 34a UStDV) und " & _
                    "Rechnungen an Privatkunden müssen keine E-Rechnung sein."
                Exit Sub
            End If
        End If
        Protokoll "Fehler", "Anschrift des Rechnungsempfängers nicht erkannt."
        Exit Sub
    End If
    ' Zeilen zwischen Name und Straße: Ortsteil ("OT Groß Kienitz") ist Adresszusatz
    ' (BT-51), kein Teil der Firmierung; alles andere gehört zum Namen
    Set reOT = NeuesRegex("^(OT|Ortsteil)\s+\S")
    ' USt-IdNr. als eigene Zeile im Namen: "P.IVA IT00404990681" (RE 2615039)
    ' Mitgliedsnummer einer Einkaufskooperation als eigene Zeile: "Mitgl. Nr: 270 0040"
    ' (G5-ZR-Nummer, RE 2604311) -> ZR-Nummer, nicht in den Namen
    Set reMitgl = NeuesRegex("^[Mm]itgl(?:ieds)?\.?\s*-?\s*[Nn]r\.?\s*:?\s*(\d[\d ]*\d)$")
    Set reVatZeile = NeuesRegex("^(?:P\.?\s*IVA|USt-?\s*Id(?:\.?\s*-?\s*Nr)?\.?|VAT(?:\s*(?:Reg\.?\s*)?No\.?)?|TVA|BTW|NIF|CIF)\s*:?\s*([A-Z]{2}[\w .-]*\w)$")
    For j = 1 To k - 2
        Set m = Treffer(reVatZeile, links(j))
        If j > 1 And Not m Is Nothing Then
            Feld("f_KUstId").Value = "'" & UStIdBereinigt(m.SubMatches(0))
            Protokoll "Info", "USt-IdNr. des Empfängers aus der Anschrift übernommen, nicht in den Namen: " & UStIdBereinigt(m.SubMatches(0))
        ElseIf j > 1 And Not Treffer(reMitgl, links(j)) Is Nothing Then
            ZRNummerRechnung = Replace(Treffer(reMitgl, links(j)).SubMatches(0), " ", "")
            Protokoll "Info", "Mitgliedsnummer " & ZRNummerRechnung & " aus der Anschrift gelesen (ZR-Nummer), nicht in den Namen."
        ElseIf j > 1 And Not Treffer(reOT, links(j)) Is Nothing Then
            zusatz = zusatz & IIf(Len(zusatz) > 0, ", ", "") & links(j)
        Else
            name = name & IIf(Len(name) > 0, " ", "") & links(j)
        End If
    Next j
    If Len(zusatz) > 0 And NameVorhanden("f_KZusatz") Then
        Feld("f_KZusatz").Value = zusatz
        Protokoll "Info", "Ortsteil als Adresszusatz übernommen, nicht in den Namen: " & zusatz
    ElseIf Len(zusatz) > 0 Then
        name = name & " " & zusatz              ' ältere Mappe ohne Feld f_KZusatz
    End If
    Set m = Treffer(reAdr, links(k))
    If Not reAdr Is rePLZ Then
        Protokoll "Warnung", "PLZ '" & m.SubMatches(1) & "' des Rechnungsempfängers hat nur 4 Stellen (alte Postleitzahl " & _
            "vor 1993?). Die Anschrift wurde so übernommen, wie sie auf der Rechnung steht. Bitte die Anschrift im " & _
            "BSI-Kundenstamm korrigieren und für diese Rechnung im Blatt 'Rechnung' die richtige PLZ eintragen."
    End If
    Feld("f_KName").Value = name
    Feld("f_KStrasse").Value = links(k - 1)
    Feld("f_KPLZ").Value = "'" & m.SubMatches(1) & m.SubMatches(2)
    ort = Trim$(Replace(m.SubMatches(3), "(Deutschland)", ""))   ' "22305 Hamburg (Deutschland)"
    If Len(m.SubMatches(0) & "") > 0 Then Feld("f_KLand").Value = LandAusKennzeichen(m.SubMatches(0))
    ' Land als Name hinter dem Ort: "65026 Popoli (PE) - Italy" (RE 2615039)
    Set reLandName = NeuesRegex("^(.+?)\s*[-,]\s*([^\s\d,()-]+)$")
    Set m = Treffer(reLandName, ort)
    If Not m Is Nothing Then
        If Len(LandAusName(m.SubMatches(1))) > 0 Then
            Feld("f_KLand").Value = LandAusName(m.SubMatches(1))
            Protokoll "Info", "Land des Empfängers aus der Anschrift: " & Feld("f_KLand").Value
            ort = m.SubMatches(0)
        End If
    End If
    Feld("f_KOrt").Value = ort
End Sub

' Altes Länderkennzeichen vor der PLZ ("I-", "A-", "CH-") -> ISO-Code
Private Function LandAusName(ByVal n As String) As String
    Select Case LCase$(Trim$(n))
        Case "italy", "italien", "italia": LandAusName = "IT"
        Case "austria", "österreich", "oesterreich": LandAusName = "AT"
        Case "france", "frankreich": LandAusName = "FR"
        Case "belgium", "belgien", "belgique": LandAusName = "BE"
        Case "netherlands", "niederlande", "nederland", "holland": LandAusName = "NL"
        Case "luxembourg", "luxemburg": LandAusName = "LU"
        Case "poland", "polen", "polska": LandAusName = "PL"
        Case "tschechien", "czechia": LandAusName = "CZ"
        Case "denmark", "dänemark", "danmark": LandAusName = "DK"
        Case "spain", "spanien", "españa", "espana": LandAusName = "ES"
        Case "sweden", "schweden", "sverige": LandAusName = "SE"
        Case "hungary", "ungarn": LandAusName = "HU"
        Case "slovenia", "slowenien": LandAusName = "SI"
        Case "slovakia", "slowakei": LandAusName = "SK"
        Case "croatia", "kroatien": LandAusName = "HR"
        Case "switzerland", "schweiz", "suisse", "svizzera": LandAusName = "CH"
        Case "germany", "deutschland": LandAusName = "DE"
    End Select
End Function

Private Function LandAusKennzeichen(ByVal k As String) As String
    Select Case UCase$(Trim$(k))
        Case "D": LandAusKennzeichen = "DE"
        Case "A": LandAusKennzeichen = "AT"
        Case "I": LandAusKennzeichen = "IT"
        Case "F": LandAusKennzeichen = "FR"
        Case "B": LandAusKennzeichen = "BE"
        Case "L": LandAusKennzeichen = "LU"
        Case "S": LandAusKennzeichen = "SE"
        Case "E": LandAusKennzeichen = "ES"
        Case "P": LandAusKennzeichen = "PT"
        Case "H": LandAusKennzeichen = "HU"
        Case "FL": LandAusKennzeichen = "LI"
        Case "SLO": LandAusKennzeichen = "SI"
        Case Else: LandAusKennzeichen = UCase$(Trim$(k))     ' CH, NL, DK, CZ, PL ...
    End Select
    Protokoll "Info", "Land des Empfängers aus der Anschrift: " & LandAusKennzeichen
End Function

'==============================================================================
' Tabellen-Layout der BSI-Rechnung (RE 2604269): Tabellenkopf
' "Pos. ArtNr. Bezeichnung Ka/Fa Hl./Fl. Preis Betrag zzgl. MwSt.", Beträge mit €,
' Bezeichnungen über mehrere Zeilen, Summenblock "Summe / Warenwert", "Pfand",
' "Rundungsdifferenz MwSt.", "Summe 19% MwSt.", "RECHNUNGSBETRAG".
' Mit pdftotext -layout verschiebt Xpdf den Summenblock (Beträge neben falschen
' Bezeichnungen). Deshalb liest PDF2E dieses Layout mit pdftotext -raw: Jede
' Angabe steht dort in einer eigenen Zeile in der Reihenfolge der PDF.
' Mit tests/parser_test.py (parse_tabelle) abgleichen.
'==============================================================================

' Erkennung in der -layout-Ausgabe am Tabellenkopf (das alte Layout hat "ARTNR BEZEICHNUNG")
Public Function IstBSITabelle(ByVal text As String) As Boolean
    IstBSITabelle = Not Treffer(NeuesRegex("(^|\n)\s*Pos\.\s+ArtNr\.\s+Bezeichnung"), text) Is Nothing
End Function

Public Sub ParseBSITabelle(ByVal text As String)
    Dim roh() As String, z() As String, n As Long, i As Long, kopf As Long
    Dim l As String, m As Object, eur As String, betragT As String
    Dim reKopf As Object, reKopfzeile As Object, rePosStart As Object, reWare As Object, reLeergut As Object
    Dim reWW As Object, rePfand As Object, reSteuer As Object, reRundung As Object, reRB As Object
    Dim reGLN As Object, reZiffer As Object, reNurZahl As Object, rePLZ As Object, reTelefon As Object
    Dim reILN As Object, reMail As Object, reIG As Object, reUStId As Object
    Dim links As New Collection, steuerSaetze As New Collection
    Dim posErwartet As Long, imSummenteil As Boolean, sammler As Long, puf As String, posNr As String, artNr As String
    Dim anzahlLS As Long, lsListe As String, rueckgaben As String
    Dim mwstSumme As Currency, pfand As Currency, warenwert As Currency, hatWW As Boolean, hatPfand As Boolean
    Dim igLieferung As Boolean, s As String

    eur = ChrW(&H20AC)
    betragT = "(-?[\d.]*\d,\d{2}-?)\s*" & eur
    Set reKopf = NeuesRegex("(\d+)\s+(\d{5,})\s+(\d{1,2}\.\d{1,2}\.\d{4})\s*$")
    Set reKopfzeile = NeuesRegex("^Pos\.\s+ArtNr\.\s+Bezeichnung")
    ' Beginn einer Position: "1 1", "4 100 Palette(n) 1 0"
    Set rePosStart = NeuesRegex("^(\d+)\s+(\d+)(?:\s+(.*))?$")
    ' Ware: Bezeichnung, Ka/Fa, Hl./Fl. (bis zu zwei Werte), Preis €, Betrag €, MwSt €
    Set reWare = NeuesRegex("^(.+?)\s+(-?\d+-?)\s+(?:([\d.,]+)\s+)?(?:([\d.,]+)\s+)?(-?[\d.,]+-?)\s*" & eur & _
                            "\s+" & betragT & "\s+" & betragT & "$")
    Set reLeergut = NeuesRegex("^Leergutr" & ChrW(252) & "ckgabe:\s*(.*?)\s+(-?\d+-?)(?:\s+(-?\d+-?))?$")
    Set reWW = NeuesRegex("^Summen?\s*/\s*Warenwert\b.*?" & betragT & "\s+" & betragT & "$")
    Set rePfand = NeuesRegex("^Pfand\s+" & betragT & "(?:\s+" & betragT & ")?$")
    Set reSteuer = NeuesRegex("^Summe\s+(\d+(?:,\d+)?)\s*%\s*MwSt\.?\s+" & betragT & "$")
    Set reRundung = NeuesRegex("^Rundungsdifferenz\s+MwSt\.?\s+" & betragT & "$")
    Set reRB = NeuesRegex("^RECHNUNGSBETRAG\s+" & betragT & "$")
    ' GLN des Rechnungsempfängers in eigener Zeile: "GLN: 43 88 096 00000 2"
    Set reGLN = NeuesRegex("^(?:RE-)?GLN:?\s*(\d[\d ]{11,}\d)$")
    Set reZiffer = NeuesRegex("^\d")
    Set reNurZahl = NeuesRegex("^\d+$")
    Set rePLZ = NeuesRegex("^(?:([A-Z]{1,3})\s*-\s*(\d{4,5})|(\d{5}))\s+(.+)$")
    Set reTelefon = NeuesRegex("^(?:Tel\.?:?\s*)?\+?\d[\d \-/()]{5,}\d$")
    Set reILN = NeuesRegex("(?:ILN|GLN):\s*(\d{13})")
    Set reMail = NeuesRegex("([\w.+-]+@[\w-]+(?:\.[\w-]+)+)")
    Set reIG = NeuesRegex("[Ss]teuerfreie\s+(?:innergemeinschaftliche\s+)?Lieferung")
    Set reUStId = NeuesRegex("^\s*U[Ss][Tt]\s*-?\s*ID(?:\s*-?\s*Nr\.?)?\s*:?\s+([A-Za-z]{2}[\w .-]*\w)\s*$")

    ' Zeilen ohne Leerzeilen und ohne Wasserzeichen (einzelne Zeichen wie "T", "*"; Ziffern bleiben)
    text = Replace(Replace(text, vbCr, ""), Chr$(12), vbLf)
    roh = Split(text, vbLf)
    ReDim z(0 To UBound(roh) + 1)
    n = 0
    For i = 0 To UBound(roh)
        l = Trim$(roh(i))
        If Len(l) > 1 Or l Like "#" Then z(n) = l: n = n + 1
    Next i
    z(n) = ""                                         ' Ende-Markierung für den Blick auf die Folgezeile
    kopf = -1
    For i = 0 To n - 1
        If Not Treffer(reKopfzeile, z(i)) Is Nothing Then kopf = i: Exit For
    Next i
    If kopf < 0 Then
        Protokoll "Fehler", "Tabellenkopf 'Pos. ArtNr. Bezeichnung' nicht gefunden."
        Exit Sub
    End If

    ' ---- Kopf und Rechnungsempfänger (vor dem Tabellenkopf) ----
    For i = 0 To kopf - 1
        l = z(i)
        Set m = Treffer(reKopf, l)
        If Not m Is Nothing Then
            If Len(Feld("f_RechNr").Value) = 0 Then
                Feld("f_KundenNr").Value = m.SubMatches(0)
                Feld("f_RechNr").Value = m.SubMatches(1)
                Feld("f_RechDatum").Value = DatumDE(m.SubMatches(2))
            End If
        ElseIf Replace(l, " ", "") = "RECHNUNG" Or InStr(l, "Kunden-Nr.") > 0 Then
            ' Überschriften
        Else
            Set m = Treffer(reGLN, l)
            If Not m Is Nothing Then
                ' "REWE MARKT GmbH Zweig NL. Süd RE-" + "GLN: 43 88 096 00000 2": RE- gehört zur GLN
                Feld("f_KGLN").Value = "'" & Replace(m.SubMatches(0), " ", "")
                If links.Count > 0 Then
                    s = links(links.Count)
                    If Right$(s, 4) = " RE-" Then
                        links.Remove links.Count
                        links.Add RTrim$(Left$(s, Len(s) - 4))
                    End If
                End If
                Protokoll "Info", "GLN des Rechnungsempfängers aus der Rechnung übernommen: " & Replace(m.SubMatches(0), " ", "")
            ElseIf Not Treffer(reTelefon, l) Is Nothing Then
                Protokoll "Info", "Telefonnummer im Anschriftenblock nicht als Name übernommen: " & l
            ElseIf LCase$(Left$(l, 4)) <> "per " Then
                links.Add l
            End If
        End If
    Next i
    EmpfaengerSetzen links, rePLZ

    ' ---- Tabelle und Summenblock ----
    ' Der Tabellenkopf endet mit "zzgl. MwSt."
    i = kopf
    Do While i < n
        If InStr(z(i), "MwSt") > 0 Then Exit Do
        i = i + 1
    Loop
    i = i + 1
    posErwartet = 1
    ' sammler: 0 nichts, 1 Lieferschein, 2 Lieferort ("Wir lieferten an:"), 3 Position
    Do While i < n
        l = z(i)
        If Not imSummenteil Then
            Set m = Treffer(rePosStart, l)
            If Not m Is Nothing Then
                If CLng(m.SubMatches(0)) <> posErwartet Then
                    Set m = Nothing
                ElseIf Len(m.SubMatches(2) & "") = 0 And Not Treffer(reZiffer, z(i + 1)) Is Nothing Then
                    Set m = Nothing                   ' Mengenzeile ("25 500"), keine neue Position
                End If
            End If
            If Not m Is Nothing Then
                TabelleAbschliessen sammler, puf, posNr, artNr, reWare, reLeergut, rueckgaben, anzahlLS, lsListe
                sammler = 3
                posNr = m.SubMatches(0)
                artNr = m.SubMatches(1)
                puf = m.SubMatches(2) & ""
                posErwartet = posErwartet + 1
                GoTo weiter
            End If
            If Not Treffer(reNurZahl, l) Is Nothing And Left$(z(i + 1), 12) = "geliefert am" Then
                TabelleAbschliessen sammler, puf, posNr, artNr, reWare, reLeergut, rueckgaben, anzahlLS, lsListe
                sammler = 1
                puf = l
                GoTo weiter
            End If
            If Left$(l, 17) = "Wir lieferten an:" Then
                TabelleAbschliessen sammler, puf, posNr, artNr, reWare, reLeergut, rueckgaben, anzahlLS, lsListe
                sammler = 2
                puf = Trim$(Mid$(l, 18))
                GoTo weiter
            End If
            If Not Treffer(reWW, l) Is Nothing Then
                TabelleAbschliessen sammler, puf, posNr, artNr, reWare, reLeergut, rueckgaben, anzahlLS, lsListe
                imSummenteil = True
            ElseIf sammler <> 0 Then
                puf = Trim$(puf & " " & l)
                GoTo weiter
            End If
        End If

        ' Summenblock und Zusatzangaben
        Set m = Treffer(reWW, l)
        If Not m Is Nothing Then
            ' steht in der Tabelle und im Summenblock
            If hatWW And ZahlDE(m.SubMatches(0)) <> warenwert Then
                Protokoll "Warnung", "Warenwert in Tabelle und Summenblock verschieden: " & l
            End If
            warenwert = ZahlDE(m.SubMatches(0))
            hatWW = True
            GoTo weiter
        End If
        Set m = Treffer(rePfand, l)
        If Not m Is Nothing Then pfand = ZahlDE(m.SubMatches(0)): hatPfand = True: GoTo weiter
        Set m = Treffer(reSteuer, l)
        If Not m Is Nothing Then
            steuerSaetze.Add CDbl(ZahlDE(m.SubMatches(0)))
            mwstSumme = mwstSumme + ZahlDE(m.SubMatches(1))
            GoTo weiter
        End If
        Set m = Treffer(reRundung, l)
        If Not m Is Nothing Then
            Protokoll "Info", "Rundungsdifferenz MwSt. laut Rechnung " & m.SubMatches(0) & " (in der MwSt-Summe enthalten)."
            GoTo weiter
        End If
        Set m = Treffer(reRB, l)
        If Not m Is Nothing Then Feld("f_PDF_Brutto").Value = ZahlDE(m.SubMatches(0)): GoTo weiter
        If Left$(l, 11) = "Betrag zzgl" Then GoTo weiter
        If Not Treffer(reIG, l) Is Nothing Then
            igLieferung = True
            Protokoll "Info", "Steuerfreie innergemeinschaftliche Lieferung: USt-Kategorie K, 0 %, Befreiungsgrund VATEX-EU-IC."
            GoTo weiter
        End If
        Set m = Treffer(reUStId, l)
        If Not m Is Nothing Then
            Feld("f_KUstId").Value = "'" & UStIdBereinigt(m.SubMatches(0))
            Protokoll "Info", "USt-IdNr. des Empfängers aus der Rechnung übernommen: " & UStIdBereinigt(m.SubMatches(0))
            GoTo weiter
        End If
        Set m = Treffer(reILN, l)
        If Not m Is Nothing Then
            If Len(Feld("f_LGLN").Value) = 0 Then
                Feld("f_LGLN").Value = "'" & m.SubMatches(0)
            ElseIf Feld("f_LGLN").Value <> m.SubMatches(0) Then
                Protokoll "Warnung", "Abweichende GLN im Text: " & l
            End If
            GoTo weiter
        End If
        Set m = Treffer(reMail, l)
        If Not m Is Nothing Then Feld("f_KEmail").Value = m.SubMatches(0): GoTo weiter
        Protokoll "Info", "Nicht übernommen: " & l
weiter:
        i = i + 1
    Loop
    TabelleAbschliessen sammler, puf, posNr, artNr, reWare, reLeergut, rueckgaben, anzahlLS, lsListe

    If anzahlLS = 0 Then Protokoll "Warnung", "Lieferschein (geliefert am … Nr:) nicht erkannt."
    LieferscheineMerken anzahlLS, lsListe

    ' Pfand: Dieses Layout hat kein Leergut-Konto mit Pfandsätzen, nur den Saldo.
    ' Er wird als eine Pfand-Position übernommen (Preis positiv, Menge -1 bei Gutschrift).
    If hatPfand And pfand <> 0 Then
        PositionAnhaengen "Pfand", "", "Pfand (Saldo laut Rechnung)", Sgn(pfand), Einstellung("Einheit Pfand"), Abs(pfand), pfand, ""
    End If
    If hatPfand Or Len(rueckgaben) > 0 Then
        Protokoll "Info", "Pfand als Saldo laut Rechnung übernommen (" & Format$(pfand, "#,##0.00") & _
                          " EUR), das Layout enthält kein Leergut-Konto mit Lieferung und Rücknahme je Pfandartikel." & _
                          IIf(Len(rueckgaben) > 0, " Leergutrückgabe laut Rechnung: " & rueckgaben & ".", "")
    End If

    If hatWW Then Feld("f_PDF_Warenwert").Value = warenwert
    Feld("f_PDF_Pfand").Value = pfand
    If hatWW Then Feld("f_PDF_Netto").Value = warenwert + pfand
    Feld("f_PDF_MwSt").Value = mwstSumme
    SteuernAbschliessen igLieferung, steuerSaetze, mwstSumme, False
End Sub

' Gesammelten Block des Tabellen-Layouts auswerten (siehe ParseBSITabelle)
Private Sub TabelleAbschliessen(ByRef sammler As Long, ByRef puf As String, ByVal posNr As String, ByVal artNr As String, _
                                ByVal reWare As Object, ByVal reLeergut As Object, ByRef rueckgaben As String, _
                                ByRef anzahlLS As Long, ByRef lsListe As String)
    Dim m As Object, menge As Double, betrag As Currency
    Select Case sammler
        Case 1: TabelleLieferschein puf, anzahlLS, lsListe
        Case 2: TabelleLieferort puf
        Case 3
            Set m = Treffer(reLeergut, puf)
            If Not m Is Nothing Then
                ' Rückgabe ohne Betrag; das Pfand steht nur als Saldo im Summenblock
                rueckgaben = rueckgaben & IIf(Len(rueckgaben) > 0, ", ", "") & m.SubMatches(1) & " x " & Trim$(m.SubMatches(0)) & " (" & artNr & ")"
            Else
                Set m = Treffer(reWare, puf)
                If m Is Nothing Then
                    Protokoll "Info", "Nicht übernommen: Pos. " & posNr & " " & artNr & " " & puf
                Else
                    menge = CDbl(ZahlDE(m.SubMatches(1)))
                    betrag = ZahlDE(m.SubMatches(5))
                    If betrag < 0 And menge > 0 Then menge = -menge     ' Rückware
                    If betrag > 0 And menge < 0 Then menge = RueckwareMinus(menge, m.SubMatches(0))
                    PositionAnhaengen "Ware", artNr, Trim$(m.SubMatches(0)), menge, _
                        Einstellung("Einheit Ware"), ZahlDE(m.SubMatches(4)), betrag, m.SubMatches(2) & ""
                End If
            End If
    End Select
    sammler = 0
    puf = ""
End Sub

' "150425 geliefert am Nr: 25.11.2026 5392": Datum und Lieferscheinnummer (letzte Zahl)
Private Sub TabelleLieferschein(ByVal block As String, ByRef anzahlLS As Long, ByRef lsListe As String)
    Dim m As Object, t() As String, k As Long, nr As String, zahlen As Long
    Set m = Treffer(NeuesRegex("\d{1,2}\.\d{1,2}\.\d{4}"), block)
    t = Split(block, " ")
    For k = 0 To UBound(t)
        If Len(t(k)) > 0 And Not t(k) Like "*[!0-9]*" Then nr = t(k): zahlen = zahlen + 1
    Next k
    If m Is Nothing Or zahlen < 2 Then
        Protokoll "Warnung", "Lieferschein nicht erkannt: " & block
        Exit Sub
    End If
    anzahlLS = anzahlLS + 1
    lsListe = lsListe & IIf(anzahlLS > 1, "; ", "") & nr & " vom " & m.Value
    If anzahlLS = 1 Then
        Feld("f_LSNr").Value = nr
        Feld("f_LSDatum").Value = DatumDE(m.Value)
    End If
End Sub

' "REWE Dominic Mayer oHG - Nr. 46653518 GLN. 4388096535184, Oberes Tor 7, 91320 Ebermannstadt"
' Gruppen: 0 Name, 1 Marktnummer, 2 GLN, 3 Straße, 4 Länderkennzeichen, 5 PLZ, 6 Ort
Private Sub TabelleLieferort(ByVal s As String)
    Dim m As Object
    Set m = Treffer(NeuesRegex("^(.+?)(?:\s+-\s+Nr\.?:?\s*(\d[\d ]*\d))?\s+GLN\.?:?\s*(\d{13})\s*,\s*(.+?)\s*,\s*" & _
                               "(?:([A-Z]{1,3})\s*-\s*)?(\d{4,5})\s+(.+)$"), s)
    If m Is Nothing Then
        ' ohne GLN: "Name, Straße, PLZ Ort"
        Set m = Treffer(NeuesRegex("^(.+?)\s*,\s*(.+?)\s*,\s*(?:([A-Z]{1,3})\s*-\s*)?(\d{4,5})\s+(.+)$"), s)
        If m Is Nothing Then
            Feld("f_LName").Value = s
            Protokoll "Warnung", "Lieferort nicht in Name, Straße, PLZ und Ort zerlegt: " & s
            Exit Sub
        End If
        Feld("f_LName").Value = m.SubMatches(0)
        Feld("f_LZeile2").Value = m.SubMatches(1)
        Feld("f_LPLZ").Value = "'" & m.SubMatches(3)
        Feld("f_LOrt").Value = Trim$(m.SubMatches(4))
        If Len(m.SubMatches(2) & "") > 0 Then Feld("f_LLand").Value = LandAusKennzeichen(m.SubMatches(2))
        Exit Sub
    End If
    Feld("f_LName").Value = m.SubMatches(0)
    If Len(m.SubMatches(1) & "") > 0 Then Feld("f_Marktnr").Value = "'" & Replace(m.SubMatches(1), " ", "")
    Feld("f_LGLN").Value = "'" & m.SubMatches(2)
    Feld("f_LZeile2").Value = m.SubMatches(3)
    Feld("f_LPLZ").Value = "'" & m.SubMatches(5)
    Feld("f_LOrt").Value = Trim$(m.SubMatches(6))
    If Len(m.SubMatches(4) & "") > 0 Then Feld("f_LLand").Value = LandAusKennzeichen(m.SubMatches(4))
End Sub

' Hinweis auf Entgeltminderungen von der Rechnung (ab PDF2E 1.36.0 / TXT2E 1.6.0,
' Gessner 07.12.2026): "Es bestehen Vereinbarungen, aus denen sich nachträglich
' Minderungen des Entgelts ergeben können." bzw. "Bezüglich der Entgeltminderung
' verweisen wir auf die aktuellen Zahlungs-und Konditionsvereinbarungen." Der Satz
' steht über zwei Zeilen; er endet am Punkt (höchstens 3 Zeilen). Ergebnis im Feld
' f_Hinweis, in der E-Rechnung als Freitext mit Code AAK (BT-21/BT-22).
Public Sub EntgeltHinweisLesen(ByVal text As String)
    Dim z() As String, i As Long, j As Long, h As String
    If Not NameVorhanden("f_Hinweis") Then Exit Sub
    z = Split(Replace(text, vbCr, ""), vbLf)
    For i = 0 To UBound(z)
        h = OhneDoppelLeer(z(i))
        If InStr(1, h, "Es bestehen Vereinbarungen", vbTextCompare) > 0 Or _
           InStr(1, h, "Bez" & ChrW(252) & "glich der Entgeltminderung", vbTextCompare) > 0 Then
            j = i
            Do While Right$(h, 1) <> "." And j < i + 2 And j < UBound(z)
                j = j + 1
                h = h & " " & OhneDoppelLeer(z(j))
            Loop
            Feld("f_Hinweis").Value = Trim$(h)
            Protokoll "Info", "Hinweis auf Entgeltminderungen übernommen (BT-22, Code AAK): " & Trim$(h)
            Exit Sub
        End If
    Next i
End Sub

Private Function OhneDoppelLeer(ByVal s As String) As String
    s = Trim$(Replace(s, vbTab, " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    OhneDoppelLeer = s
End Function

' Bestellnummer des Kunden ("Be.Nr.: 7100384616", Gessner 07.12.2026) -> f_BestellNr (BT-13)
Private Sub BestellNrSetzen(ByVal nr As String)
    If Not NameVorhanden("f_BestellNr") Then Exit Sub
    If Len(CStr(Feld("f_BestellNr").Value)) = 0 Then
        Feld("f_BestellNr").Value = "'" & nr
        Protokoll "Info", "Bestellnummer " & nr & " übernommen (BT-13)."
    ElseIf CStr(Feld("f_BestellNr").Value) <> nr Then
        Protokoll "Warnung", "Weitere Bestellnummer " & nr & " auf der Rechnung. In der E-Rechnung steht nur die erste (" & Feld("f_BestellNr").Value & ")."
    End If
End Sub

' Beleg ohne Betrag und ohne MwSt-Zeile (Gessner 07.12.2026: Kirmesbier gratis,
' Umtausch Festbier gegen Premium mit Summe 0,00): Summe der Positionen ist 0.
' Dann gilt der Standard-Steuersatz (Einstellung "MwSt-Satz Nullbeleg", leer = 19).
Private Function NullBeleg() As Boolean
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    If LetzteZeile(ws, SP_TYP) < 2 Then Exit Function
    If PositionenSumme("") <> 0 Then Exit Function
    If Len(CStr(Feld("f_PDF_Brutto").Value)) > 0 Then
        If CCur(Feld("f_PDF_Brutto").Value) <> 0 Then Exit Function
    End If
    NullBeleg = True
End Function

' Summe der Beträge im Blatt Positionen, nur Zeilen dieses Typs ("" = alle)
Private Function PositionenSumme(ByVal typ As String) As Currency
    Dim ws As Worksheet, z As Long, v As Variant
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    For z = 2 To LetzteZeile(ws, SP_TYP)
        If Len(typ) = 0 Or CStr(ws.Cells(z, SP_TYP).Value) = typ Then
            v = ws.Cells(z, SP_BETRAG).Value2
            If IsNumeric(v) And Not IsEmpty(v) Then PositionenSumme = PositionenSumme + CCur(v)
        End If
    Next z
End Function
