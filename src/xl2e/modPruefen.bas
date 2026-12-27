Attribute VB_Name = "modPruefen"
'==============================================================================
' Prüfung vor dem Erzeugen: Pflichtangaben und Summenabgleich mit der Quellrechnung
'==============================================================================
Option Explicit

' Grenze für Kleinbetragsrechnungen (§ 33 UStDV), EUR brutto
Public Const KLEINBETRAG_GRENZE As Currency = 250

Private mFehler As Long

Public Function RechnungPruefen() As Boolean
    Dim ws As Worksheet, z As Long, letzte As Long
    Dim ware As Currency, pfand As Currency, typ As String, erwartet As Currency
    Dim wareB As Currency, pfandB As Currency, brutto As Currency, toleranz As Currency, n As Long, ibanB As String

    Application.Calculate
    mFehler = 0
    Protokoll "Prüfung", "---- Prüfung gestartet ----"
    EmpfaengerNachtragen            ' z. B. USt-IdNr. erst nach dem Einlesen im Blatt Empfaenger eingetragen

    ' Pflichtangaben Rechnung
    Pflicht "f_RechNr", "Rechnungsnummer"
    Pflicht "f_RechDatum", "Rechnungsdatum"
    EingabenPruefen                 ' Datum, Rechnungsart, Zahlen: Tippfehler verständlich melden (ab 1.61.6)
    If OhneERechnung() Then
        ' Interner Beleg: keine weitere Prüfung (0,00-Belege ohne Positionen, Barverkauf-Tagesbeleg
        ' mit Teilmengen; ab 1.45.1, Frank-Test 15.12.2026)
        Protokoll "Info", "Kundennummer " & Feld("f_KundenNr").Value & " steht in der Einstellung 'Kundennummern ohne E-Rechnung' " & _
                          "(interner Beleg, z. B. Abfüllung, Haustrunk, Barverkauf-Tagesbeleg): keine E-Rechnung, keine E-Mail, keine weitere Prüfung."
        RechnungPruefen = (mFehler = 0)
        If mFehler > 0 Then
            Feld("f_Status").Value = mFehler & " Fehler - siehe Protokoll"
        Else
            Feld("f_Status").Value = "OK - keine E-Rechnung nötig (interner Beleg)"
        End If
        Protokoll "Prüfung", "---- Ergebnis: " & Feld("f_Status").Value & " ----"
        Exit Function
    ElseIf BelegOhneBetrag() Then
        ' Keine berechnete Position, Rechnungsbetrag 0,00 (Saalfeld RE 2600011: nur Rücknahme
        ' von Leihgeräten). Ohne Entgelt keine Rechnung im Sinne des UStG, also keine E-Rechnung (ab 1.61.11)
        Protokoll "Info", "Beleg ohne berechnete Positionen, Rechnungsbetrag 0,00 (z. B. nur Rücknahme von Leihgeräten): " & _
                          "keine E-Rechnung nötig, keine weitere Prüfung. 'E-Mail erstellen' verschickt auf Wunsch die Original-PDF."
        RechnungPruefen = (mFehler = 0)
        If mFehler > 0 Then
            Feld("f_Status").Value = mFehler & " Fehler - siehe Protokoll"
        Else
            Feld("f_Status").Value = "OK - keine E-Rechnung nötig (Beleg ohne Betrag)"
        End If
        Protokoll "Prüfung", "---- Ergebnis: " & Feld("f_Status").Value & " ----"
        Exit Function
    ElseIf KleinbetragOhneKaeufer() Then
        Protokoll "Info", "Kleinbetragsrechnung bis " & KLEINBETRAG_GRENZE & " EUR ohne Käufer (z. B. Barverkauf): keine E-Rechnung nötig " & _
                             "(§ 33, § 34a UStDV). 'E-Mail erstellen' verschickt die Original-PDF. Für eine E-Rechnung Name, PLZ und Ort " & _
                             "des Käufers eintragen und erneut prüfen."
    Else
        Pflicht "f_KName", "Name Rechnungsempfänger"
        Pflicht "f_KPLZ", "PLZ Rechnungsempfänger"
        Pflicht "f_KOrt", "Ort Rechnungsempfänger"
    End If
    Pflicht "f_Kondition", "Zahlungskondition"
    Pflicht "f_Konto", "Bankkonto"
    If IstLastschrift() Then
        If Not IsDate(Feld("f_Einzug").Value) Then Fehler "SEPA-Lastschrift: Einzugsdatum fehlt."
        If Len(GlaeubigerId()) = 0 Then
            Fehler "SEPA-Lastschrift: Gläubiger-ID fehlt. Die eigene Gläubiger-ID der Brauerei (Deutsche Bundesbank) " & _
                   "im Blatt 'Brauerei' in die Zeile 'Gläubiger-ID' eintragen."
        End If
    ElseIf KonditionLastschrift() Then
        ' Lastschrift laut Zahlungskondition, aber kein Mandat auf der Rechnung (ab 1.26.0).
        ' Steht die Lastschrift selbst im Rechnungstext, ist sie gewollt: nur Info (ab 1.31.1 / 1.20.1)
        If InStr(1, ZahlungstextRechnung, "Lastschrift", vbTextCompare) > 0 Then
            Protokoll "Info", "SEPA-Lastschrift laut Rechnung ('" & ZahlungstextRechnung & "'): Zahlungsart in der E-Rechnung 59, " & _
                              "ohne Bankkonto der Brauerei. Die Mandatsreferenz steht nicht auf der Rechnung."
        Else
            Protokoll "Warnung", "Zahlungskondition '" & Feld("f_Kondition").Value & "' ist eine Lastschrift: Zahlungsart in der " & _
                                 "E-Rechnung 59 (SEPA-Lastschrift), ohne Mandatsreferenz und ohne Bankkonto der Brauerei. " & _
                                 "Zahlt der Kunde per Überweisung, beim Empfänger eine andere Kondition hinterlegen."
        End If
        If Len(GlaeubigerId()) = 0 Then
            Protokoll "Warnung", "Gläubiger-ID fehlt (Blatt 'Brauerei', Zeile 'Gläubiger-ID'). Für die Lastschrift empfohlen (BT-90)."
        End If
    End If
    ' IBAN des Kunden (BT-91) aus dem Blatt Empfaenger: ohne sie fehlt in der E-Rechnung der Block
    ' Zahlungsanweisungen BG-16 mit Code 59 (Smart Tools; Mustang BR-DE-1). Ab XL2E 1.44.0 Warnung, ab 1.46.3 standardmäßig Info.
    If IstLastschrift() Or KonditionLastschrift() Then
        If Len(EmpfaengerKIBAN()) = 0 Then
            ' Einstellung "Kunden-IBAN bei Lastschrift": "Warnung" macht eine Warnung daraus,
            ' leer/fehlend/"Info" = Info (Frank 15.12.2026: einheitlich Info, E-Rechnung bleibt gültig).
            Protokoll IIf(LCase$(Trim$(EinstellungOderLeer("Kunden-IBAN bei Lastschrift"))) = "warnung", "Warnung", "Info"), _
                      "SEPA-Lastschrift: IBAN des Kunden fehlt (Blatt 'Empfaenger', Spalte 'Kunden-IBAN'). Ohne sie " & _
                                 "fehlt in der E-Rechnung die Zahlungsart Lastschrift (BG-16, Code 59); die Rechnung ist trotzdem gültig."
        ElseIf Not IbanGueltig(EmpfaengerKIBAN()) Then
            Fehler "Kunden-IBAN '" & EmpfaengerKIBAN() & "' im Blatt 'Empfaenger' ist ungültig (Prüfziffer oder Länge)."
        End If
    End If
    If Len(Feld("f_Konto").Value) > 0 And TabellenZeile("Bankkonten", CStr(Feld("f_Konto").Value)) = 0 Then
        Fehler "Bankkonto '" & Feld("f_Konto").Value & "' gibt es im Blatt 'Bankkonten' nicht."
    ElseIf Len(Feld("f_Konto").Value) > 0 And Not IstSelbstGutschrift() Then
        ' IBAN der Brauerei (BT-84): Tippfehler im Blatt Bankkonten sonst erst beim Empfänger (ab 1.61.6)
        ibanB = Replace(CStr(ThisWorkbook.Worksheets("Bankkonten").Cells(TabellenZeile("Bankkonten", CStr(Feld("f_Konto").Value)), 3).Value), " ", "")
        If Len(ibanB) > 0 And Not IbanGueltig(ibanB) Then
            Fehler "IBAN '" & ibanB & "' des Bankkontos '" & Feld("f_Konto").Value & "' im Blatt 'Bankkonten' ist ungültig (Prüfziffer oder Länge)."
        End If
    End If
    If Len(Trim$(CStr(Feld("f_Kondition").Value))) > 0 And TabellenZeile("Zahlungskonditionen", Trim$(CStr(Feld("f_Kondition").Value))) = 0 Then
        Protokoll "Warnung", "Zahlungskondition '" & Feld("f_Kondition").Value & "' gibt es im Blatt 'Zahlungskonditionen' nicht: " & _
                             "die E-Rechnung enthält dann keinen Zahlungstext. Im Blatt 'Zahlungskonditionen' anlegen oder beim Empfänger korrigieren."
    End If

    ' Lieferort ohne PLZ (steht nicht auf der Rechnung): im Blatt Lieferorte pflegen (ab 1.45.0)
    If Len(Trim$(CStr(Feld("f_LOrt").Value))) > 0 And Len(Trim$(CStr(Feld("f_LPLZ").Value))) = 0 Then
        Protokoll "Warnung", "Lieferort ohne PLZ: im Blatt '" & BLATT_LIEFERORTE & "' in der Zeile " & LieferortSchluessel() & _
                             " die PLZ eintragen (Spalte PLZ), dann erneut prüfen. Gilt danach für alle Rechnungen an diesen Lieferort."
    End If
    ' GLN (13 Stellen mit Prüfziffer), sofern angegeben
    GlnPruefen "f_KGLN", "GLN Rechnungsempfänger"
    GlnPruefen "f_LGLN", "GLN Lieferort"
    ' GLN-Hinweise nur bei Kunden, die GLNs verlangen (Vorgaben GLN/REWE/EDEKA oder Warenempfänger-/Käufer-GLN gepflegt)
    If GlnKunde() Then
        If Len(Trim$(CStr(Feld("f_LGLN").Value))) = 0 Then
            If Len(Trim$(CStr(Feld("f_LOrt").Value))) > 0 Then
                Protokoll "Warnung", "Keine Warenempfänger-GLN: im Blatt '" & BLATT_LIEFERORTE & "' bei " & LieferortSchluessel() & _
                                     " eintragen oder als Standard für alle Lieferungen im Blatt 'Empfaenger' (Spalte Warenempfänger-GLN), dann erneut prüfen."
            Else
                Protokoll "Warnung", "Keine Warenempfänger-GLN: im Blatt 'Empfaenger' beim Kunden " & EmpfaengerSchluessel() & _
                                     " (Spalte Warenempfänger-GLN) eintragen, dann erneut prüfen."
            End If
        End If
        If Len(Trim$(CStr(Feld("f_KGLN").Value))) = 0 Then
            Protokoll "Warnung", "Keine Käufer-GLN (Rechnungsempfänger): im Blatt 'Empfaenger' beim Kunden " & EmpfaengerSchluessel() & _
                                 " (Spalte Käufer-GLN) eintragen, dann erneut prüfen."
        End If
        If Len(StammOderLeer("GLN")) = 0 Then
            Protokoll "Warnung", "Keine eigene GLN der Brauerei (Blatt 'Brauerei', Zeile 'GLN'). Dieser Kunde verarbeitet GLNs " & _
                                 "und verlangt meist auch die Lieferanten-GLN."
        End If
    End If

    ' Sondervorgaben des Empfängers (Blatt "Empfaenger", Spalte "Vorgaben")
    If EmpfaengerVorgabe() = "REWE" Then
        Pflicht "f_KGLN", "REWE: GLN Rechnungsempfänger (RE-GLN)"
        Pflicht "f_LGLN", "REWE: GLN Lieferort (WE-GLN)"
        If Len(Trim$(CStr(Feld("f_KUstId").Value))) = 0 Then
            Fehler "REWE: USt-IdNr. des Rechnungsempfängers fehlt. Bitte im Blatt 'Empfaenger' (Spalte USt-IdNr.) eintragen."
        End If
        If UCase$(EinstellungOderLeer("Pfand aufteilen")) = "NEIN" Then
            Fehler "REWE: Pfand muss in Lieferung und Rücknahme aufgeteilt sein (Einstellung 'Pfand aufteilen' = Ja)."
        End If
    End If

    If EmpfaengerVorgabe() = "EDEKA" Then
        If UCase$(EinstellungOderLeer("Pfand aufteilen")) = "NEIN" Then
            Fehler "EDEKA: Pfand muss in Lieferung und Rückgabe aufgeteilt sein (Einstellung 'Pfand aufteilen' = Ja)."
        End If
    End If
    PfandGtinPruefen EmpfaengerVorgabe() = "EDEKA"
    If EmpfaengerVorgabe() = "G5" Then G5Pruefen
    LeitwegPruefen

    ' Innergemeinschaftliche Lieferung (USt-Kategorie K, EN 16931 BR-IC)
    If KategorieVorhanden("K") Then
        If Len(UStIdBereinigt(Feld("f_KUstId").Value)) = 0 Then
            Fehler "Innergemeinschaftliche Lieferung: USt-IdNr. des Empfängers fehlt (Pflicht). Bitte im Blatt 'Empfaenger' beim Kunden " & _
                   EmpfaengerSchluessel() & " eintragen."
        End If
        If UCase$(Trim$(CStr(Feld("f_KLand").Value))) = "DE" Then
            Fehler "Innergemeinschaftliche Lieferung, aber Land des Empfängers ist DE. Bitte Feld 'Land' im Blatt 'Rechnung' prüfen."
        End If
        If Len(Trim$(CStr(Feld("f_LLand").Value))) = 0 Then Fehler "Innergemeinschaftliche Lieferung: Lieferland fehlt."
    End If
    UStIdPruefen Feld("f_KUstId").Value, "USt-IdNr. des Rechnungsempfängers: im Blatt 'Empfaenger' beim Kunden " & _
                 EmpfaengerSchluessel() & " (Spalte USt-IdNr.) korrigieren oder leeren und neu einlesen."

    If IstSelbstGutschrift() Then GutschriftPruefen

    ' Pflichtangaben Brauerei
    Dim k As Variant
    For Each k In Array("Name", "Straße", "PLZ", "Ort", "Land", "USt-IdNr")
        If Len(Stamm(CStr(k))) = 0 Then Fehler "Brauerei-Stammdaten: '" & k & "' fehlt."
    Next k
    UStIdPruefen Stamm("USt-IdNr"), "USt-IdNr. der Brauerei: im Blatt 'Brauerei' korrigieren."
    If Len(Registerangaben()) = 0 Then
        Protokoll "Warnung", "Keine Registerangaben der Brauerei (Handelsregister, Geschäftsführer). Manche Empfänger " & _
                             "bemängeln das (BT-22 mit Code REG). Im Blatt 'Brauerei' die Zeilen 'Registernummer' und " & _
                             "'Geschäftsführer' füllen (bei Einzelunternehmen ohne Registereintrag kann das entfallen)."
    End If

    PlatzhalterPruefen

    ' Positionen
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    letzte = ws.Cells(ws.Rows.Count, SP_TYP).End(xlUp).Row
    If letzte < 2 Then Fehler "Keine Positionen vorhanden."
    For z = 2 To letzte
        If Not PositionZahlenOk(ws, z) Then GoTo NaechstePosition    ' Text statt Zahl: Meldung statt Abbruch (ab 1.61.6)
        typ = CStr(ws.Cells(z, SP_TYP).Value)
        If Len(ws.Cells(z, SP_USTSATZ).Value) = 0 Then Fehler "Zeile " & z & ": USt-Satz fehlt."
        If typ = "Ware" Or typ = "Pfand" Then
            erwartet = RundenKfm(CCur(ws.Cells(z, SP_MENGE).Value) * CCur(ws.Cells(z, SP_PREIS).Value))
            If erwartet <> CCur(ws.Cells(z, SP_BETRAG).Value) Then
                Fehler "Zeile " & z & ": Menge x Preis = " & Format$(erwartet, "#,##0.00") & _
                       ", Betrag laut Rechnung = " & Format$(ws.Cells(z, SP_BETRAG).Value, "#,##0.00")
            End If
        End If
        If typ = "Pfand" Then pfand = pfand + ws.Cells(z, SP_BETRAG).Value Else ware = ware + ws.Cells(z, SP_BETRAG).Value
        ' Bruttobeträge: Netto zurückgerechnet, für den Abgleich mit den Bruttowerten laut Rechnung
        If IsNumeric(ws.Cells(z, SP_USTSATZ).Value) Then
            brutto = RundenKfm(CCur(ws.Cells(z, SP_BETRAG).Value) * (1 + CCur(ws.Cells(z, SP_USTSATZ).Value) / 100))
            If typ = "Pfand" Then pfandB = pfandB + brutto Else wareB = wareB + brutto
        End If
NaechstePosition:
    Next z

    ' Summenabgleich mit den Werten aus der Quellrechnung (Felder f_PDF_*)
    ' Bei Bruttobeträgen ("ENTHALTENE MWSt.") sind Warenwert und Pfand laut Rechnung
    ' brutto; je Position darf die Umrechnung um bis zu 1 Cent abweichen. Der
    ' Rechnungsbetrag muss mit Rundungsbetrag (BT-114) genau stimmen.
    If BruttoBetraege() Then
        toleranz = 0.01 * (letzte - 1)
        Abgleich "Warenwert brutto (Ware - Nachlässe)", wareB, Feld("f_PDF_Warenwert").Value, toleranz
        Abgleich "Pfand brutto", pfandB, Feld("f_PDF_Pfand").Value, toleranz
        Abgleich "Nettosumme", Feld("f_Netto").Value, Feld("f_PDF_Netto").Value, toleranz
        Abgleich "MwSt", Feld("f_MwSt").Value, Feld("f_PDF_MwSt").Value, toleranz
    Else
        Abgleich "Warenwert (Ware - Nachlässe)", ware, Feld("f_PDF_Warenwert").Value
        Abgleich "Pfand", pfand, Feld("f_PDF_Pfand").Value
        Abgleich "Nettosumme", Feld("f_Netto").Value, Feld("f_PDF_Netto").Value
        Abgleich "MwSt", Feld("f_MwSt").Value, Feld("f_PDF_MwSt").Value
    End If
    If ZahlOderLeer(Feld("f_Brutto").Value) And ZahlOderLeer(RundungRoh()) Then
        Abgleich "Rechnungsbetrag", Zahlbetrag(), Feld("f_PDF_Brutto").Value
    Else
        Fehler "Rechnungsbetrag bzw. Rundungsbetrag im Blatt 'Rechnung' ist keine Zahl (Eingabe oder Positionen prüfen)."
    End If

    RechnungPruefen = (mFehler = 0)
    If mFehler > 0 Then
        Feld("f_Status").Value = mFehler & " Fehler - siehe Protokoll"
    ElseIf OhneERechnung() Then
        Feld("f_Status").Value = "OK - keine E-Rechnung nötig (interner Beleg)"
    ElseIf KleinbetragOhneKaeufer() Then
        Feld("f_Status").Value = "OK - keine E-Rechnung nötig (Kleinbetrag ohne Käufer)"
    ElseIf PerEDI() Then
        Feld("f_Status").Value = "OK - keine E-Rechnung nötig (EDIFACT über BSI)"
        Protokoll "Info", "Empfänger bekommt die Rechnung per EDIFACT aus BSI (Vorgabe EDI im Blatt 'Empfaenger'): keine ZUGFeRD-Datei nötig."
    Else
        n = WarnungenSeitEinlesen()
        Feld("f_Status").Value = "OK - bereit zum Erzeugen" & IIf(n > 0, " (" & n & " Warnung" & IIf(n > 1, "en", "") & " im Protokoll)", "")
    End If
    Protokoll "Prüfung", "---- Ergebnis: " & Feld("f_Status").Value & " ----"
End Function

' Gutschrift nach § 14 Abs. 2 Satz 2 UStG (Typ 389, ab PDF2E 1.55.0 / XL2E 1.47.0 / TXT2E 1.27.0):
' Der Empfänger ist der Leistende. Seine Steuernummer oder USt-IdNr. ist Pflicht (§ 14 Abs. 4
' Nr. 2 UStG, EN 16931 BR-S-02), seine IBAN braucht die Überweisung (BT-84).
Private Sub GutschriftPruefen()
    Dim iban As String
    Protokoll "Info", "Gutschrift nach § 14 Abs. 2 Satz 2 UStG (Typ 389): In der E-Rechnung ist " & Feld("f_KName").Value & _
                      " der Verkäufer (Leistender) und die Brauerei die Käuferin."
    If Len(Trim$(CStr(Feld("f_RechNr").Value))) = 0 Then
        Protokoll "Info", "Gutschrift-Nr. fehlt auf dem Beleg: im Blatt 'Rechnung' ins Feld Rechnungsnummer eintragen, dann erneut prüfen."
    End If
    If Len(Trim$(CStr(Feld("f_KundenNr").Value))) = 0 Then
        Fehler "Gutschrift: Händler '" & Feld("f_KName").Value & "' wurde im Blatt 'Empfaenger' nicht gefunden. " & _
               "Dort beim Händler mit seiner Kundennummer den Namen genau wie auf der Gutschrift eintragen " & _
               "(Spalte 'Name'), dazu Steuernummer oder USt-IdNr., dann 'Prüfen'."
        Exit Sub
    End If
    If Len(UStIdBereinigt(Feld("f_KUstId").Value)) = 0 And Len(EmpfaengerStNr()) = 0 Then
        Fehler "Gutschrift: Steuernummer oder USt-IdNr. des Empfängers fehlt (Pflichtangabe des Leistenden). Im Blatt " & _
               "'Empfaenger' beim Empfänger " & EmpfaengerSchluessel() & " die Spalte 'Steuernummer' oder 'USt-IdNr.' füllen."
    End If
    iban = EmpfaengerKIBAN()
    If Len(iban) = 0 Then
        Protokoll "Info", "Gutschrift ohne IBAN des Empfängers (Blatt 'Empfaenger', Spalte 'Kunden-IBAN'): Der Betrag wird " & _
                          "verrechnet (Zahlungsart 97). Für eine Überweisung die IBAN eintragen und erneut prüfen."
    ElseIf Not IbanGueltig(iban) Then
        Fehler "Gutschrift: IBAN '" & iban & "' des Empfängers im Blatt 'Empfaenger' ist ungültig (Prüfziffer oder Länge)."
    End If
    If Not IsDate(Feld("f_LSDatum").Value) Then
        Protokoll "Warnung", "Gutschrift: Leistungsdatum bzw. Leistungszeitraum fehlt. Bitte im Blatt 'Rechnung' eintragen."
    End If
End Sub

' USt-IdNr. mit Länderkennzeichen (EN 16931, BR-CO-09), sonst Fehler mit Hinweis, wo korrigieren
Private Sub UStIdPruefen(ByVal ustId As Variant, ByVal wo As String)
    Dim meldung As String
    meldung = UStIdFehler(UStIdBereinigt(ustId))
    If Len(meldung) > 0 Then Fehler meldung & " " & wo
End Sub

' Kleinbetragsrechnung ohne Käufer (Barverkauf "-Barverkauf-"): Name, PLZ und Ort
' leer, Rechnungsbetrag bis KLEINBETRAG_GRENZE brutto, Quelle ist eine PDF. Dafür
' ist keine E-Rechnung nötig (§ 33 und § 34a UStDV); ohne Käufer ginge sie auch nicht
' (BT-44 Pflicht). Statt E-Rechnung: Original-PDF per E-Mail (modMail).
Public Function KleinbetragOhneKaeufer() As Boolean
    Dim f As Variant
    On Error GoTo Ende
    If LCase$(Right$(Trim$(CStr(Feld("f_Quelldatei").Value)), 4)) <> ".pdf" Then Exit Function
    For Each f In Array("f_KName", "f_KPLZ", "f_KOrt")
        If Len(Trim$(CStr(Feld(CStr(f)).Value))) > 0 Then Exit Function
    Next f
    If Not IsNumeric(Feld("f_PDF_Brutto").Value) Then Exit Function
    KleinbetragOhneKaeufer = (Abs(CCur(Feld("f_PDF_Brutto").Value)) <= KLEINBETRAG_GRENZE)
Ende:
End Function

' Beleg ohne berechnete Positionen und mit Rechnungsbetrag 0,00 laut Quelle (Saalfeld
' RE 2600011: Barverkauf, nur Leihgeräte zurückgenommen). Kein Entgelt, also keine
' E-Rechnung; Positionen mit 0,00 (Gratisware, Umtausch) zählen nicht hierzu (ab 1.61.11).
Public Function BelegOhneBetrag() As Boolean
    Dim ws As Worksheet, v As Variant
    On Error GoTo Ende
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    If ws.Cells(ws.Rows.Count, SP_TYP).End(xlUp).Row >= 2 Then Exit Function
    v = Feld("f_PDF_Brutto").Value
    If Len(Trim$(CStr(v))) = 0 Or Not IsNumeric(v) Then Exit Function
    BelegOhneBetrag = (CCur(v) = 0)
Ende:
End Function

' Leitweg-ID (öffentliche Auftraggeber, ab PDF2E 1.51.0 / XL2E 1.42.0 / TXT2E 1.23.0):
' steht im Blatt "Empfaenger" in der Spalte "ZR-Nummer" und geht als Käuferreferenz
' (BT-10) in die E-Rechnung. Prüfziffer falsch = Fehler (die Behörde weist die
' Rechnung sonst ab). Die XRechnung-Regeln verlangen außerdem einen Ansprechpartner
' des Verkäufers mit Telefon und E-Mail (BR-DE-5 bis 7): fehlt er, Warnung.
Private Sub LeitwegPruefen()
    Dim v As String
    v = UCase$(Replace(EmpfaengerZRNummer(), " ", ""))
    If Len(v) = 0 Or EmpfaengerVorgabe() = "G5" Then Exit Sub
    If Not IstLeitwegForm(v) Then
        If InStr(v, "-") > 0 Then Fehler "Spalte 'ZR-Nummer' beim Kunden " & EmpfaengerSchluessel() & " enthält '" & v & _
                                         "'. Das sieht wie eine Leitweg-ID aus, hat aber nicht deren Form (z. B. 14521-LK01-48). Bitte im Blatt 'Empfaenger' prüfen."
        Exit Sub
    End If
    If Not LeitwegPruefzifferOk(v) Then
        Fehler "Leitweg-ID " & v & " beim Kunden " & EmpfaengerSchluessel() & ": Prüfziffer passt nicht. Bitte beim Kunden die " & _
               "genaue Leitweg-ID erfragen und im Blatt 'Empfaenger' (Spalte 'ZR-Nummer') korrigieren."
        Exit Sub
    End If
    Protokoll "Info", "Öffentlicher Auftraggeber: Leitweg-ID " & v & " geht als Käuferreferenz (BT-10) in die E-Rechnung (ZUGFeRD, Profil EN16931)."
    If Len(StammOderLeer("Kontakt Name")) = 0 Or Len(StammOderLeer("Telefon")) = 0 Or Len(StammOderLeer("E-Mail")) = 0 Then
        Protokoll "Warnung", "Behörden prüfen oft nach den XRechnung-Regeln: dafür im Blatt 'Brauerei' Kontakt Name, Telefon und E-Mail " & _
                             "eintragen (Ansprechpartner des Verkäufers, BT-41 bis BT-43)."
    End If
End Sub

' Empfänger mit Vorgabe EDI (Gessner 07.12.2026: GEVA, EDEKA, Markgrafen): Die
' Rechnung geht per EDIFACT aus BSI, das ist bereits eine E-Rechnung. Keine
' ZUGFeRD-Datei und keine E-Mail nötig.
Public Function PerEDI() As Boolean
    On Error Resume Next
    PerEDI = (EmpfaengerVorgabe() = "EDI")
End Function

Private Sub Pflicht(ByVal feldName As String, ByVal bezeichnung As String)
    If IsError(Feld(feldName).Value) Then
        Fehler bezeichnung & ": im Feld steht ein Excel-Fehlerwert (z. B. #WERT! oder #NV)."
    ElseIf Len(Trim$(CStr(Feld(feldName).Value))) = 0 Then
        Fehler bezeichnung & " fehlt."
    End If
End Sub

' Eingaben im Blatt Rechnung, die später als Datum oder Zahl gebraucht werden
' (ab PDF2E 1.61.6 / XL2E 1.53.5 / TXT2E 1.33.6): ein Tippfehler wird hier als
' Fehler mit Feldname gemeldet, statt beim Erzeugen "Typen unverträglich" zu zeigen.
Private Sub EingabenPruefen()
    Dim v As Variant, k As Variant, t() As String
    For Each k In Array("f_RechDatum|Rechnungsdatum", "f_LSDatum|Lieferdatum", "f_Einzug|Einzugsdatum", "f_Faellig|Fälligkeitsdatum")
        t = Split(CStr(k), "|")
        If NameVorhanden(t(0)) Then
            v = Feld(t(0)).Value
            If IsError(v) Then
                Fehler t(1) & ": im Feld steht ein Excel-Fehlerwert (z. B. #WERT!)."
            ElseIf Len(Trim$(CStr(v))) > 0 And Not IsDate(v) And Not IsNumeric(v) Then
                Fehler t(1) & " '" & v & "' ist kein gültiges Datum (Blatt 'Rechnung', Form TT.MM.JJJJ)."
            End If
        End If
    Next k
    v = Feld("f_RechArt").Value
    If IsError(v) Then
        Fehler "Rechnungsart: im Feld steht ein Excel-Fehlerwert."
    ElseIf Not IsNumeric(v) Or Len(Trim$(CStr(v))) <> 3 Then
        Fehler "Rechnungsart '" & v & "' ist ungültig (Blatt 'Rechnung'): erwartet wird ein dreistelliger Code, z. B. 380 Rechnung, 381 Gutschrift."
    End If
    If NameVorhanden("f_Zeitraum") Then
        v = Feld("f_Zeitraum").Value
        If Not IsError(v) Then
            If Len(Trim$(CStr(v))) > 0 Then
                t = Split(Replace(Trim$(CStr(v)), " ", ""), "-")
                If UBound(t) <> 1 Then
                    Fehler "Leistungszeitraum '" & v & "' ist ungültig: erwartet z. B. 01.11.2026 - 30.11.2026."
                ElseIf Not (IsDate(t(0)) And IsDate(t(1))) Then
                    Fehler "Leistungszeitraum '" & v & "' ist ungültig: erwartet z. B. 01.11.2026 - 30.11.2026."
                End If
            End If
        End If
    End If
End Sub

' Zahlen einer Position: Menge, Preis, Betrag, USt-Satz müssen leer oder Zahlen sein.
' False = Fehler gemeldet, die Zeile wird nicht weiter geprüft.
Private Function PositionZahlenOk(ByVal ws As Worksheet, ByVal z As Long) As Boolean
    Dim k As Variant, sp As Long, v As Variant, ok As Boolean
    ok = True
    If IsError(ws.Cells(z, SP_TYP).Value) Then
        Fehler "Positionen, Zeile " & z & ": in der Spalte Typ steht ein Excel-Fehlerwert."
        ok = False
    End If
    v = ws.Cells(z, SP_EINHEIT).Value
    If Not IsError(v) Then
        If Len(Trim$(CStr(v))) > 0 And InStr(EINHEITEN_ERLAUBT, " " & UCase$(Trim$(CStr(v))) & " ") = 0 Then
            Fehler "Positionen, Zeile " & z & ": Einheit '" & v & "' ist unbekannt. Erlaubt:" & EINHEITEN_ERLAUBT & _
                   "(z. B. C62 = Stück). Bei Einheiten aus den Einstellungen dort korrigieren und neu einlesen."
        End If
    End If
    For Each k In Array(SP_MENGE, SP_PREIS, SP_BETRAG, SP_USTSATZ)
        sp = CLng(k)
        v = ws.Cells(z, sp).Value
        If IsError(v) Then
            Fehler "Positionen, Zeile " & z & ", Spalte '" & ws.Cells(1, sp).Value & "': Excel-Fehlerwert (z. B. #WERT!)."
            ok = False
        ElseIf Len(Trim$(CStr(v))) > 0 And Not IsNumeric(v) Then
            Fehler "Positionen, Zeile " & z & ", Spalte '" & ws.Cells(1, sp).Value & "': '" & v & "' ist keine Zahl."
            ok = False
        End If
    Next k
    PositionZahlenOk = ok
End Function

' Leer oder eine Zahl (kein Text, kein Excel-Fehlerwert)
Private Function ZahlOderLeer(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    ZahlOderLeer = (Len(Trim$(CStr(v))) = 0) Or IsNumeric(v)
End Function

' Rohwert des Rundungsfelds (leer, wenn es fehlt oder keine Bruttorechnung ist)
Private Function RundungRoh() As Variant
    RundungRoh = ""
    If BruttoBetraege() Then RundungRoh = Feld("f_Rundung").Value
End Function

' Platzhalter in den Stammdaten (z. B. bei neuen Kunden, solange echte Daten fehlen).
' Mit dem Adapter SMARTTOOLS ist das ein Fehler, damit keine echte Rechnung mit
' Fantasiedaten entsteht; im Testmodus (STUB) nur eine Warnung.
Private Sub PlatzhalterPruefen()
    Dim muster As Variant, blatt As Variant, c As Range, m As Variant, meldung As String
    muster = Array("DE123456789", "TESTDEFFXXX", "HRB 12345", "123/456/78901", "DE87123456781234567890", "DE58876543211234567890")
    For Each blatt In Array("Brauerei", "Bankkonten")
        For Each c In ThisWorkbook.Worksheets(blatt).UsedRange
            For Each m In muster
                If InStr(1, Replace(CStr(c.Value), " ", ""), Replace(m, " ", ""), vbTextCompare) > 0 Then
                    meldung = "Platzhalter im Blatt '" & blatt & "', Zelle " & c.Address(False, False) & ": " & c.Value
                    If UCase$(EinstellungOderLeer("E-Rechnung-Adapter")) = "STUB" Then
                        Protokoll "Warnung", meldung
                    Else
                        Fehler meldung & " - bitte die echten Daten eintragen."
                    End If
                End If
            Next m
        Next c
    Next blatt
End Sub

Private Sub GlnPruefen(ByVal feldName As String, ByVal bezeichnung As String)
    Dim s As String, i As Long, summe As Long
    s = Trim$(CStr(Feld(feldName).Value))
    If Len(s) = 0 Then Exit Sub
    If Len(s) <> 13 Or Not s Like String$(13, "#") Then Fehler bezeichnung & " '" & s & "' hat nicht 13 Ziffern.": Exit Sub
    For i = 1 To 12
        summe = summe + CLng(Mid$(s, i, 1)) * IIf(i Mod 2 = 0, 3, 1)
    Next i
    If (10 - summe Mod 10) Mod 10 <> CLng(Right$(s, 1)) Then Fehler bezeichnung & " '" & s & "': Prüfziffer stimmt nicht."
End Sub

' GTIN der Pfandartikel: Prüfziffer, sofern eingetragen; bei Pflicht (EDEKA)
' fehlende GTIN als Fehler. Jeder Pfandartikel wird nur einmal gemeldet.
Private Sub PfandGtinPruefen(ByVal pflicht As Boolean)
    Dim ws As Worksheet, z As Long, nr As String, gtin As String, gemeldet As String
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    For z = 2 To ws.Cells(ws.Rows.Count, SP_TYP).End(xlUp).Row
        nr = Trim$(CStr(ws.Cells(z, SP_ARTNR).Value))
        If ws.Cells(z, SP_TYP).Value = "Pfand" And InStr(gemeldet, "|" & nr & "|") = 0 Then
            gemeldet = gemeldet & "|" & nr & "|"
            gtin = PfandGtin(nr)
            If Len(gtin) = 0 Then
                If pflicht Then Fehler "EDEKA: GTIN für Pfandartikel " & nr & " fehlt (Blatt '" & BLATT_PFANDARTIKEL & "')."
            ElseIf Not GtinGueltig(gtin) Then
                Fehler "GTIN '" & gtin & "' für Pfandartikel " & nr & " ist ungültig (Länge oder Prüfziffer)."
            End If
        End If
    Next z
End Sub

' GS1-Prüfziffer für GTIN-8, -12, -13 und -14
Private Function GtinGueltig(ByVal s As String) As Boolean
    Dim i As Long, summe As Long, n As Long
    n = Len(s)
    If n <> 8 And n <> 12 And n <> 13 And n <> 14 Then Exit Function
    If Not s Like String$(n, "#") Then Exit Function
    For i = 1 To n - 1                            ' von rechts: Gewicht 3, 1, 3, ...
        summe = summe + CLng(Mid$(s, n - i, 1)) * IIf(i Mod 2 = 1, 3, 1)
    Next i
    GtinGueltig = ((10 - summe Mod 10) Mod 10 = CLng(Right$(s, 1)))
End Function

' toleranz > 0 (nur bei Bruttobeträgen): kleinere Abweichungen sind Rundung, nur Info
Private Sub Abgleich(ByVal was As String, ByVal berechnet As Variant, ByVal laut As Variant, _
                     Optional ByVal toleranz As Currency = 0)
    Dim diff As Currency
    If IsError(berechnet) Or IsError(laut) Then
        Fehler was & ": im Blatt 'Rechnung' steht ein Excel-Fehlerwert (z. B. #WERT!). Meist steht in den Positionen Text statt einer Zahl."
        Exit Sub
    End If
    If Len(CStr(laut)) = 0 Then
        Fehler was & ": Wert aus der Rechnung fehlt."
        Exit Sub
    End If
    If Not IsNumeric(berechnet) Or Not IsNumeric(laut) Then
        Fehler was & ": '" & IIf(IsNumeric(laut), berechnet, laut) & "' ist keine Zahl."
        Exit Sub
    End If
    diff = Abs(RundenKfm(CCur(berechnet)) - RundenKfm(CCur(laut)))
    If diff = 0 Then Exit Sub
    If diff <= toleranz Then
        Protokoll "Info", was & ": berechnet " & Format$(berechnet, "#,##0.00") & ", laut Rechnung " & Format$(laut, "#,##0.00") & _
                          " (Rundung aus der Umrechnung brutto in netto)"
    Else
        Fehler was & ": berechnet " & Format$(berechnet, "#,##0.00") & ", laut Rechnung " & Format$(laut, "#,##0.00")
    End If
End Sub

Private Sub Fehler(ByVal meldung As String)
    mFehler = mFehler + 1
    Protokoll "Fehler", meldung
End Sub

' G5-Zentralregulierung (SGH Service, Merkblatt 11/2026): ZR-Nummer des Händlers
' (BT-10) und G5-Lieferantennummer der Brauerei (BT-29) sind Pflicht im XML
Private Sub G5Pruefen()
    Dim zr As String, lief As String, sk As String, tage As Long, prozent As Double
    zr = EmpfaengerZRNummer()
    If Len(zr) = 0 Then
        Fehler "G5: ZR-Nummer des Rechnungsempfängers fehlt. Bitte im Blatt 'Empfaenger' beim Kunden " & _
               EmpfaengerSchluessel() & " (Spalte ZR-Nummer) eintragen."
    ElseIf Not G5NummerOk(zr, False) Then
        Fehler "G5: ZR-Nummer '" & zr & "' ist ungültig (7 Ziffern, beginnt mit 27). Blatt 'Empfaenger', Kunde " & _
               EmpfaengerSchluessel() & "."
    End If
    lief = Replace(Trim$(EinstellungOderLeer("G5 Lieferantennummer")), " ", "")
    If Len(lief) = 0 Then
        Fehler "G5: Lieferantennummer der Brauerei fehlt (Blatt 'Einstellungen', Zeile 'G5 Lieferantennummer')."
    ElseIf Not G5NummerOk(lief, True) Then
        Fehler "G5: Lieferantennummer '" & lief & "' ist ungültig (7 Ziffern, beginnt mit 27, endet auf 0). Blatt 'Einstellungen'."
    End If
    ' Lieferdatum (BT-72) ist laut G5-Guideline Pflicht
    If Not IsDate(Feld("f_LSDatum").Value) Then
        Protokoll "Warnung", "G5: Lieferdatum fehlt (Pflicht laut G5-Guideline). Bitte im Blatt 'Rechnung' im Feld Leistungsdatum eintragen."
    End If
    ' Debitorennummer als Käuferkennung (ram:ID) ist laut G5-Guideline Pflicht
    If Len(Trim$(CStr(Feld("f_KundenNr").Value))) = 0 Then
        Protokoll "Warnung", "G5: Kundennummer (Debitorennummer) fehlt, sie ist laut G5-Guideline Pflicht als Käuferkennung. Bitte im Blatt 'Rechnung' eintragen."
    End If
    ' Skonto im G5-Format (#SKONTO#...) kommt aus der Einstellung "G5 Skonto"
    If Not G5SkontoLesen(tage, prozent) Then
        sk = Trim$(EinstellungOderLeer("G5 Skonto"))
        If Len(sk) = 0 Then
            Protokoll "Warnung", "G5: Einstellung 'G5 Skonto' fehlt oder ist leer, die E-Rechnung enthält keine Skonto-Angabe. " & _
                                 "Bitte im Blatt 'Einstellungen' z. B. '14 Tage, 2 %' eintragen oder 'kein', wenn kein Skonto gewährt wird."
        ElseIf LCase$(sk) <> "kein" And LCase$(sk) <> "keiner" And LCase$(sk) <> "nein" Then
            Protokoll "Warnung", "G5: Einstellung 'G5 Skonto' = '" & sk & "' ist nicht lesbar (Beispiel: '14 Tage, 2 %'). Keine Skonto-Angabe in der E-Rechnung."
        End If
    End If
End Sub

' 7 Ziffern, beginnt mit 27; Lieferantennummer endet zusätzlich auf 0
Private Function G5NummerOk(ByVal nr As String, ByVal endetAufNull As Boolean) As Boolean
    If Not (nr Like "27#####") Then Exit Function
    If endetAufNull And Right$(nr, 1) <> "0" Then Exit Function
    G5NummerOk = True
End Function

' Warnungen im Protokoll seit dem letzten Einlesen (Eintrag "Einlesen: <Datei>"),
' damit der Status sie sichtbar macht. Wiederholte Prüfungen zählen gleiche
' Meldungen nur einmal.
Private Function WarnungenSeitEinlesen() As Long
    Dim ws As Worksheet, z As Long, gesehen As Object, txt As String
    On Error GoTo Ende
    Set ws = ThisWorkbook.Worksheets(BLATT_PROTOKOLL)
    Set gesehen = CreateObject("Scripting.Dictionary")
    For z = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row To 2 Step -1
        txt = CStr(ws.Cells(z, 3).Value)
        If CStr(ws.Cells(z, 2).Value) = "Info" And Left$(txt, 10) = "Einlesen: " Then Exit For
        If CStr(ws.Cells(z, 2).Value) = "Warnung" Then
            If Not gesehen.Exists(txt) Then gesehen.Add txt, True
        End If
    Next z
    WarnungenSeitEinlesen = gesehen.Count
Ende:
End Function
