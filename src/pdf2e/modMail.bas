Attribute VB_Name = "modMail"
'==============================================================================
' E-Mail mit der E-Rechnung als Outlook-Entwurf erstellen
'
' Betreff und Text stehen im Blatt "Mailvorlage" und werden vom Anwender
' gepflegt. Platzhalter in geschweiften Klammern, z. B. {Rechnungsnummer},
' werden beim Erstellen ersetzt. Fehlt das Blatt, wird es mit einer
' Standardvorlage angelegt.
'
' REWE (Vorgabe REWE im Blatt Empfaenger): eigener Betreff "Betreff REWE"
' (ZR-Buchungsbelege;{Kreditorennummer};) und neutraler Text "Text REWE".
'
' Die Mail wird nur angezeigt, nicht gesendet: Der Anwender prüft, ergänzt
' bei Bedarf und sendet selbst.
'
' Voraussetzung: klassisches Outlook für Windows. Das "neue Outlook" hat keine
' Programmierschnittstelle für VBA.
'==============================================================================
Option Explicit

Public Const BLATT_MAILVORLAGE As String = "Mailvorlage"
' Betreff für REWE (e-documents@rewe-group.com), wenn die Zeile "Betreff REWE" fehlt oder leer ist
' Betreff für Gutschriften nach § 14 Abs. 2 Satz 2 UStG (389), wenn die Zeile "Betreff Gutschrift" fehlt
Private Const STANDARD_BETREFF_GUTSCHRIFT As String = "Gutschrift {Rechnungsnummer} vom {Rechnungsdatum}"
Private Const STANDARD_BETREFF_REWE As String = "ZR-Buchungsbelege;{Kreditorennummer};"
Private Const HINWEIS_BETREFF_REWE As String = "Betreff für REWE-Empfänger (e-documents@rewe-group.com): nur " & _
    "ZR-Buchungsbelege;{Kreditorennummer}; - Kreditorennummer im Blatt Einstellungen"

' Makro für die Schaltfläche "E-Mail erstellen"
Public Sub EMailErstellen()
    If Not AktionBeginnen("E-Mail erstellen") Then Exit Sub
    On Error GoTo Fehler
    EMailErstellenAblauf
    ExcelZuruecksetzen
    AktionBeenden
    Exit Sub
Fehler:
    AktionFehler "E-Mail erstellen"
End Sub

Private Sub EMailErstellenAblauf()
    Dim t As String
    If OhneERechnung() Then
        MsgBox "Interner Beleg (Kundennummer " & Feld("f_KundenNr").Value & " in der Einstellung 'Kundennummern ohne E-Rechnung'): " & _
               "keine E-Mail.", vbInformation, TOOL_NAME
        Exit Sub
    End If
    ' Früher erzeugte E-Rechnung (Rechnung neu eingelesen, Feld leer): Pfad aus dem
    ' Verarbeitungsprotokoll wie bei "E-Rechnung anzeigen" (ab PDF2E 1.54.0 / XL2E 1.46.0 / TXT2E 1.26.0)
    If Len(CStr(Feld("f_Ausgabedatei").Value)) = 0 Then
        t = VerarbeitungAusgabedatei(CStr(Feld("f_RechNr").Value))
        If Len(t) > 0 Then
            If DateiVorhanden(t) Then
                Feld("f_Ausgabedatei").Value = t
                Protokoll "Info", "E-Mail mit der früher erzeugten E-Rechnung: " & t
            End If
        End If
        t = ""
    End If
    If Len(CStr(Feld("f_Ausgabedatei").Value)) = 0 And (KleinbetragOhneKaeufer() Or BelegOhneBetrag()) Then
        ' Eine einzige Rückfrage, auch wenn zusätzlich die E-Mail-Adresse fehlt
        If BelegOhneBetrag() Then
            t = "Beleg ohne berechnete Positionen mit Rechnungsbetrag 0,00: keine E-Rechnung nötig."
        Else
            t = "Kleinbetragsrechnung ohne Käufer (z. B. Barverkauf): keine E-Rechnung nötig."
        End If
        If Not EMailGueltig(CStr(Feld("f_KEmail").Value)) Then
            Protokoll "Warnung", AdressHinweis()
            t = t & vbLf & vbLf & AdressHinweis() & vbLf & vbLf & "E-Mail-Entwurf mit der Original-PDF trotzdem erstellen?"
        Else
            t = t & vbLf & vbLf & "E-Mail mit der Original-PDF erstellen?"
        End If
        If MsgBox(t, vbYesNo + vbQuestion, TOOL_NAME) = vbYes Then MailMitAnhang CStr(Feld("f_Quelldatei").Value), True, True
        Exit Sub
    End If
    ' EDI: nie ein Mailentwurf, auch nicht nach "Trotzdem erzeugen" (Frank 07.12.2026)
    If PerEDI() Then
        MsgBox "Dieser Empfänger bekommt die Rechnung per EDIFACT aus BSI (Vorgabe EDI im Blatt 'Empfaenger'). " & _
               "Eine E-Mail ist nicht nötig.", vbInformation, TOOL_NAME
        Exit Sub
    End If
    MailMitAnhang CStr(Feld("f_Ausgabedatei").Value), False
End Sub

' Text für fehlende oder ungültige Adresse (Meldung und Protokoll)
Private Function AdressHinweis() As String
    Dim a As String
    a = Trim$(CStr(Feld("f_KEmail").Value))
    AdressHinweis = "Keine gültige E-Mail-Adresse vorhanden (Kunde " & Feld("f_KundenNr").Value & _
                    IIf(Len(a) > 0, ": '" & a & "'", "") & "). Bitte im Blatt 'Empfaenger' eintragen."
End Function

' Gültig = mindestens eine Adresse, jede (getrennt mit ; oder ,) in der Form
' name@domain.tld ohne Leerzeichen. Nur Plausibilität, kein Nachweis.
Public Function EMailGueltig(ByVal s As String) As Boolean
    Dim teile As Variant, i As Long, a As String, n As Long
    teile = Split(Replace(s, ",", ";"), ";")
    For i = 0 To UBound(teile)
        a = Trim$(teile(i))
        If Len(a) > 0 Then
            If InStr(a, " ") > 0 Then Exit Function
            If Len(a) - Len(Replace(a, "@", "")) <> 1 Then Exit Function
            If Not (a Like "?*@?*.?*") Then Exit Function
            If Right$(a, 1) = "." Or InStr(a, "..") > 0 Or InStr(a, "@.") > 0 Or InStr(a, ".@") > 0 Then Exit Function
            n = n + 1
        End If
    Next i
    EMailGueltig = (n > 0)
End Function

' adresseGefragt: Rückfrage zur fehlenden Adresse kam schon (Kleinbetrag)
Private Sub MailMitAnhang(ByVal datei As String, ByVal original As Boolean, Optional ByVal adresseGefragt As Boolean = False)
    Dim an As String, betreff As String, text As String
    Dim ol As Object, mail As Object, konto As String

    If Len(datei) = 0 Then
        MsgBox "Bitte zuerst die E-Rechnung erzeugen.", vbExclamation, TOOL_NAME
        Exit Sub
    End If
    If Not DateiVorhanden(datei) Then
        MsgBox IIf(original, "Die Original-PDF", "Die E-Rechnung") & " wurde nicht gefunden:" & vbLf & datei & vbLf & vbLf & _
               IIf(original, "Bitte neu einlesen.", "Bitte erneut erzeugen."), vbExclamation, TOOL_NAME
        Exit Sub
    End If

    an = Trim$(CStr(Feld("f_KEmail").Value))
    If Not EMailGueltig(an) And Not adresseGefragt Then
        Protokoll "Warnung", AdressHinweis()
        If MsgBox(AdressHinweis() & vbLf & vbLf & "E-Mail-Entwurf trotzdem erstellen?", vbYesNo + vbQuestion, TOOL_NAME) <> vbYes Then Exit Sub
    End If

    MailvorlageSicherstellen
    betreff = VorlageWert("Betreff")
    text = VorlageWert("Text")
    ' REWE: keine buchungsrelevanten Inhalte im Mailtext. Statt der normalen
    ' Vorlage gilt ein neutraler Text ohne Rechnungsdaten (Zeile "Text REWE",
    ' fehlt sie, der eingebaute Standard). Betrag, Fälligkeit und
    ' Zahlungsbedingung werden zur Sicherheit immer entfernt.
    If EmpfaengerVorgabe() = "REWE" Then
        text = VorlageWert("Text REWE")
        If Len(text) = 0 Then text = StandardTextREWE()
        text = OhneBuchungsangaben(text)
        ' Betreff für e-documents@rewe-group.com: nur "ZR-Buchungsbelege;<Kreditorennummer>;"
        ' (REWE "Technische Anforderungen an Ihre E-Mail"), sonst lehnt REWE die Mail ab
        betreff = VorlageWert("Betreff REWE")
        If Len(betreff) = 0 Then betreff = STANDARD_BETREFF_REWE
        If InStr(betreff, "{Kreditorennummer}") > 0 And Len(KreditorennummerREWE()) = 0 Then
            Protokoll "Warnung", "REWE: Kreditorennummer fehlt (Blatt 'Einstellungen', Zeile 'REWE Kreditorennummer')."
            If MsgBox("Die REWE-Kreditorennummer fehlt (Blatt 'Einstellungen', Zeile 'REWE Kreditorennummer')." & vbLf & _
                      "Ohne sie lehnt REWE die E-Mail ab (Betreff 'ZR-Buchungsbelege;<Kreditorennummer>;')." & vbLf & vbLf & _
                      "E-Mail-Entwurf trotzdem erstellen?", vbYesNo + vbExclamation + vbDefaultButton2, TOOL_NAME) <> vbYes Then Exit Sub
        End If
    End If
    ' Gutschrift nach § 14 Abs. 2 Satz 2 UStG (389): eigener Betreff und Text (optionale Zeilen
    ' "Betreff Gutschrift" und "Text Gutschrift" im Blatt Mailvorlage, sonst der Standard)
    If IstSelbstGutschrift() Then
        betreff = VorlageWert("Betreff Gutschrift")
        If Len(betreff) = 0 Then betreff = STANDARD_BETREFF_GUTSCHRIFT
        text = VorlageWert("Text Gutschrift")
        If Len(text) = 0 Then text = StandardTextGutschrift()
    End If
    If original Then text = OhneEAbsatz(text)  ' Original-PDF ist keine E-Rechnung
    betreff = PlatzhalterErsetzen(betreff)
    text = OhneLeereAngaben(PlatzhalterErsetzen(text))
    If UCase$(EinstellungOderLeer("E-Rechnung-Adapter")) = "STUB" And Not original Then
        betreff = "TEST - keine gültige E-Rechnung - " & betreff
    End If

    On Error Resume Next
    Set ol = GetObject(, "Outlook.Application")
    If ol Is Nothing Then Set ol = CreateObject("Outlook.Application")
    On Error GoTo Fehler
    If ol Is Nothing Then
        Err.Raise vbObjectError + 40, , "Outlook konnte nicht gestartet werden. Erforderlich ist das " & _
                                       "klassische Outlook für Windows (nicht das 'neue Outlook')."
    End If
    AbsenderListeAktualisieren ol               ' Auswahlliste im Blatt Mailvorlage auffrischen

    Set mail = ol.CreateItem(0)                 ' 0 = olMailItem
    With mail
        .To = an
        .CC = VorlageWert("CC")
        .BCC = VorlageWert("BCC")
        .Subject = betreff
        konto = VorlageWert("Absenderkonto")
        If Len(konto) > 0 Then KontoSetzen ol, mail, konto
        .Attachments.Add datei
        .Display                                ' Outlook fügt dabei die Standardsignatur ein
        If UCase$(VorlageWert("Signatur einfügen")) = "NEIN" Then
            .HTMLBody = "<html><body>" & TextAlsHtml(text) & "</body></html>"
        Else
            .HTMLBody = VorBodyEinfuegen(.HTMLBody, TextAlsHtml(text))
        End If
    End With

    Protokoll "Info", "E-Mail-Entwurf erstellt" & IIf(original, " (Original-PDF, keine E-Rechnung)", "") & _
                      IIf(Len(an) > 0, " an " & an, "") & ": " & betreff
    VerarbeitungMail CStr(Feld("f_RechNr").Value)
    ProduktAufruf "StapelMail"              ' TXT2E: Stapelfenster nachführen (modStapel)
    Exit Sub

Fehler:
    Dim fTxt As String
    fTxt = FehlerMitHinweis(Err.Number, Err.Description)
    Protokoll "Fehler", "E-Mail: " & fTxt
    MsgBox "E-Mail konnte nicht erstellt werden:" & vbLf & fTxt, vbExclamation, TOOL_NAME
End Sub

' Legt das Blatt "Mailvorlage" mit einer Standardvorlage an, falls es fehlt.
Public Sub MailvorlageSicherstellen()
    Dim ws As Worksheet, i As Long, zeilen As Variant, vorher As Object
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(BLATT_MAILVORLAGE)
    On Error GoTo 0
    If Not ws Is Nothing Then
        BetreffREWESicherstellen ws
        Exit Sub
    End If

    Set vorher = ActiveSheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.name = BLATT_MAILVORLAGE
    zeilen = Array( _
        Array("Feld", "Inhalt", "Hinweis"), _
        Array("Betreff", "Rechnung {Rechnungsnummer} vom {Rechnungsdatum}", "Platzhalter siehe unten"), _
        Array("Text", "", "Zeilenumbruch in der Zelle mit Alt+Eingabe"), _
        Array("Text REWE", "", "Text für REWE-Empfänger: ohne Rechnungsdaten (REWE: keine buchungsrelevanten Inhalte)"), _
        Array("Betreff REWE", STANDARD_BETREFF_REWE, HINWEIS_BETREFF_REWE), _
        Array("CC", "", "optional, mehrere Adressen mit ; trennen"), _
        Array("BCC", "", "optional, z. B. eigene Adresse für die Ablage"), _
        Array("Signatur einfügen", "Ja", "Ja = Outlook-Standardsignatur unter dem Text, Nein = ohne"), _
        Array("Absenderkonto", "", "optional: Absender-Adresse, z. B. rechnung@firma.de. Auswahl = Konten aus Outlook; " & _
              "gemeinsames Postfach eintippen (Recht 'Senden als' nötig). Leer = Standardkonto"), _
        Array("", "", ""), _
        Array("Platzhalter", "{Rechnungsnummer} {Rechnungsdatum} {Betrag} {Faellig} {Zahlungsbedingung} " & _
              "{Kundennummer} {Kunde} {Lieferort} {Lieferschein} {Absender} {Dateiname} {Kreditorennummer}", ""))
    For i = 0 To UBound(zeilen)
        ws.Cells(i + 1, 1).Resize(1, 3).Value = zeilen(i)
    Next i
    ws.Cells(3, 2).Value = StandardText()      ' einzeln, da länger als 255 Zeichen
    ws.Cells(4, 2).Value = StandardTextREWE()
    With ws.Range("A1:C1")
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = RGB(122, 74, 18)
    End With
    ws.Columns(1).ColumnWidth = 20
    ws.Columns(2).ColumnWidth = 90
    ws.Columns(3).ColumnWidth = 55
    ws.Range("B2:B9").Interior.Color = RGB(255, 248, 225)
    ws.Range("B2:B11").WrapText = True
    ws.Range("A1:C11").VerticalAlignment = xlTop
    ws.Range("C2:C11").Font.Italic = True
    ws.Range("C2:C11").Font.Color = RGB(119, 119, 119)
    ws.Rows(3).AutoFit
    ws.Rows(4).AutoFit
    If Not vorher Is Nothing Then vorher.Activate
    Protokoll "Info", "Blatt '" & BLATT_MAILVORLAGE & "' mit Standardvorlage angelegt."
End Sub

' Ältere Mappen (vor PDF2E 1.49.0 / XL2E 1.40.0 / TXT2E 1.21.0): Zeile "Betreff REWE"
' unter "Text REWE" (sonst unter "Betreff") einfügen, damit der Anwender sie sieht
Private Sub BetreffREWESicherstellen(ByVal ws As Worksheet)
    Dim c As Range, z As Long
    If Not ws.Columns(1).Find(What:="Betreff REWE", LookIn:=xlValues, LookAt:=xlWhole) Is Nothing Then Exit Sub
    Set c = ws.Columns(1).Find(What:="Text REWE", LookIn:=xlValues, LookAt:=xlWhole)
    If c Is Nothing Then Set c = ws.Columns(1).Find(What:="Betreff", LookIn:=xlValues, LookAt:=xlWhole)
    If c Is Nothing Then z = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1 Else z = c.Row + 1
    On Error GoTo Fehler
    If DatenAktiv() Then
        ' Backend (Mehrplatz): keine Zeile einfügen. Das Einfügen wertet das Blatt als
        ' "Zeile mit Excel eingefügt", lädt neu (Zeile wieder weg) und meldet das bei
        ' jeder E-Mail. Stattdessen unten anfügen, in einem Schritt, damit die Zeile
        ' gespeichert wird (ab PDF2E 1.61.4 / XL2E 1.53.4 / TXT2E 1.33.4).
        z = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
        ws.Cells(z, 1).Resize(1, 3).Value = Array("Betreff REWE", STANDARD_BETREFF_REWE, HINWEIS_BETREFF_REWE)
    Else
        If Not c Is Nothing Then ws.Rows(z).Insert
        ws.Cells(z, 1).Value = "Betreff REWE"
        ws.Cells(z, 2).Value = STANDARD_BETREFF_REWE
        ws.Cells(z, 3).Value = HINWEIS_BETREFF_REWE
    End If
    ws.Rows(z).AutoFit
    Protokoll "Info", "Blatt '" & BLATT_MAILVORLAGE & "': Zeile 'Betreff REWE' ergänzt (" & STANDARD_BETREFF_REWE & ")."
    Exit Sub
Fehler:
    ' Blatt geschützt o. ä.: dann gilt der eingebaute Standard
    Protokoll "Info", "Zeile 'Betreff REWE' konnte nicht ergänzt werden (" & Err.Description & "); es gilt " & STANDARD_BETREFF_REWE
End Sub

' Kreditorennummer der Brauerei bei REWE (Einstellung "REWE Kreditorennummer").
' REWE verlangt sie zehnstellig: reine Ziffernfolgen werden mit Nullen aufgefüllt.
Public Function KreditorennummerREWE() As String
    Dim s As String
    s = Replace(Trim$(EinstellungOderLeer("REWE Kreditorennummer")), " ", "")
    If Len(s) > 0 And Len(s) < 10 And Not (s Like "*[!0-9]*") Then s = Right$(String$(10, "0") & s, 10)
    KreditorennummerREWE = s
End Function

Private Function StandardText() As String
    StandardText = "Sehr geehrte Damen und Herren," & vbLf & vbLf & _
        "anbei erhalten Sie unsere Rechnung Nr. {Rechnungsnummer} vom {Rechnungsdatum} über {Betrag} EUR." & vbLf & vbLf & _
        "Die Rechnung ist eine E-Rechnung im ZUGFeRD-Format: Die PDF-Datei enthält zusätzlich die " & _
        "maschinenlesbaren Rechnungsdaten und kann direkt in Ihre Buchhaltung übernommen werden." & vbLf & vbLf & _
        "Zahlungsbedingung: {Zahlungsbedingung}" & vbLf & _
        "Fällig am: {Faellig}" & vbLf & _
        "Lieferung an: {Lieferort}" & vbLf & _
        "Ihre Kundennummer: {Kundennummer}" & vbLf & vbLf & _
        "Mit freundlichen Grüßen" & vbLf & _
        "{Absender}"
End Function

Private Function VorlageWert(ByVal schluessel As String) As String
    Dim c As Range
    Set c = ThisWorkbook.Worksheets(BLATT_MAILVORLAGE).Columns(1).Find( _
        What:=schluessel, LookIn:=xlValues, LookAt:=xlWhole)
    If Not c Is Nothing Then VorlageWert = Trim$(CStr(c.Offset(0, 1).Value))
End Function

Private Function PlatzhalterErsetzen(ByVal s As String) As String
    Dim bedingung As String
    bedingung = Zahlungsbedingung()         ' bei Lastschrift der Einzugshinweis

    s = Replace(s, "{Rechnungsnummer}", CStr(Feld("f_RechNr").Value))
    s = Replace(s, "{Rechnungsdatum}", DatumText(Feld("f_RechDatum").Value))
    s = Replace(s, "{Betrag}", Format$(Zahlbetrag(), "#,##0.00"))
    s = Replace(s, "{Faellig}", DatumText(FaelligAm()))
    s = Replace(s, "{Zahlungsbedingung}", bedingung)
    s = Replace(s, "{Kundennummer}", CStr(Feld("f_KundenNr").Value))
    s = Replace(s, "{Kunde}", CStr(Feld("f_KName").Value))
    s = Replace(s, "{Lieferort}", CStr(Feld("f_LName").Value))
    s = Replace(s, "{Lieferschein}", CStr(Feld("f_LSNr").Value))
    s = Replace(s, "{Absender}", Stamm("Name"))
    s = Replace(s, "{Kreditorennummer}", KreditorennummerREWE())
    s = Replace(s, "{Dateiname}", Mid$(CStr(Feld("f_Ausgabedatei").Value), InStrRev(CStr(Feld("f_Ausgabedatei").Value), "\") + 1))
    PlatzhalterErsetzen = s
End Function

' Mailtext für Gutschriften nach § 14 Abs. 2 Satz 2 UStG (Typ 389, z. B. Treueaktion)
Private Function StandardTextGutschrift() As String
    StandardTextGutschrift = "Sehr geehrte Damen und Herren," & vbLf & vbLf & _
        "anbei erhalten Sie unsere Gutschrift Nr. {Rechnungsnummer} vom {Rechnungsdatum} über {Betrag} EUR." & vbLf & _
        "Den Betrag überweisen wir auf Ihr Konto." & vbLf & vbLf & _
        "Die Gutschrift ist eine E-Rechnung im ZUGFeRD-Format: Die PDF-Datei enthält zusätzlich die " & _
        "maschinenlesbaren Daten und kann direkt in Ihre Buchhaltung übernommen werden." & vbLf & vbLf & _
        "Mit freundlichen Grüßen" & vbLf & _
        "{Absender}"
End Function

' Neutraler Mailtext für REWE: nur Anrede, Hinweis auf die E-Rechnung, Gruß
Private Function StandardTextREWE() As String
    StandardTextREWE = "Sehr geehrte Damen und Herren," & vbLf & vbLf & _
        "anbei erhalten Sie unsere E-Rechnung im ZUGFeRD-Format." & vbLf & vbLf & _
        "Mit freundlichen Grüßen" & vbLf & _
        "{Absender}"
End Function

' Entfernt Betrag, Fälligkeit und Zahlungsbedingung aus einer Vorlage (vor dem
' Ersetzen der Platzhalter). "über {Betrag} EUR" wird aus dem Satz gestrichen,
' jede andere Zeile mit einem dieser Platzhalter entfällt ganz.
Private Function OhneBuchungsangaben(ByVal s As String) As String
    Dim zeilen() As String, i As Long, z As String, erg As String, vorher As String, re As Object

    s = Replace(Replace(s, vbCrLf, vbLf), vbCr, vbLf)
    vorher = s
    Set re = NeuesRegex("\s*(über|in Höhe von)\s+\{Betrag\}\s*(EUR|Euro|€)?")
    re.Global = True
    s = re.Replace(s, "")
    zeilen = Split(s, vbLf)
    For i = 0 To UBound(zeilen)
        z = zeilen(i)
        If InStr(z, "{Betrag}") = 0 And InStr(z, "{Faellig}") = 0 And InStr(z, "{Zahlungsbedingung}") = 0 Then
            erg = erg & z & vbLf
        End If
    Next i
    If Len(erg) > 0 Then erg = Left$(erg, Len(erg) - 1)
    Do While InStr(erg, vbLf & vbLf & vbLf) > 0             ' doppelte Leerzeilen zusammenfassen
        erg = Replace(erg, vbLf & vbLf & vbLf, vbLf & vbLf)
    Loop
    If erg <> vorher Then Protokoll "Info", "REWE: Betrag, Fälligkeit und Zahlungsbedingung aus der Mail weggelassen."
    OhneBuchungsangaben = erg
End Function

Private Function DatumText(ByVal v As Variant) As String
    If IsDate(v) Then DatumText = Format$(v, "dd.mm.yyyy")
End Function

' Klartext in HTML umwandeln (Sonderzeichen maskieren, Zeilenumbrüche erhalten)
' Absätze (durch Leerzeile getrennt), die die E-Rechnung/ZUGFeRD beschreiben,
' entfernen: bei der Mail mit der Original-PDF stimmen sie nicht
Private Function OhneEAbsatz(ByVal s As String) As String
    Dim teile As Variant, i As Long, erg As String
    s = Replace(Replace(s, vbCrLf, vbLf), vbCr, vbLf)
    teile = Split(s, vbLf & vbLf)
    For i = 0 To UBound(teile)
        If InStr(1, teile(i), "ZUGFeRD", vbTextCompare) = 0 And InStr(1, teile(i), "E-Rechnung", vbTextCompare) = 0 Then
            If Len(erg) > 0 Then erg = erg & vbLf & vbLf
            erg = erg & teile(i)
        End If
    Next i
    OhneEAbsatz = erg
End Function

' Zeilen der Form "Bezeichnung:" ohne Wert entfernen (Platzhalter war leer,
' z. B. "Lieferung an:" bei einer Barrechnung)
Private Function OhneLeereAngaben(ByVal s As String) As String
    Dim z As Variant, i As Long, erg As String, t As String, weiter As Boolean
    s = Replace(Replace(s, vbCrLf, vbLf), vbCr, vbLf)
    z = Split(s, vbLf)
    For i = 0 To UBound(z)
        t = Trim$(z(i))
        If Not (Len(t) > 1 And Len(t) <= 40 And Right$(t, 1) = ":" And InStr(t, ":") = Len(t)) Then
            If weiter Then erg = erg & vbLf
            erg = erg & z(i)
            weiter = True
        End If
    Next i
    OhneLeereAngaben = erg
End Function

Private Function TextAlsHtml(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    s = Replace(s, vbLf, "<br>")
    TextAlsHtml = "<div style=""font-family:Calibri,Arial,sans-serif;font-size:11pt"">" & s & "</div><br>"
End Function

' Text direkt hinter dem <body>-Tag einfügen, damit die Signatur darunter bleibt
Private Function VorBodyEinfuegen(ByVal html As String, ByVal einfuegen As String) As String
    Dim p As Long
    p = InStr(1, html, "<body", vbTextCompare)
    If p > 0 Then p = InStr(p, html, ">")
    If p > 0 Then
        VorBodyEinfuegen = Left$(html, p) & einfuegen & Mid$(html, p + 1)
    Else
        VorBodyEinfuegen = einfuegen & html
    End If
End Function

' Absender setzen: Ist die Adresse ein eigenes Konto im Outlook-Profil, wird
' dieses Konto verwendet. Sonst wird im Namen der Adresse gesendet (gemeinsames
' Postfach, z. B. rechnung@firma.de). Dafür braucht der Benutzer in Exchange bzw.
' Microsoft 365 das Recht "Senden als" oder "Senden im Auftrag von".
Private Sub KontoSetzen(ByVal ol As Object, ByVal mail As Object, ByVal adresse As String)
    Dim acc As Object
    For Each acc In ol.Session.Accounts
        If LCase$(acc.SmtpAddress) = LCase$(adresse) Then
            Set mail.SendUsingAccount = acc
            Exit Sub
        End If
    Next acc
    mail.SentOnBehalfOfName = adresse
    Protokoll "Info", "Absender '" & adresse & "' ist kein eigenes Outlook-Konto: Versand im Namen dieses Postfachs. " & _
                      "Ohne das Recht 'Senden als' meldet der Mailserver nach dem Senden einen Fehler."
End Sub

' Makro: Absender-Auswahlliste im Blatt Mailvorlage aus Outlook füllen
Public Sub OutlookAbsenderLesen()
    Dim ol As Object
    MailvorlageSicherstellen
    On Error Resume Next
    Set ol = GetObject(, "Outlook.Application")
    If ol Is Nothing Then Set ol = CreateObject("Outlook.Application")
    On Error GoTo 0
    If ol Is Nothing Then
        MsgBox "Outlook konnte nicht gestartet werden.", vbExclamation, TOOL_NAME
        Exit Sub
    End If
    AbsenderListeAktualisieren ol
    MsgBox "Die Outlook-Konten stehen jetzt im Blatt '" & BLATT_MAILVORLAGE & "' zur Auswahl " & _
           "beim Feld 'Absenderkonto'.", vbInformation, TOOL_NAME
End Sub

' Schreibt die Adressen aller Outlook-Konten in Spalte E des Blatts Mailvorlage
' und hängt sie als Auswahlliste an das Feld "Absenderkonto". Eigene Eingaben
' (z. B. ein gemeinsames Postfach) bleiben erlaubt.
Private Sub AbsenderListeAktualisieren(ByVal ol As Object)
    Dim ws As Worksheet, c As Range, acc As Object, n As Long
    On Error GoTo Ende
    Set ws = ThisWorkbook.Worksheets(BLATT_MAILVORLAGE)
    Set c = ws.Columns(1).Find(What:="Absenderkonto", LookIn:=xlValues, LookAt:=xlWhole)
    If c Is Nothing Then Exit Sub
    ws.Range("E1:E50").ClearContents
    ws.Range("E1").Value = "Outlook-Konten (Auswahl)"
    ws.Range("E1").Font.Bold = True
    For Each acc In ol.Session.Accounts
        If Len(acc.SmtpAddress) > 0 And n < 49 Then
            n = n + 1
            ws.Cells(n + 1, 5).Value = acc.SmtpAddress
        End If
    Next acc
    ws.Columns(5).ColumnWidth = 34
    With c.Offset(0, 1).Validation
        .Delete
        If n > 0 Then
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, _
                 Formula1:="='" & BLATT_MAILVORLAGE & "'!$E$2:$E$" & (n + 1)
            .IgnoreBlank = True
            .ShowError = False                  ' andere Adresse eintippen bleibt erlaubt
        End If
    End With
Ende:
End Sub
