Attribute VB_Name = "modHilfen"
'==============================================================================
' Hilfsfunktionen: Einstellungen, Feldzugriff, Zahlen/Datumswerte, RegExp
'==============================================================================
Option Explicit

Public Const BLATT_RECHNUNG As String = "Rechnung"
Public Const BLATT_POSITIONEN As String = "Positionen"
Public Const BLATT_PROTOKOLL As String = "Protokoll"
Public Const BLATT_ARBEITSPLATZ As String = "Arbeitsplatz"

' Spalten im Blatt "Positionen"
Public Const SP_TYP As Long = 1
Public Const SP_ARTNR As Long = 2
Public Const SP_BEZ As Long = 3
Public Const SP_MENGE As Long = 4
Public Const SP_EINHEIT As Long = 5
Public Const SP_PREIS As Long = 6
Public Const SP_BETRAG As Long = 7
Public Const SP_USTSATZ As Long = 8
Public Const SP_USTKAT As Long = 9
Public Const SP_INFO As Long = 10

' Länderkennzeichen für USt-IdNr. (UStIdFehler)
Private Const UST_PRAEFIXE As String = " AT BE BG CY CZ DE DK EE EL ES FI FR HR HU IE IT LT LU LV MT NL PL PT RO SE SI SK XI CH GB NO LI "

' Gutschrift im Sinne von § 14 Abs. 2 Satz 2 UStG (Abrechnung durch den Leistungsempfänger,
' BT-3 = 389, ab PDF2E 1.55.0 / XL2E 1.47.0 / TXT2E 1.27.0): Zahlungsbedingung (BT-20)
Public Const GUTSCHRIFT_ZAHLTEXT As String = "Gutschrift: Wir überweisen den Betrag auf Ihr Konto."
' ohne Kunden-IBAN: Verrechnung mit Rechnungen der Brauerei (ab 1.55.1 / 1.47.1 / 1.27.1)
Public Const GUTSCHRIFT_VERRECHNUNGSTEXT As String = "Gutschrift: Der Betrag wird mit unseren Rechnungen an Sie verrechnet."

' UN/ECE-Einheiten, die der Smart-Tools-Adapter kennt (modAdapterSmartTools.EinheitCode).
' Für Prüfen und Einrichtung prüfen; bei einer neuen Einheit beide Stellen ergänzen.
' Registry-Bereich für den zuletzt benutzten Ordner der Dateiauswahl (je Windows-Benutzer, ab PDF2E 1.61.8)
Private Const REG_PFADE As String = "Pfade"
Private Const REG_LETZTER_ORDNER As String = "Dateiauswahl"
Public Const EINHEITEN_ERLAUBT As String = " C62 H87 XCR XCS XBO XKG XPX HLT DAY LTR KGM TNE LS "

' Laufende Aktion einer Schaltfläche (AktionBeginnen/AktionBeenden): verhindert
' einen zweiten Start, solange die erste noch läuft (Doppelklick, Ablagefenster)
Private mAktion As String
Private mAktionSeit As Date

' Stapelprüfung mit bedienbaren Fenstern (ExcelSperren/ExcelEntsperren, ab PDF2E
' 1.64.16 / XL2E 1.56.15 / TXT2E 1.36.16): Excel nimmt keine Eingaben an, Stapel-
' und Ablagefenster lassen sich verschieben und in der Größe ändern
Private mExcelGesperrt As Boolean
Private mWaechterZeit As Date       ' geplanter OnTime-Zeitpunkt des Wächters (0 = keiner)
Private mLetzteFreigabe As Single   ' Timer beim letzten DoEvents (KurzFreigeben)
Private Const WAECHTER_SEKUNDEN As Long = 5
Private Const FREIGABE_ABSTAND As Single = 0.1      ' Sekunden zwischen zwei DoEvents

' Liest eine Einstellung. Reihenfolge:
'   1. Blatt "Arbeitsplatz" (von der Starter-Mappe gesetzt, z. B. Backend-Pfad)
'   2. Blatt "Einstellungen", Zeile mit Spalte D (Arbeitsplatz) = Computername
'   3. Blatt "Einstellungen", Zeile mit leerer Spalte D (gilt für alle Plätze)
Public Function Einstellung(ByVal schluessel As String) As String
    Dim v As String, ws As Worksheet, z As Long, platz As String, zAlle As Long, zPlatz As Long
    v = PlatzWert(schluessel)
    If v <> vbNullChar And Len(v) > 0 Then Einstellung = v: Exit Function

    Set ws = ThisWorkbook.Worksheets("Einstellungen")
    platz = UCase$(Environ$("COMPUTERNAME"))
    For z = 2 To LetzteZeile(ws, 1)
        If Trim$(CStr(ws.Cells(z, 1).Value)) = schluessel Then
            v = UCase$(Trim$(CStr(ws.Cells(z, 4).Value)))
            If Len(v) = 0 Then
                If zAlle = 0 Then zAlle = z
            ElseIf v = platz Then
                zPlatz = z
                Exit For
            End If
        End If
    Next z
    If zPlatz > 0 Then z = zPlatz Else z = zAlle
    If z = 0 Then Err.Raise vbObjectError + 1, , "Eintrag '" & schluessel & "' fehlt im Blatt 'Einstellungen'."
    Einstellung = Trim$(CStr(ws.Cells(z, 2).Value))
End Function

' Wert aus dem Blatt "Arbeitsplatz"; vbNullChar, wenn Blatt oder Eintrag fehlt
Public Function PlatzWert(ByVal schluessel As String) As String
    Dim ws As Worksheet, z As Long
    PlatzWert = vbNullChar
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(BLATT_ARBEITSPLATZ)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    z = ZeileMitSchluessel(ws, schluessel)               ' auch bei gesetztem Filter (ab 1.64.5)
    If z > 0 Then PlatzWert = Trim$(CStr(ws.Cells(z, 2).Value))
End Function

' Liest einen Wert aus dem Blatt "Brauerei" (Spalte A = Schlüssel, B = Wert)
Public Function Stamm(ByVal schluessel As String) As String
    Stamm = SchluesselWert("Brauerei", schluessel)
End Function

Private Function SchluesselWert(ByVal blatt As String, ByVal schluessel As String) As String
    Dim z As Long
    z = TabellenZeile(blatt, schluessel)                 ' auch bei gesetztem Filter (ab 1.64.5)
    If z = 0 Then Err.Raise vbObjectError + 1, , "Eintrag '" & schluessel & "' fehlt im Blatt '" & blatt & "'."
    SchluesselWert = Trim$(CStr(ThisWorkbook.Worksheets(blatt).Cells(z, 2).Value))
End Function

' Zelle eines benannten Feldes im Blatt "Rechnung" (Namen beginnen mit f_)
Public Function Feld(ByVal name As String) As Range
    Set Feld = ThisWorkbook.Names(name).RefersToRange
End Function

' Gibt es den Namen (Feld) in der Mappe? Ältere Mappen haben neuere Felder evtl. noch nicht.
Public Function NameVorhanden(ByVal name As String) As Boolean
    Dim n As Object
    On Error Resume Next
    Set n = ThisWorkbook.Names(name)
    NameVorhanden = (Err.Number = 0)
    On Error GoTo 0
End Function

'------------------------------------------------------------------------------
' USt-IdNr. (BT-31, BT-48): EN 16931 verlangt ein Länderkennzeichen (BR-CO-09)
'------------------------------------------------------------------------------

' Leerzeichen, Punkte, Bindestriche und Schrägstriche entfernen, Großbuchstaben
Public Function UStIdBereinigt(ByVal ustId As Variant) As String
    Dim s As String, z As Variant
    If IsError(ustId) Or IsNull(ustId) Then Exit Function
    s = UCase$(CStr(ustId))
    For Each z In Array(" ", ".", "-", "/", Chr$(160), vbTab)
        s = Replace(s, CStr(z), "")
    Next z
    UStIdBereinigt = s
End Function

' Leer = in Ordnung (oder keine USt-IdNr.), sonst verständliche Fehlermeldung.
' Erwartet die bereinigte Form (UStIdBereinigt).
Public Function UStIdFehler(ByVal ustId As String) As String
    If Len(ustId) = 0 Then Exit Function
    If Not ustId Like "[A-Z][A-Z]*" Then
        UStIdFehler = "'" & ustId & "' hat kein Länderkennzeichen. Eine USt-IdNr. beginnt mit dem Land, z. B. DE123456789. " & _
                      "Eine Steuernummer gehört nicht in dieses Feld. Ist keine USt-IdNr. bekannt, das Feld leer lassen."
    ElseIf InStr(UST_PRAEFIXE, " " & Left$(ustId, 2) & " ") = 0 Then
        UStIdFehler = "'" & ustId & "': Länderkennzeichen '" & Left$(ustId, 2) & "' ist unbekannt (Griechenland: EL statt GR)."
    ElseIf Left$(ustId, 2) = "DE" And Not ustId Like "DE#########" Then
        UStIdFehler = "'" & ustId & "': Eine deutsche USt-IdNr. besteht aus DE und 9 Ziffern."
    ElseIf Len(ustId) < 4 Or Len(ustId) > 14 Then
        UStIdFehler = "'" & ustId & "' hat nicht die Länge einer USt-IdNr."
    End If
End Function

' Eingabe im Blatt "Empfaenger", Spalte D (USt-IdNr.): sofort bereinigen und prüfen
Public Sub UStIdEingabePruefen(ByVal sh As Object, ByVal target As Range)
    Dim bereich As Range, c As Range, neu As String, meldung As String
    If sh.Name <> "Empfaenger" Then Exit Sub
    Set bereich = Intersect(target, sh.Range(sh.Cells(2, 4), sh.Cells(sh.Rows.Count, 4)))
    If bereich Is Nothing Then Exit Sub
    If bereich.Cells.Count > 50 Then Exit Sub            ' großes Einfügen: Prüfung beim Einlesen
    For Each c In bereich.Cells
        If Not IsError(c.Value) Then
            neu = UStIdBereinigt(c.Value)
            If neu <> CStr(c.Value) Then
                Application.EnableEvents = False
                c.NumberFormat = "@"
                c.Value = neu
                Application.EnableEvents = True
            End If
            meldung = UStIdFehler(neu)
            If Len(meldung) > 0 Then
                MsgBox "Empfänger " & sh.Cells(c.Row, 1).Value & " (Zeile " & c.Row & "), USt-IdNr.:" & vbLf & meldung, _
                       vbExclamation, TOOL_NAME
            End If
        End If
    Next c
End Sub

' SEPA-Lastschrift laut Quellrechnung (Felder f_Mandat, f_GlaeubigerId, f_Einzug)
Public Function IstLastschrift() As Boolean
    If NameVorhanden("f_Mandat") Then IstLastschrift = Len(Trim$(CStr(Feld("f_Mandat").Value))) > 0
End Function

' Zahlungsart Lastschrift (BT-81 = 59): SEPA-Lastschrift laut Rechnung (Mandat) oder
' Zahlungskondition, deren Bezeichnung oder Text "Lastschrift" enthält (ab 1.26.0).
' Sonst Überweisung (58) mit dem Bankkonto aus dem Blatt "Bankkonten".
Public Function ZahlungPerLastschrift() As Boolean
    ZahlungPerLastschrift = IstLastschrift() Or KonditionLastschrift()
End Function

' Zahlungskondition der Rechnung (f_Kondition) ist eine Lastschrift
Public Function KonditionLastschrift() As Boolean
    Dim kz As Long, ws As Worksheet
    kz = TabellenZeile("Zahlungskonditionen", CStr(Feld("f_Kondition").Value))
    If kz = 0 Then Exit Function
    Set ws = ThisWorkbook.Worksheets("Zahlungskonditionen")
    KonditionLastschrift = InStr(1, CStr(ws.Cells(kz, 1).Value) & " " & CStr(ws.Cells(kz, 2).Value), "Lastschrift", vbTextCompare) > 0
End Function

' Gläubiger-ID für die Lastschrift (BT-90): von der Rechnung, sonst Blatt "Brauerei",
' Zeile "Gläubiger-ID" (optional)
Public Function GlaeubigerId() As String
    If NameVorhanden("f_GlaeubigerId") Then GlaeubigerId = Trim$(CStr(Feld("f_GlaeubigerId").Value))
    If Len(GlaeubigerId) = 0 Then GlaeubigerId = Trim$(StammOderLeer("Gläubiger-ID"))
End Function

' Freitext mit allen Lieferscheinen (Feld f_Lieferscheine), nur ab zwei
' Lieferscheinen; bei einem genügen BT-16 und BT-72. Leer = keiner/einer.
' Ab XL2E 1.42.0: Sofortrechnungen (Fiedler, Programm 200) haben neben der
' Lieferscheinnummer eine eigene Auftragsnummer ("523 vom 30.11.2026 (Auftrag
' 16121)"); dann steht der Freitext auch bei einem einzigen Lieferschein.
Public Function LieferscheinText() As String
    Dim t As String
    If Not NameVorhanden("f_Lieferscheine") Then Exit Function
    t = Trim$(CStr(Feld("f_Lieferscheine").Value))
    If InStr(t, ";") > 0 Then
        LieferscheinText = "Lieferscheine: " & t
    ElseIf InStr(1, t, "Auftrag", vbTextCompare) > 0 Then
        LieferscheinText = "Lieferschein: " & t
    End If
End Function

' Kundennummer in einer Liste aus einer Einstellung ("1-5; 10000" oder "1,2,3"):
' Einzelnummern und Bereiche von-bis, getrennt durch Komma oder Semikolon.
Public Function NummerInListe(ByVal nr As String, ByVal liste As String) As Boolean
    Dim teile As Variant, x As Variant, vb As Variant
    nr = Trim$(nr)
    If Len(nr) = 0 Or Len(Trim$(liste)) = 0 Then Exit Function
    teile = Split(Replace(liste, ";", ","), ",")
    For Each x In teile
        x = Replace(Trim$(CStr(x)), " ", "")
        If InStr(x, "-") > 1 Then
            vb = Split(x, "-")
            If IsNumeric(vb(0)) And IsNumeric(vb(1)) And IsNumeric(nr) Then
                If CDbl(nr) >= CDbl(vb(0)) And CDbl(nr) <= CDbl(vb(1)) Then NummerInListe = True: Exit Function
            End If
        ElseIf x = nr Then
            NummerInListe = True: Exit Function
        End If
    Next x
End Function

' Interne Belege ohne E-Rechnung (ab PDF2E 1.51.0 / XL2E 1.42.0 / TXT2E 1.23.0,
' Fiedler 14.12.2026): Abfüllung, Untergang, Vernichtung, Haustrunk, eigene Halle,
' Barverkauf-Tagesbeleg ("nicht versenden"). Kundennummern in der Einstellung
' "Kundennummern ohne E-Rechnung", z. B. "1-5; 10000". Kein Käufer, keine Datei,
' keine Mail; im Stapel gilt der Beleg als erledigt.
Public Function OhneERechnung() As Boolean
    On Error Resume Next
    OhneERechnung = NummerInListe(CStr(Feld("f_KundenNr").Value), EinstellungOderLeer("Kundennummern ohne E-Rechnung"))
End Function

' Leitweg-ID öffentlicher Auftraggeber (Käuferreferenz BT-10). Sie steht im Blatt
' "Empfaenger" in der Spalte "ZR-Nummer" (dieselbe Käuferreferenz wie bei G5) und
' wird an ihrer Form erkannt: Grobadressierung (Ziffern), optional
' Feinadressierung, Prüfziffer (2 Ziffern), getrennt durch Bindestriche, z. B.
' 14521-LK01-48. Leer = keine Leitweg-ID.
' IBAN formal gültig: Länderkennzeichen, Länge 15-34, Prüfziffer Mod 97 (ab 1.44.0)
Public Function IbanGueltig(ByVal iban As String) As Boolean
    Dim s As String, i As Long, c As String, r As Long, z As String
    s = UCase$(Replace(Trim$(iban), " ", ""))
    If Len(s) < 15 Or Len(s) > 34 Then Exit Function
    If Not s Like "[A-Z][A-Z]##*" Then Exit Function
    s = Mid$(s, 5) & Left$(s, 4)
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c Like "#" Then
            z = c
        ElseIf c Like "[A-Z]" Then
            z = CStr(Asc(c) - 55)
        Else
            Exit Function
        End If
        r = CLng((CStr(r) & z)) Mod 97
    Next i
    IbanGueltig = (r = 1)
End Function

Public Function LeitwegId() As String
    Dim v As String
    v = UCase$(Replace(EmpfaengerZRNummer(), " ", ""))
    If IstLeitwegForm(v) Then LeitwegId = v
End Function

Public Function IstLeitwegForm(ByVal v As String) As Boolean
    IstLeitwegForm = NeuesRegex("^\d{2,12}(-[A-Z0-9]{1,30})?-\d{2}$").Test(UCase$(v))
End Function

' Prüfziffer der Leitweg-ID nach ISO/IEC 7064 Mod 97-10 (wie IBAN): Buchstaben
' A=10 ... Z=35, "00" anhängen, Prüfziffer = 98 - (Zahl mod 97).
Public Function LeitwegPruefzifferOk(ByVal v As String) As Boolean
    Dim kern As String, i As Long, c As String, ziffern As String, rest As Long, pz As Long
    v = UCase$(Replace(v, " ", ""))
    If Not IstLeitwegForm(v) Then Exit Function
    pz = CLng(Right$(v, 2))
    kern = Replace(Left$(v, Len(v) - 3), "-", "")
    For i = 1 To Len(kern)
        c = Mid$(kern, i, 1)
        If c Like "#" Then ziffern = ziffern & c Else ziffern = ziffern & CStr(Asc(c) - 55)
    Next i
    ziffern = ziffern & "00"
    For i = 1 To Len(ziffern)
        rest = (rest * 10 + CLng(Mid$(ziffern, i, 1))) Mod 97
    Next i
    LeitwegPruefzifferOk = (98 - rest = pz)
End Function

' Mandatsreferenz (BT-89), leer = unbekannt
Public Function Mandatsreferenz() As String
    If NameVorhanden("f_Mandat") Then Mandatsreferenz = Trim$(CStr(Feld("f_Mandat").Value))
End Function

' Rundungsbetrag (BT-114, Feld f_Rundung): nur bei Rechnungen mit Bruttobeträgen
' ("ENTHALTENE MWSt."), sonst leer. Ältere Mappen haben das Feld evtl. nicht.
Public Function BruttoBetraege() As Boolean
    If Not NameVorhanden("f_Rundung") Then Exit Function
    If IsError(Feld("f_Rundung").Value) Then BruttoBetraege = True: Exit Function   ' Prüfen meldet den Fehlerwert
    BruttoBetraege = Len(Trim$(CStr(Feld("f_Rundung").Value))) > 0
End Function

Public Function Rundung() As Currency
    If BruttoBetraege() Then Rundung = CCur(Feld("f_Rundung").Value)
End Function

' Zahlbetrag (BT-115) = Rechnungsbetrag (BT-112) + Rundungsbetrag (BT-114)
Public Function Zahlbetrag() As Currency
    Zahlbetrag = CCur(Feld("f_Brutto").Value) + Rundung()
End Function

' Gutschrift nach § 14 Abs. 2 Satz 2 UStG (Typ 389): die Brauerei rechnet über eine
' Leistung des Empfängers ab (z. B. Gratisware der Treueaktion beim Händler, Gessner
' 15.12.2026). In der E-Rechnung ist der Empfänger dann Verkäufer, die Brauerei Käuferin.
Public Function IstSelbstGutschrift() As Boolean
    On Error Resume Next
    IstSelbstGutschrift = (Trim$(CStr(Feld("f_RechArt").Value)) = "389")
End Function

' Fälligkeit (BT-9): bei Lastschrift das Einzugsdatum, sonst Rechnungsdatum + Zahlungsziel;
' bei einer Gutschrift (389) keine, die Brauerei zahlt selbst
Public Function FaelligAm() As Variant
    If IstSelbstGutschrift() Then FaelligAm = Empty: Exit Function
    FaelligAm = Feld("f_Faellig").Value
    If IstLastschrift() Then
        If IsDate(Feld("f_Einzug").Value) Then FaelligAm = Feld("f_Einzug").Value
    End If
End Function

' Zahlungsbedingung (BT-20): bei Lastschrift der Einzugshinweis, sonst der Text
' der Zahlungskondition aus dem Blatt "Zahlungskonditionen"
Public Function Zahlungsbedingung() As String
    Dim kz As Long, einzug As String
    If IstSelbstGutschrift() Then
        If Len(EmpfaengerKIBAN()) = 0 Then Zahlungsbedingung = GUTSCHRIFT_VERRECHNUNGSTEXT Else Zahlungsbedingung = GUTSCHRIFT_ZAHLTEXT
        Exit Function
    End If
    If IstLastschrift() Then
        If IsDate(Feld("f_Einzug").Value) Then einzug = " am " & Format$(Feld("f_Einzug").Value, "dd.mm.yyyy")
        Zahlungsbedingung = "Der Betrag wird per SEPA-Lastschrift" & einzug & " eingezogen (Mandatsreferenz " & _
            Trim$(CStr(Feld("f_Mandat").Value)) & ", Gläubiger-ID " & GlaeubigerId() & _
            "). Fällt der Termin auf ein Wochenende oder einen Feiertag, wird am nächstmöglichen Termin eingezogen."
        Exit Function
    End If
    kz = TabellenZeile("Zahlungskonditionen", CStr(Feld("f_Kondition").Value))
    If kz > 0 Then Zahlungsbedingung = CStr(ThisWorkbook.Worksheets("Zahlungskonditionen").Cells(kz, 2).Value)
End Function

' Deutsche Zahl in Currency umwandeln: "1.029,53" -> 1029,53 / "25,00-" -> -25
Public Function ZahlDE(ByVal s As String) As Currency
    Dim neg As Boolean
    s = Trim$(s)
    If Right$(s, 1) = "-" Then neg = True: s = Left$(s, Len(s) - 1)
    If Left$(s, 1) = "-" Then neg = True: s = Mid$(s, 2)
    s = Replace(s, ".", "")
    s = Replace(s, ",", ".")
    ZahlDE = CCur(Val(s))   ' Val ist unabhängig von den Ländereinstellungen
    If neg Then ZahlDE = -ZahlDE
End Function

' Kaufmännisch auf 2 Stellen runden (VBA-Round rundet "zur geraden Zahl")
Public Function RundenKfm(ByVal x As Currency) As Currency
    RundenKfm = Sgn(x) * Int(Abs(x) * 100 + 0.5) / 100
End Function

' "25.10.2026" oder "5.10.2026" -> Datum
Public Function DatumDE(ByVal s As String) As Date
    Dim t() As String
    t = Split(Trim$(s), ".")     ' auch "5.10.2026"
    DatumDE = DateSerial(CInt(t(2)), CInt(t(1)), CInt(t(0)))
End Function

' Neues RegExp-Objekt (VBScript-Engine, Late Binding)
Public Function NeuesRegex(ByVal muster As String) As Object
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = muster
    re.IgnoreCase = False
    re.Global = False
    re.MultiLine = False
    Set NeuesRegex = re
End Function

' Liefert das erste Match oder Nothing
Public Function Treffer(ByVal re As Object, ByVal text As String) As Object
    Dim m As Object
    Set m = re.Execute(text)
    If m.Count > 0 Then Set Treffer = m(0) Else Set Treffer = Nothing
End Function

' Meldung ins Blatt "Protokoll" schreiben
Public Sub Protokoll(ByVal art As String, ByVal meldung As String)
    Dim ws As Worksheet, z As Long
    Set ws = ThisWorkbook.Worksheets(BLATT_PROTOKOLL)
    z = LetzteZeile(ws, 1) + 1
    ws.Cells(z, 1).Value = Now
    ws.Cells(z, 2).Value = art
    ws.Cells(z, 3).Value = meldung
End Sub

' Zeile in einer Stammdatentabelle suchen (Spalte 1 = Schlüssel). 0 = nicht gefunden
' Ab PDF2E 1.61.10 / XL2E 1.53.8 / TXT2E 1.33.10 ohne Range.Find: Verglichen wird
' ohne Leerzeichen am Anfang/Ende und ohne Groß-/Kleinschreibung, so wie das
' Backend den Schlüssel speichert (modDaten.DbWert, eindeutiger Index). Vorher fand
' z. B. "12100 / Name / " (Sammelkundennummer, Rechnung ohne PLZ) die gespeicherte
' Zeile "12100 / Name /" nicht; der Empfänger wurde bei jeder Rechnung neu angelegt
' und das Backend meldete jedes Mal "... gibt es schon" (Saalfeld 22.12.2026).
' Find wertete außerdem * ? ~ als Platzhalter und übersprang ausgeblendete Zeilen.
Public Function TabellenZeile(ByVal blatt As String, ByVal schluessel As String) As Long
    TabellenZeile = ZeileMitSchluessel(ThisWorkbook.Worksheets(blatt), schluessel)
End Function

' Wie TabellenZeile, aber für ein beliebiges Blatt (auch Arbeitsplatz, Mailvorlage).
' Ab PDF2E 1.64.5 / XL2E 1.56.5 / TXT2E 1.36.5 statt Range.Find(LookIn:=xlValues),
' das vom Filter ausgeblendete Zeilen nicht durchsucht.
Public Function ZeileMitSchluessel(ByVal ws As Worksheet, ByVal schluessel As String) As Long
    Dim letzte As Long, werte As Variant, i As Long
    schluessel = Trim$(schluessel)
    If Len(schluessel) = 0 Then Exit Function
    If ws Is Nothing Then Exit Function
    letzte = LetzteZeile(ws, 1)
    If letzte = 1 Then
        ReDim werte(1 To 1, 1 To 1)
        werte(1, 1) = ws.Cells(1, 1).Value
    Else
        werte = ws.Range(ws.Cells(1, 1), ws.Cells(letzte, 1)).Value
    End If
    For i = 1 To letzte
        If Not IsError(werte(i, 1)) Then
            If StrComp(Trim$(CStr(werte(i, 1))), schluessel, vbTextCompare) = 0 Then ZeileMitSchluessel = i: Exit Function
        End If
    Next i
End Function

' Gesetzten AutoFilter merken und alle Zeilen zeigen (ab PDF2E 1.64.7 / XL2E 1.56.6 /
' TXT2E 1.36.7). Vor jedem Schreiben ganzer Bereiche (BlattLaden, Stapel leeren): Bei
' gesetztem Filter schreibt Excel ein Werte-Array nicht zeilengleich, ClearContents und
' Delete wirken nur auf sichtbare Zeilen (Franks Test 28.12.2026, Zeile 167).
' Rückgabe Empty = kein Filter aktiv; sonst für FilterWiederherstellen.
Public Function FilterAufheben(ByVal ws As Worksheet) As Variant
    Dim zustand As Variant, i As Long, n As Long, f As Object, c1 As Variant, c2 As Variant, op As Long, rng As Range
    On Error Resume Next
    If ws Is Nothing Then Exit Function
    If Not ws.AutoFilterMode Then Exit Function
    If Not ws.FilterMode Then Exit Function
    Set rng = ws.AutoFilter.Range
    n = ws.AutoFilter.Filters.Count
    ReDim zustand(0 To n)
    zustand(0) = Array(rng.Row, rng.Column, rng.Columns.Count)
    For i = 1 To n
        Set f = ws.AutoFilter.Filters(i)
        zustand(i) = Empty
        If f.On Then
            c1 = Empty: c2 = Empty: op = 0
            c1 = f.Criteria1
            op = f.Operator
            c2 = f.Criteria2
            zustand(i) = Array(c1, op, c2)
        End If
    Next i
    ws.ShowAllData
    FilterAufheben = zustand
End Function

' Filter aus FilterAufheben wieder setzen, Filterbereich bis Zeile bisZeile erweitert
' (neue Datensätze unten). Was Excel nicht wieder setzen kann (z. B. Farbfilter),
' bleibt aus; das steht als Hinweis im Blatt Protokoll.
Public Sub FilterWiederherstellen(ByVal ws As Worksheet, ByVal zustand As Variant, Optional ByVal bisZeile As Long = 0)
    Dim i As Long, k As Variant, rng As Range, oben As Long, sp As Long, anz As Long, bis As Long, fehler As Long
    If IsEmpty(zustand) Then Exit Sub
    On Error Resume Next
    oben = zustand(0)(0): sp = zustand(0)(1): anz = zustand(0)(2)
    Set rng = ws.AutoFilter.Range
    bis = 0
    If Not rng Is Nothing Then bis = rng.Row + rng.Rows.Count - 1
    If bisZeile > bis Or rng Is Nothing Then
        If bisZeile > bis Then bis = bisZeile
        If ws.AutoFilterMode Then ws.AutoFilterMode = False
        ws.Range(ws.Cells(oben, sp), ws.Cells(bis, sp + anz - 1)).AutoFilter
        Set rng = Nothing
        Set rng = ws.AutoFilter.Range
    End If
    If rng Is Nothing Then
        Protokoll "Info", "Blatt '" & ws.Name & "': Filter konnte nach dem Laden nicht wieder gesetzt werden."
        Exit Sub
    End If
    For i = 1 To UBound(zustand)
        If Not IsEmpty(zustand(i)) Then
            k = zustand(i)
            Err.Clear
            If IsEmpty(k(2)) And k(1) = 0 Then
                rng.AutoFilter Field:=i, Criteria1:=k(0)
            ElseIf IsEmpty(k(2)) Then
                rng.AutoFilter Field:=i, Criteria1:=k(0), Operator:=k(1)
            Else
                rng.AutoFilter Field:=i, Criteria1:=k(0), Operator:=k(1), Criteria2:=k(2)
            End If
            If Err.Number <> 0 Then fehler = fehler + 1
        End If
    Next i
    If fehler > 0 Then Protokoll "Info", "Blatt '" & ws.Name & "': " & fehler & " Filter-Bedingung(en) konnten nach dem Laden nicht wieder gesetzt werden, bitte neu filtern."
End Sub

' Letzte belegte Zeile einer Spalte (Wert oder Formel), unabhängig von Filter und
' ausgeblendeten Zeilen; 1, wenn die Spalte leer ist (ab PDF2E 1.64.5 / XL2E 1.56.5 /
' TXT2E 1.36.5). Ersetzt Cells(Rows.Count, sp).End(xlUp).Row: das übersprang bei
' gesetztem AutoFilter die ausgeblendeten Zeilen am Ende. Neue Datensätze landeten dann
' in einer ausgeblendeten Zeile und überschrieben deren Datensatz im Backend unter
' dessen ID (Krug 28.12.2026: Empfänger Ziegler weg nach Bearbeiten mit Filter).
Public Function LetzteZeile(ByVal ws As Worksheet, ByVal spalte As Long) As Long
    Dim bis As Long, werte As Variant, i As Long
    LetzteZeile = 1
    If ws Is Nothing Or spalte < 1 Then Exit Function
    With ws.UsedRange
        bis = .Row + .Rows.Count - 1
    End With
    If bis < 2 Then Exit Function
    werte = ws.Range(ws.Cells(1, spalte), ws.Cells(bis, spalte)).Formula
    For i = bis To 2 Step -1
        If Len(CStr(werte(i, 1))) > 0 Then LetzteZeile = i: Exit Function
    Next i
End Function

' Zeile mit "x" in der Standard-Spalte. 0 = keine
Public Function StandardZeile(ByVal blatt As String, ByVal standardSpalte As Long) As Long
    Dim ws As Worksheet, z As Long
    Set ws = ThisWorkbook.Worksheets(blatt)
    For z = 2 To LetzteZeile(ws, 1)
        If LCase$(Trim$(CStr(ws.Cells(z, standardSpalte).Value))) = "x" Then StandardZeile = z: Exit Function
    Next z
End Function

' Standard-Bankkonto: Zeile mit "x" in Spalte 5 (Standard). Ohne "x" gilt das
' Konto als Standard, wenn im Blatt "Bankkonten" genau ein Konto steht
' (ab PDF2E 1.63.9 / XL2E 1.55.9 / TXT2E 1.35.9). Bei mehreren Konten ohne "x" bleibt es bei 0.
Public Function StandardBankkontoZeile() As Long
    Dim ws As Worksheet, z As Long, einzig As Long, anzahl As Long
    StandardBankkontoZeile = StandardZeile("Bankkonten", 5)
    If StandardBankkontoZeile > 0 Then Exit Function
    Set ws = ThisWorkbook.Worksheets("Bankkonten")
    For z = 2 To LetzteZeile(ws, 1)
        If Len(Trim$(CStr(ws.Cells(z, 1).Value))) > 0 Then
            anzahl = anzahl + 1
            einzig = z
        End If
    Next z
    If anzahl = 1 Then StandardBankkontoZeile = einzig
End Function

' True, wenn das Standard-Bankkonto nur deshalb gilt, weil es das einzige ist
Public Function BankkontoAutomatischStandard() As Boolean
    BankkontoAutomatischStandard = (StandardZeile("Bankkonten", 5) = 0 And StandardBankkontoZeile() > 0)
End Function

' Optionaler Eintrag im Blatt "Brauerei": leer, wenn er fehlt
Public Function StammOderLeer(ByVal schluessel As String) As String
    On Error Resume Next
    StammOderLeer = Stamm(schluessel)
End Function

' Registerangaben der Brauerei für die E-Rechnung (BT-22 mit Code REG), z. B.
' "Konrad Krug Brauerei und Tanzsaal GmbH; Sitz: Waischenfeld; Handelsregister:
' HRB 1273, Amtsgericht Bayreuth; Geschäftsführer: Konrad Krug".
' Blatt "Brauerei": Zeile "Registerangaben" (optional) ersetzt den ganzen Text;
' sonst aus Name, "Sitz" (optional, leer = Ort), "Registernummer" und
' "Geschäftsführer". Leer, wenn weder Registernummer noch Geschäftsführer da sind.
Public Function Registerangaben() As String
    Dim t As String, sitz As String, reg As String, gf As String
    t = StammOderLeer("Registerangaben")
    If Len(t) > 0 Then Registerangaben = t: Exit Function
    reg = StammOderLeer("Registernummer")
    gf = StammOderLeer("Geschäftsführer")
    If Len(reg) = 0 And Len(gf) = 0 Then Exit Function
    sitz = StammOderLeer("Sitz")
    If Len(sitz) = 0 Then sitz = StammOderLeer("Ort")
    t = StammOderLeer("Name")
    If Len(sitz) > 0 Then t = t & "; Sitz: " & sitz
    If Len(reg) > 0 Then t = t & "; Handelsregister: " & reg
    If Len(gf) > 0 Then t = t & "; Geschäftsführer: " & gf
    If Left$(t, 2) = "; " Then t = Mid$(t, 3)
    Registerangaben = t
End Function

'------------------------------------------------------------------------------
' Positionen (von den Einlese-Vorlagen beider Produkte genutzt)
'------------------------------------------------------------------------------
Public Sub PositionAnhaengen(ByVal typ As String, ByVal artNr As String, ByVal bez As String, _
                              ByVal menge As Double, ByVal einheit As String, ByVal preis As Currency, _
                              ByVal betrag As Currency, ByVal info As String)
    Dim ws As Worksheet, z As Long
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    z = LetzteZeile(ws, SP_TYP) + 1
    ws.Cells(z, SP_TYP).Value = typ
    ws.Cells(z, SP_ARTNR).Value = "'" & artNr
    ws.Cells(z, SP_BEZ).Value = bez
    ws.Cells(z, SP_MENGE).Value = menge
    ws.Cells(z, SP_EINHEIT).Value = einheit
    ws.Cells(z, SP_PREIS).Value = preis
    ws.Cells(z, SP_BETRAG).Value = betrag
    ws.Cells(z, SP_INFO).Value = "'" & info
End Sub

' Steuerbefreite Rechnung (z. B. K = innergemeinschaftliche Lieferung): 0 % für alle Zeilen
Public Sub SteuerfreiSetzen(ByVal kategorie As String)
    Dim ws As Worksheet, z As Long
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    For z = 2 To LetzteZeile(ws, SP_TYP)
        ws.Cells(z, SP_USTSATZ).Value = 0
        ws.Cells(z, SP_USTKAT).Value = kategorie
    Next z
End Sub

' Kommt in den Positionen die USt-Kategorie vor (z. B. "K")?
Public Function KategorieVorhanden(ByVal kategorie As String) As Boolean
    Dim ws As Worksheet, z As Long
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    For z = 2 To LetzteZeile(ws, SP_TYP)
        If UCase$(Trim$(CStr(ws.Cells(z, SP_USTKAT).Value))) = UCase$(kategorie) Then KategorieVorhanden = True: Exit Function
    Next z
End Function

' Bei genau einem MwSt-Satz gilt er für alle Zeilen. Bei mehreren muss der Anwender zuordnen.
Public Sub SteuersatzSetzen(saetze As Collection)
    Dim ws As Worksheet, z As Long, letzte As Long
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    letzte = LetzteZeile(ws, SP_TYP)
    If saetze.Count = 1 Then
        For z = 2 To letzte
            ws.Cells(z, SP_USTSATZ).Value = saetze(1)
            ws.Cells(z, SP_USTKAT).Value = "S"
        Next z
    Else
        Protokoll "Warnung", saetze.Count & " MwSt-Sätze auf der Rechnung. Bitte Spalte 'USt-Satz' je Position ausfüllen."
    End If
End Sub

'------------------------------------------------------------------------------
' Rechnungsempfänger
'------------------------------------------------------------------------------
' Schlüssel im Blatt "Empfaenger" (Spalte A). Normal die Kundennummer. Bei einer
' Sammelkundennummer (Einstellung "Sammelkundennummern", z. B. "12100" für
' Festlichkeiten) teilen sich viele Kunden eine Nummer; dann gilt
' Kundennummer / Name / PLZ, damit E-Mail und Vorgaben nicht beim falschen
' Kunden landen.
Public Function EmpfaengerSchluessel() As String
    Dim nr As String, liste As Variant, x As Variant
    nr = Trim$(CStr(Feld("f_KundenNr").Value))
    EmpfaengerSchluessel = nr
    If Len(nr) = 0 Then Exit Function
    liste = Split(Replace(EinstellungOderLeer("Sammelkundennummern"), ";", ","), ",")
    For Each x In liste
        If Trim$(CStr(x)) = nr Then
            EmpfaengerSchluessel = nr & " / " & Trim$(CStr(Feld("f_KName").Value)) & " / " & Trim$(CStr(Feld("f_KPLZ").Value))
            Exit Function
        End If
    Next x
End Function

'------------------------------------------------------------------------------
' Dateien auf Netzlaufwerken (ab 1.15.1)
'------------------------------------------------------------------------------
' Wartet die angegebene Zeit, ohne Excel zu blockieren (kein Declare nötig)
Public Sub Warten(ByVal sekunden As Double)
    Dim start As Single
    start = Timer
    Do While Timer - start < sekunden And Timer >= start   ' Timer springt um Mitternacht auf 0
        DoEvents
    Loop
End Sub

' Löscht eine Datei und wartet, bis sie wirklich weg ist. Auf Netzlaufwerken
' bleibt eine Datei, die ein anderes Programm (PDF-Anzeige, Explorer-Vorschau,
' Virenscanner) noch offen hält, nach dem Löschen kurz "zum Löschen vorgemerkt"
' sichtbar; jeder Zugriff darauf meldet "Zugriff verweigert". Bis etwa 10
' Sekunden wird gewartet, danach kommt eine verständliche Fehlermeldung.
' Ab 1.15.2 wird die Datei zuerst in einen eindeutigen Namen umbenannt
' ("…pdf.alt-JJJJMMTThhmmss") und dann gelöscht. Damit ist der Name sofort frei,
' auch wenn Excel/Smart Tools die alte Datei noch offen hält; die umbenannte
' Datei verschwindet, sobald das andere Programm sie freigibt.
Public Sub DateiLoeschen(ByVal pfad As String)
    Dim versuch As Long, nr As Long, txt As String, alt As String
    For versuch = 1 To 20
        If Not DateiVorhanden(pfad) Then Exit Sub
        On Error Resume Next
        SetAttr pfad, vbNormal
        alt = pfad & ".alt-" & Format$(Now, "yyyymmddhhnnss") & "-" & versuch
        Err.Clear
        Name pfad As alt
        If Err.Number = 0 Then
            Kill alt                ' darf scheitern: dann bleibt nur die umbenannte Datei
            Err.Clear
            On Error GoTo 0
            Exit Sub
        End If
        Err.Clear
        Kill pfad
        If Err.Number <> 0 Then nr = Err.Number: txt = Err.Description
        On Error GoTo 0
        If Not DateiVorhanden(pfad) Then Exit Sub
        Warten 0.5
    Next versuch
    Err.Raise vbObjectError + 40, , "Die Datei lässt sich nicht löschen oder wird noch gelöscht:" & vbLf & pfad & vbLf & _
        IIf(nr <> 0, "(" & txt & ", Fehler " & nr & ")" & vbLf, "") & _
        "Vermutlich ist sie noch geöffnet (PDF-Anzeige, Explorer-Vorschau, Virenscanner, anderer Arbeitsplatz). " & _
        "Bitte schließen und in einigen Sekunden erneut versuchen."
End Sub

'------------------------------------------------------------------------------
' Pfade (ab PDF2E 1.28.0 / XL2E 1.17.0): alle Datei- und Ordnerzugriffe prüfen
' vorher mit diesen Funktionen, damit statt Excel-/VBA-Meldungen wie "Das
' Dokument wurde nicht gespeichert" oder "Gerät nicht verfügbar" eine
' verständliche Meldung mit Pfad und Einstellung kommt.
'------------------------------------------------------------------------------
' Pfad aus einer Einstellung oder Zelle bereinigen: Leerzeichen und
' Anführungszeichen außen (Explorer "Als Pfad kopieren"), Backslash am Ende
' (außer bei "D:\").
Public Function PfadBereinigt(ByVal pfad As String) As String
    ' Tabulator, Zeilenumbruch, geschütztes Leerzeichen und unsichtbare Zeichen
    ' (kommen beim Kopieren aus Mails/PDFs mit) wie im Starter entfernen
    pfad = Replace(Replace(Replace(pfad, vbTab, " "), vbCr, " "), vbLf, " ")
    pfad = Replace(Replace(Replace(pfad, ChrW$(160), " "), ChrW$(&H202F), " "), ChrW$(&H2007), " ")
    pfad = Replace(Replace(Replace(pfad, ChrW$(&H200B), ""), ChrW$(&H200E), ""), ChrW$(&H200F), "")
    pfad = Replace(Replace(Replace(pfad, ChrW$(&H202A), ""), ChrW$(&H202C), ""), ChrW$(&HFEFF), "")
    pfad = Trim$(pfad)
    If Len(pfad) >= 2 And Left$(pfad, 1) = """" And Right$(pfad, 1) = """" Then pfad = Trim$(Mid$(pfad, 2, Len(pfad) - 2))
    If Len(pfad) >= 2 And (Left$(pfad, 1) = ChrW$(&H201E) Or Left$(pfad, 1) = ChrW$(&H201C)) And _
       (Right$(pfad, 1) = ChrW$(&H201C) Or Right$(pfad, 1) = ChrW$(&H201D)) Then pfad = Trim$(Mid$(pfad, 2, Len(pfad) - 2))
    Do While Len(pfad) > 3 And Right$(pfad, 1) = "\"
        pfad = Left$(pfad, Len(pfad) - 1)
    Loop
    PfadBereinigt = pfad
End Function

' Pfad-Einstellung lesen und bereinigen; leer, wenn die Zeile fehlt
Public Function PfadEinstellung(ByVal schluessel As String) As String
    PfadEinstellung = PfadBereinigt(EinstellungOderLeer(schluessel))
End Function

' Datei vorhanden? Nie ein Laufzeitfehler (Dir$ meldet bei nicht erreichbarem
' Laufwerk Fehler 52/68 und liefert bei leerem Pfad irgendeine Datei).
Public Function DateiVorhanden(ByVal pfad As String) As Boolean
    pfad = PfadBereinigt(pfad)
    If Len(pfad) = 0 Then Exit Function
    On Error Resume Next
    DateiVorhanden = CreateObject("Scripting.FileSystemObject").FileExists(pfad)
End Function

' Ordner vorhanden und erreichbar? Nie ein Laufzeitfehler.
Public Function OrdnerVorhanden(ByVal pfad As String) As Boolean
    pfad = PfadBereinigt(pfad)
    If Len(pfad) = 0 Then Exit Function
    On Error Resume Next
    OrdnerVorhanden = CreateObject("Scripting.FileSystemObject").FolderExists(pfad)
End Function

' Ordner, in dem eine Datei liegt (ohne Backslash am Ende)
Public Function OrdnerVonPfad(ByVal pfad As String) As String
    pfad = PfadBereinigt(pfad)
    If InStrRev(pfad, "\") > 0 Then OrdnerVonPfad = Left$(pfad, InStrRev(pfad, "\") - 1)
    If Len(OrdnerVonPfad) = 2 And Right$(OrdnerVonPfad, 1) = ":" Then OrdnerVonPfad = OrdnerVonPfad & "\"
End Function

' Zeichen, die Windows in Dateinamen nicht erlaubt (\ / : * ? " < > |), durch _ ersetzen
Public Function DateinameBereinigt(ByVal s As String) As String
    Dim z As Variant
    s = Trim$(s)
    For Each z In Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbTab, vbCr, vbLf)
        s = Replace(s, CStr(z), "_")
    Next z
    Do While Len(s) > 0 And (Right$(s, 1) = "." Or Right$(s, 1) = " ")
        s = Left$(s, Len(s) - 1)
    Loop
    DateinameBereinigt = s
End Function

' Ordner zum Schreiben prüfen (Ausgabeordner usw.). Fehlt er, Rückfrage und
' Anlegen; danach Probe, ob Schreiben möglich ist. False = Meldung kam schon,
' der Aufrufer bricht still ab. bezeichnung: Name der Zeile im Blatt Einstellungen.
Public Function OrdnerBereit(ByVal ordner As String, ByVal bezeichnung As String) As Boolean
    Dim probe As String, f As Integer, nr As Long, txt As String
    ordner = PfadBereinigt(ordner)
    If Len(ordner) = 0 Then
        MsgBox "Im Blatt 'Einstellungen' ist kein " & bezeichnung & " eingetragen." & vbLf & vbLf & _
               "Bitte in der Zeile '" & bezeichnung & "' einen Ordner eintragen.", vbExclamation, TOOL_NAME
        Exit Function
    End If
    If Not PfadGueltig(ordner) Then
        MsgBox "Der " & bezeichnung & " ist kein gültiger Pfad:" & vbLf & ordner & vbLf & vbLf & _
               "Erwartet wird z. B. D:\Rechnungen\E-Rechnungen oder \\SERVER\Freigabe\E-Rechnungen " & _
               "(Blatt 'Einstellungen', Zeile '" & bezeichnung & "').", vbExclamation, TOOL_NAME
        Exit Function
    End If
    If Not OrdnerVorhanden(ordner) Then
        If Not LaufwerkErreichbar(ordner) Then
            MsgBox "Das Laufwerk bzw. die Netzwerkfreigabe des " & bezeichnung & "s ist nicht erreichbar:" & vbLf & ordner & vbLf & vbLf & _
                   "Ist das Netzlaufwerk verbunden (Explorer)? Sonst den Pfad im Blatt 'Einstellungen', Zeile '" & _
                   bezeichnung & "', ändern.", vbExclamation, TOOL_NAME
            Exit Function
        End If
        If MsgBox("Der " & bezeichnung & " existiert nicht:" & vbLf & ordner & vbLf & vbLf & _
                  "Jetzt anlegen? (Nein: Pfad im Blatt 'Einstellungen', Zeile '" & bezeichnung & "', ändern.)", _
                  vbYesNo + vbQuestion, TOOL_NAME) <> vbYes Then Exit Function
        If Not OrdnerAnlegen(ordner) Then
            MsgBox "Der " & bezeichnung & " konnte nicht angelegt werden:" & vbLf & ordner & vbLf & vbLf & _
                   "Fehlen Schreibrechte? Pfad im Blatt 'Einstellungen' prüfen.", vbExclamation, TOOL_NAME
            Exit Function
        End If
        Protokoll "Info", bezeichnung & " angelegt: " & ordner
    End If
    ' Schreibprobe: fehlende Rechte sonst erst beim Speichern als unklare Meldung
    probe = ordner & IIf(Right$(ordner, 1) = "\", "", "\") & "~" & TOOL_NAME & "_Probe_" & Format$(Now, "hhnnss") & ".tmp"
    On Error Resume Next
    f = FreeFile
    Open probe For Output As #f
    nr = Err.Number: txt = Err.Description
    Close #f
    Kill probe
    On Error GoTo 0
    If nr <> 0 Then
        MsgBox "In den " & bezeichnung & " kann nicht geschrieben werden:" & vbLf & ordner & vbLf & vbLf & _
               "(" & txt & ", Fehler " & nr & ")" & vbLf & _
               "Fehlen Schreibrechte oder ist der Ordner schreibgeschützt?", vbExclamation, TOOL_NAME
        Exit Function
    End If
    OrdnerBereit = True
End Function

' Pfad formal gültig: Laufwerk (D:\...) oder UNC (\\SERVER\Freigabe...),
' keine unerlaubten Zeichen
Public Function PfadGueltig(ByVal pfad As String) As Boolean
    Dim rest As String, z As Variant
    pfad = PfadBereinigt(pfad)
    If Len(pfad) < 3 Then Exit Function
    If Mid$(pfad, 2, 2) = ":\" And UCase$(Left$(pfad, 1)) Like "[A-Z]" Then
        rest = Mid$(pfad, 4)
    ElseIf Left$(pfad, 2) = "\\" And Len(pfad) > 2 Then
        rest = Mid$(pfad, 3)
    Else
        Exit Function
    End If
    For Each z In Array("/", ":", "*", "?", """", "<", ">", "|")
        If InStr(rest, CStr(z)) > 0 Then Exit Function
    Next z
    PfadGueltig = True
End Function

' Laufwerk (D:\) bzw. Freigabe (\\SERVER\Freigabe) des Pfads erreichbar?
Public Function LaufwerkErreichbar(ByVal pfad As String) As Boolean
    Dim wurzel As String, teile() As String
    pfad = PfadBereinigt(pfad)
    If Mid$(pfad, 2, 1) = ":" Then
        wurzel = Left$(pfad, 2) & "\"
    ElseIf Left$(pfad, 2) = "\\" Then
        teile = Split(Mid$(pfad, 3), "\")
        If UBound(teile) < 1 Then Exit Function
        wurzel = "\\" & teile(0) & "\" & teile(1)
    Else
        Exit Function
    End If
    LaufwerkErreichbar = OrdnerVorhanden(wurzel)
End Function

' Zusatztext zu typischen Datei-Fehlernummern von VBA/Excel für Meldungen
Public Function PfadFehlerHinweis(ByVal nr As Long) As String
    Select Case nr
        Case 52: PfadFehlerHinweis = "Dateiname oder Pfad ungültig, oder das Laufwerk ist nicht erreichbar."
        Case 53: PfadFehlerHinweis = "Die Datei wurde nicht gefunden (verschoben, umbenannt oder gelöscht?)."
        Case 55: PfadFehlerHinweis = "Die Datei ist bereits geöffnet."
        Case 57, 71: PfadFehlerHinweis = "Das Laufwerk ist nicht bereit oder meldet einen Lesefehler."
        Case 61: PfadFehlerHinweis = "Der Datenträger ist voll."
        Case 67: PfadFehlerHinweis = "Zu viele Dateien geöffnet."
        Case 68: PfadFehlerHinweis = "Das Laufwerk bzw. die Netzwerkfreigabe ist nicht verfügbar (Netzlaufwerk verbunden?)."
        Case 70: PfadFehlerHinweis = "Zugriff verweigert: Schreibrechte fehlen oder die Datei ist von einem anderen Programm geöffnet."
        Case 75: PfadFehlerHinweis = "Zugriff auf Pfad/Datei nicht möglich: schreibgeschützt, geöffnet oder Ordner fehlt."
        Case 76: PfadFehlerHinweis = "Ein Ordner im Pfad fehlt oder ist nicht erreichbar."
        ' Access-Backend (DAO), ab PDF2E 1.32.0 / XL2E 1.23.0
        Case 3006, 3008, 3045, 3734
            PfadFehlerHinweis = "Das Backend ist gesperrt, vermutlich in Access geöffnet (exklusiv oder in der Entwurfsansicht). " & _
                                "Access an allen Plätzen schließen und erneut versuchen."
        Case 3050, 3051
            PfadFehlerHinweis = "Auf das Backend bzw. seine Sperrdatei (.laccdb) kann nicht zugegriffen werden: Schreibrechte im " & _
                                "Ordner fehlen, die Datei ist schreibgeschützt, oder Access hat sie gesperrt."
        Case 3188, 3197, 3218, 3260
            PfadFehlerHinweis = "Der Datensatz wird gerade an einem anderen Platz bearbeitet. Kurz warten und erneut versuchen."
        Case 3043, 3044
            PfadFehlerHinweis = "Netzwerk- oder Laufwerksfehler beim Zugriff auf das Backend (Netzlaufwerk verbunden?)."
        Case 3024
            PfadFehlerHinweis = "Die Datenbank (Backend) wurde nicht gefunden. Blatt 'Einstellungen', Zeile 'Backend-Pfad' prüfen."
        Case 3343, 3049
            PfadFehlerHinweis = "Die Datei im 'Backend-Pfad' ist keine gültige Access-Datenbank oder beschädigt. " & _
                                "Pfad prüfen bzw. die Datenbank in Access mit 'Komprimieren und Reparieren' öffnen."
        ' Windows-Fehler aus Programmbausteinen (FileSystemObject, Shell, Smart Tools), ab PDF2E 1.61.6
        Case -2147024894, -2147024893
            PfadFehlerHinweis = "Datei oder Ordner wurde nicht gefunden (verschoben, umbenannt, Laufwerk nicht verbunden?)."
        Case -2147024891
            PfadFehlerHinweis = "Zugriff verweigert: Schreibrechte fehlen oder die Datei ist schreibgeschützt."
        Case -2147024864, -2147024863
            PfadFehlerHinweis = "Die Datei wird gerade von einem anderen Programm verwendet (PDF-Programm, Explorer-Vorschau, Virenscanner)."
        Case -2147024784, -2147024857
            PfadFehlerHinweis = "Auf dem Laufwerk ist nicht genug Speicherplatz frei."
        ' Allgemeine VBA-/Excel-Fehler, meist durch ungültige Eingaben (ab PDF2E 1.61.6)
        Case 5
            PfadFehlerHinweis = "Ein Wert ist hier nicht zulässig. Bitte die zuletzt geänderten Eingaben und Einstellungen prüfen."
        Case 6
            PfadFehlerHinweis = "Eine Zahl ist zu groß (Überlauf). Bitte Mengen, Beträge und Zahlen in den Einstellungen prüfen."
        Case 9
            PfadFehlerHinweis = "Ein Blatt, Feld oder Eintrag fehlt in der Mappe (umbenannt oder gelöscht?). " & _
                                "'Einrichtung prüfen' zeigt, was fehlt."
        Case 11
            PfadFehlerHinweis = "Division durch 0: eine Menge, ein Preis oder ein Satz ist 0 oder leer."
        Case 13
            PfadFehlerHinweis = "Ein Feld enthält Text oder einen Excel-Fehlerwert (z. B. #WERT!), wo eine Zahl oder ein Datum " & _
                                "erwartet wird. Bitte die zuletzt geänderten Eingaben (Mengen, Preise, Beträge, Datum) " & _
                                "und Einstellungen prüfen."
        Case 91, 424
            PfadFehlerHinweis = "Ein benötigtes Blatt, Fenster oder Programm (z. B. Outlook) ist nicht verfügbar."
        Case 429
            PfadFehlerHinweis = "Ein benötigter Programmbaustein ist nicht installiert oder nicht registriert " & _
                                "(z. B. Smart Tools, Access-Datenbankmodul, Outlook). 'Einrichtung prüfen' zeigt Einzelheiten."
        Case 438
            PfadFehlerHinweis = "Ein Programmbaustein hat eine andere Version als erwartet (z. B. Smart Tools). 'Einrichtung prüfen' zeigt Einzelheiten."
        Case 462, -2147023174, -2147023170
            PfadFehlerHinweis = "Die Verbindung zu einem anderen Programm (z. B. Outlook) ist abgerissen. Das Programm neu starten und erneut versuchen."
        Case 1004, -2146827284
            PfadFehlerHinweis = "Excel hat den Schritt abgelehnt. Häufige Ursachen: Blatt geschützt, gleichnamige Mappe schon offen, " & _
                                "ungültiger Pfad oder Dateiname, Datei schreibgeschützt."
    End Select
End Function

' True, wenn die Datei die Internet-Markierung von Windows trägt ("Mark of the Web",
' Datenstrom Zone.Identifier mit ZoneId 3 oder 4), z. B. nach Download, Mail-Anhang
' oder Kopie per TeamViewer. Excel öffnet solche Mappen/Vorlagen in der geschützten
' Ansicht oder sperrt Makros. Ohne Lesezugriff auf den Datenstrom: False.
Public Function InternetMarkierung(ByVal pfad As String) As Boolean
    Dim f As Integer, s As String
    On Error GoTo Ende
    If Not DateiVorhanden(pfad) Then Exit Function
    f = FreeFile
    Open pfad & ":Zone.Identifier" For Input As #f
    Do While Not EOF(f)
        Line Input #f, s
        s = Replace(LCase$(s), " ", "")
        If s = "zoneid=3" Or s = "zoneid=4" Then InternetMarkierung = True
    Loop
Ende:
    On Error Resume Next
    If f > 0 Then Close #f
End Function

' Fehlertext für Meldungen: Beschreibung plus Hinweis zur Fehlernummer
Public Function FehlerMitHinweis(ByVal nr As Long, ByVal beschreibung As String) As String
    Dim h As String
    h = PfadFehlerHinweis(nr)
    FehlerMitHinweis = beschreibung
    If Len(h) > 0 Then FehlerMitHinweis = beschreibung & " (Fehler " & nr & ")" & vbLf & h
End Function

'------------------------------------------------------------------------------
' Schaltflächen-Hülle (ab PDF2E 1.30.0 / XL2E 1.19.0)
' Jede Schaltfläche ruft ihren Ablauf so auf:
'     If Not AktionBeginnen("E-Rechnung erzeugen") Then Exit Sub
'     On Error GoTo Fehler
'     ...Ablauf...
'     AktionBeenden: Exit Sub
' Fehler:
'     AktionFehler "E-Rechnung erzeugen"
'------------------------------------------------------------------------------
' False, wenn noch eine Aktion läuft (Meldung kam schon). Eine Sperre, die
' älter als 10 Minuten ist, gilt als hängengeblieben und wird übergangen.
Public Function AktionBeginnen(ByVal name As String) As Boolean
    If Len(mAktion) > 0 And (Now - mAktionSeit) < TimeSerial(0, 10, 0) Then
        Beep
        MsgBox "'" & mAktion & "' läuft noch. Bitte warten, bis es fertig ist.", vbInformation, TOOL_NAME
        Exit Function
    End If
    mAktion = name
    mAktionSeit = Now
    AktionBeginnen = True
    FensterZeiger True
End Function

' Lange Serie (E-Rechnungen für markierte Rechnungen im Stapelfenster, ab PDF2E 1.65.0 /
' XL2E 1.57.0 / TXT2E 1.37.0): Beginn der laufenden Aktion auf jetzt setzen, sonst gälte
' sie nach 10 Minuten als hängengeblieben und ein zweiter Klick käme durch
Public Sub AktionAuffrischen()
    If Len(mAktion) > 0 Then mAktionSeit = Now
End Sub

Public Sub AktionBeenden()
    mAktion = ""
    ExcelEntsperren                        ' Excel nie gesperrt zurücklassen
    FensterZeiger False
    ProduktAufruf "AblageAuffrischen"      ' Ablage- und Stapelfenster blieben während der Aktion stehen
    ProduktAufruf "StapelAuffrischen"
    SchaltflaechenZustand                  ' modAnwendung: Schaltflächen ohne sinnvolle Funktion grau
End Sub

' Sanduhr über den geöffneten Fenstern (Stapel, Ablage) während einer Aktion
' (ab PDF2E 1.48.0 / XL2E 1.39.0 / TXT2E 1.20.0). Application.Cursor wirkt nur
' im Excel-Fenster, die Formulare brauchen MousePointer (11 = Sanduhr, 0 = normal;
' gleiche Werte bei MSForms und ListView).
Private Sub FensterZeiger(ByVal warten As Boolean)
    On Error Resume Next
    Application.Cursor = IIf(warten, xlWait, xlDefault)
    FensterMauszeiger IIf(warten, 11, 0)
    If warten Then DoEvents                 ' Zeiger sofort zeigen (zweiter Klick: "läuft noch")
End Sub

' Mauszeiger über allen geöffneten Fenstern: 0 = normal, 11 = Sanduhr,
' 13 = Pfeil mit Sanduhr (Stapelprüfung, Fenster lässt sich ziehen)
Private Sub FensterMauszeiger(ByVal wert As Long)
    Dim f As Object, c As Object
    On Error Resume Next
    For Each f In VBA.UserForms
        f.MousePointer = wert
        For Each c In f.Controls
            c.MousePointer = wert
            c.Object.MousePointer = wert        ' ListView (über Controls.Add angelegt)
        Next c
    Next f
End Sub

' True, solange eine Schaltflächen-Aktion läuft. Das Stapelfenster wird dann bei
' Blatt- und Mappenwechseln (Einlesen, PDF-Erzeugung, Quelldatei öffnen) nicht
' aus- und wieder eingeblendet (ab PDF2E 1.43.0 / XL2E 1.34.0 / TXT2E 1.16.0).
Public Function AktionLaeuft() As Boolean
    AktionLaeuft = Len(mAktion) > 0 And (Now - mAktionSeit) < TimeSerial(0, 10, 0)
End Function

' Excel in den Normalzustand: nach einem Fehler sonst evtl. ohne Bildschirm-
' aktualisierung, ohne Ereignisse (Eingabeprüfungen) oder mit manueller Berechnung
'------------------------------------------------------------------------------
' Excel während der Stapelprüfung sperren (ab PDF2E 1.64.16 / XL2E 1.56.15 /
' TXT2E 1.36.16, Frank 28.12.2026): Die Prüfung gibt Windows per KurzFreigeben
' regelmäßig Zeit, damit Stapel- und Ablagefenster verschoben und in der Größe
' geändert werden können. Damit dabei niemand Zellen ändert, das Blatt wechselt
' oder die Mappe schließt, nimmt Excel solange keine Eingaben an
' (Application.Interactive = False). Zurückgesetzt wird in ExcelEntsperren, das
' auch ExcelZuruecksetzen und AktionBeenden aufrufen. Bleibt Excel nach einem
' Abbruch im VBA-Editor (Zurücksetzen/Beenden) doch gesperrt, entsperrt der
' Wächter (OnTime alle 5 s): nach dem Zurücksetzen ist mExcelGesperrt = False.
'------------------------------------------------------------------------------
Public Sub ExcelSperren()
    On Error Resume Next
    If mExcelGesperrt Then Exit Sub
    mExcelGesperrt = True
    mLetzteFreigabe = Timer
    Application.Interactive = False
    FensterMauszeiger 13                    ' Pfeil mit Sanduhr: beschäftigt, aber bedienbar
    WaechterPlanen
End Sub

Public Sub ExcelEntsperren()
    On Error Resume Next
    mExcelGesperrt = False
    If Not Application.Interactive Then Application.Interactive = True
    If mWaechterZeit <> 0 Then
        Application.OnTime mWaechterZeit, WaechterMakro(), , False
        mWaechterZeit = 0
    End If
End Sub

' True, solange die Stapelprüfung Excel gesperrt hat (Fenster-Knöpfe grau usw.)
Public Function ExcelGesperrt() As Boolean
    ExcelGesperrt = mExcelGesperrt
End Function

' Per OnTime: läuft keine gesperrte Prüfung mehr, Excel wieder freigeben
Public Sub ExcelSperreWaechter()
    On Error Resume Next
    mWaechterZeit = 0
    If mExcelGesperrt Then
        WaechterPlanen
    ElseIf Not Application.Interactive Then
        Application.Interactive = True
        Protokoll "Warnung", "Excel war nach einem Abbruch noch gesperrt und wurde wieder freigegeben."
    End If
End Sub

Private Sub WaechterPlanen()
    On Error Resume Next
    If mWaechterZeit <> 0 Then Exit Sub
    mWaechterZeit = Now + TimeSerial(0, 0, WAECHTER_SEKUNDEN)
    Application.OnTime mWaechterZeit, WaechterMakro()
    If Err.Number <> 0 Then mWaechterZeit = 0
End Sub

Private Function WaechterMakro() As String
    WaechterMakro = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ExcelSperreWaechter"
End Function

' Während der gesperrten Stapelprüfung: Windows kurz Zeit geben (Fenster ziehen,
' neu zeichnen), höchstens alle 0,1 s. Ohne Sperre ohne Wirkung. Zieht der
' Anwender gerade ein Fenster, geht es hier erst nach dem Loslassen weiter.
Public Sub KurzFreigeben()
    Dim jetzt As Single
    If Not mExcelGesperrt Then Exit Sub
    jetzt = Timer
    If jetzt >= mLetzteFreigabe And jetzt - mLetzteFreigabe < FREIGABE_ABSTAND Then Exit Sub
    DoEvents
    mLetzteFreigabe = Timer
End Sub

' Bildschirmaktualisierung wieder einschalten, außer während der gesperrten
' Stapelprüfung (dort bleibt sie bis zum Ende aus, sonst flackert das Blatt)
Public Sub BildschirmEin()
    If mExcelGesperrt Then Exit Sub
    Application.ScreenUpdating = True
End Sub

Public Sub ExcelZuruecksetzen()
    On Error Resume Next
    ExcelEntsperren
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    If Application.Calculation <> xlCalculationAutomatic Then Application.Calculation = xlCalculationAutomatic
    Application.StatusBar = False
    Application.Cursor = xlDefault
    Application.CutCopyMode = False
End Sub

' Unerwarteter Fehler in einer Schaltfläche: Excel zurücksetzen, Sperre lösen,
' Protokoll und verständliche Meldung statt Debugger
Public Sub AktionFehler(ByVal name As String)
    Dim nr As Long, txt As String
    nr = Err.Number
    txt = FehlerMitHinweis(nr, Err.Description)
    ExcelZuruecksetzen
    AktionBeenden
    On Error Resume Next
    Protokoll "Fehler", name & ": " & txt & IIf(nr <> 0, " [Fehler " & nr & "]", "")
    MsgBox name & " ist mit einem unerwarteten Fehler abgebrochen:" & vbLf & txt & vbLf & vbLf & _
           "Excel wurde wieder in den Normalzustand gesetzt. Einzelheiten im Blatt 'Protokoll'.", vbExclamation, TOOL_NAME
End Sub

' Unerwarteter Fehler in einem Ereignis oder einem Fenster-Knopf ohne eigene
' Fehlerbehandlung (ab PDF2E 1.61.6 / XL2E 1.53.5 / TXT2E 1.33.6): statt des
' VBA-Debuggers Excel zurücksetzen, ins Protokoll schreiben und, wenn melden,
' eine verständliche Meldung zeigen. Eine noch laufende Aktion bleibt unberührt.
Public Sub EreignisFehler(ByVal wo As String, Optional ByVal melden As Boolean = True)
    Dim nr As Long, txt As String
    nr = Err.Number
    txt = FehlerMitHinweis(nr, Err.Description)
    On Error Resume Next
    If Not AktionLaeuft() Then ExcelZuruecksetzen
    Protokoll IIf(melden, "Fehler", "Warnung"), wo & ": " & txt & IIf(nr <> 0, " [Fehler " & nr & "]", "")
    If melden Then
        MsgBox wo & " ist mit einem unerwarteten Fehler abgebrochen:" & vbLf & txt & vbLf & vbLf & _
               "Einzelheiten im Blatt 'Protokoll'.", vbExclamation, TOOL_NAME
    End If
End Sub

' Datei umbenennen (fertige E-Rechnung aus dem Arbeitsnamen). Hält ein anderes
' Programm (Smart Tools, Virenscanner, Explorer-Vorschau) die Datei noch kurz,
' wird bis etwa 10 Sekunden wiederholt; gelingt das Umbenennen nicht, wird
' kopiert und die Arbeitsdatei, soweit möglich, gelöscht.
Public Sub DateiUmbenennen(ByVal von As String, ByVal nach As String)
    Dim versuch As Long, nr As Long, txt As String
    If DateiVorhanden(nach) Then DateiLoeschen nach
    For versuch = 1 To 20
        On Error Resume Next
        Err.Clear
        Name von As nach
        nr = Err.Number: txt = Err.Description
        On Error GoTo 0
        If nr = 0 Then Exit Sub
        Warten 0.5
    Next versuch
    On Error Resume Next
    Err.Clear
    CreateObject("Scripting.FileSystemObject").CopyFile von, nach, True
    If Err.Number <> 0 Or Not DateiVorhanden(nach) Then
        nr = Err.Number: txt = Err.Description
        On Error GoTo 0
        Err.Raise vbObjectError + 41, , "Die fertige Datei konnte nicht umbenannt werden:" & vbLf & von & vbLf & "nach" & vbLf & nach & vbLf & _
            "(" & txt & ", Fehler " & nr & ") Vermutlich ist sie noch geöffnet (Virenscanner, Explorer-Vorschau). " & _
            "Bitte einige Sekunden warten und erneut erzeugen."
    End If
    On Error GoTo 0
    Protokoll "Info", "Umbenennen nicht möglich (Datei noch geöffnet), stattdessen kopiert: " & nach
    On Error Resume Next
    DateiLoeschen von               ' bleibt sie gesperrt, verschwindet sie später (siehe DateiLoeschen)
End Sub
'------------------------------------------------------------------------------
' Startordner der Dateiauswahl "PDF/Excel/Spool einlesen" (ab PDF2E 1.61.8 /
' XL2E 1.53.7 / TXT2E 1.33.8, Frank 21.12.2026): zuerst der Ordner, aus dem
' zuletzt eine Datei gewählt wurde (Registry des Windows-Benutzers, also je PC
' und Benutzer), sonst die Einstellung "Eingangsordner". Rückgabe mit "\" am
' Ende oder leer (dann öffnet Windows seinen zuletzt benutzten Ordner).
'------------------------------------------------------------------------------
Public Function DateiauswahlStartordner() As String
    Dim ordner As String
    On Error Resume Next
    ordner = PfadBereinigt(GetSetting(TOOL_NAME, REG_PFADE, REG_LETZTER_ORDNER, ""))
    On Error GoTo 0
    If Len(ordner) > 0 Then
        If OrdnerVorhanden(ordner) Then
            DateiauswahlStartordner = ordner & IIf(Right$(ordner, 1) = "\", "", "\")
            Exit Function
        End If
    End If
    ordner = PfadEinstellung("Eingangsordner")
    If Len(ordner) = 0 Then Exit Function
    If OrdnerVorhanden(ordner) Then
        DateiauswahlStartordner = ordner & IIf(Right$(ordner, 1) = "\", "", "\")
    Else
        Protokoll "Warnung", "Eingangsordner nicht gefunden oder nicht erreichbar: " & ordner
        MsgBox "Der Eingangsordner wurde nicht gefunden oder ist nicht erreichbar:" & vbLf & ordner & vbLf & vbLf & _
               "Die Dateiauswahl öffnet stattdessen den zuletzt benutzten Ordner. " & _
               "Bitte die Zeile 'Eingangsordner' im Blatt 'Einstellungen' prüfen.", vbInformation, TOOL_NAME
    End If
End Function

' Ordner der gewählten Datei für die nächste Dateiauswahl merken
Public Sub DateiauswahlOrdnerMerken(ByVal datei As String)
    Dim p As Long
    On Error Resume Next
    datei = PfadBereinigt(datei)
    p = InStrRev(datei, "\")
    If p < 2 Then Exit Sub
    SaveSetting TOOL_NAME, REG_PFADE, REG_LETZTER_ORDNER, Left$(datei, p - 1)
End Sub
