Attribute VB_Name = "modSammel"
'==============================================================================
' XL2E: Sammeldatei - mehrere Rechnungen in EINER Excel-Datei (ab XL2E 1.51.0)
'
' Die BSI-Software kann mehrere Rechnungen in eine Excel-Datei schreiben (Fiedler,
' Druck für einen Zeitraum oder einen Bereich von Rechnungsnummern). Im Blatt
' PA400_00 stehen die Rechnungen untereinander, jede beginnt wie eine Einzeldatei
' (Leerzeilen, Anschrift, Kopf "Kun-Nr.    RechNr").
'
' SammelTeile teilt so eine Datei in je eine Excel-Datei pro Rechnung auf
' (Arbeitsordner %TEMP%\XL2E\<Dateiname>\RE_<Rechnungsnummer>.xlsx). Diese
' Teildatei ist danach die Quelldatei der Rechnung; Einlesen, PDF und E-Rechnung
' laufen unverändert. Die Teile kommen ins Stapelfenster (modStapel), die
' Sammeldatei steht dort als Herkunft (Teile fehlen -> erneut aufteilen).
'
' Erkennen der Rechnungen:
'   - Jeder Kopf "Kun-Nr" (Spalte I) mit der Wertezeile darunter ("10503  2602701").
'   - Ein Kopf beginnt eine neue Rechnung, wenn die vorige schon ihre Summenzeile
'     hatte (RECHNUNGSBETRAG, MINUS-RECHNUNGSBETRAG, G U T - S C H R I F T) oder die
'     Rechnungsnummer wechselt. Sonst ist es eine Folgeseite (ÜBERTRAG) derselben
'     Rechnung.
'   - Rechnungen und Gutschriften ohne Nummer bleiben eigene Rechnungen (nie
'     überspringen, Frank 16.12.2026). Übersprungen werden nur Kopien: Vermerk
'     "Duplikat"/"Kopie" im Kopfbereich oder gleiche Nummer mit gleichem Inhalt
'     wie eine Rechnung davor (Protokoll-Info).
'   - Beginn einer Rechnung: Anschriftblock über dem Kopf, davor bis zu drei
'     Leerzeilen wie in der Einzeldatei, nie vor der letzten belegten Zeile der
'     vorigen Rechnung.
'
' Python-Nachbau zum Testen: tests/xl_sammel_test.py
'==============================================================================
Option Explicit

Private Const TEIL_PRAEFIX As String = "RE_"
Private Const LEER_VOR_ANSCHRIFT As Long = 3

Private mPfad As String             ' zuletzt aufgeteilte Sammeldatei (Zwischenspeicher)
Private mStand As Date              ' deren Änderungszeit
Private mTeile As Collection        ' Teildateien, Nothing = keine Sammeldatei
Private mInfo As String             ' Ergebnis für die Kopfzeile des Stapelfensters

'------------------------------------------------------------------------------
' Aufrufe von außen
'------------------------------------------------------------------------------

' Enthält die Excel-Datei mehr als eine Rechnung? (modAblage über Application.Run,
' modProdukt.QuelleAuswaehlen). Teilt sie dabei schon auf.
Public Function IstSammelDatei(ByVal pfad As String) As Boolean
    IstSammelDatei = Not SammelTeile(pfad) Is Nothing
End Function

' Dateien für den Stapel: jede Sammeldatei wird durch ihre Teildateien ersetzt,
' andere Dateien bleiben. Danach wie mehrere abgelegte Dateien (modStapel).
Public Function StapelAusSammlung(ByVal dateien As Collection, ByVal hinweis As String) As String
    Dim neu As New Collection, herkunft As New Collection, v As Variant, t As Variant
    Dim teile As Collection, sammel As Long, nSammel As Long, bez As String, erste As String, k As Long
    For Each v In dateien
        Set teile = SammelTeile(CStr(v))
        If teile Is Nothing Then
            neu.Add CStr(v)
            herkunft.Add ""
        Else
            sammel = sammel + 1
            nSammel = nSammel + teile.Count
            If Len(erste) = 0 Then erste = DateiName(CStr(v))
            For Each t In teile
                neu.Add CStr(t)
                herkunft.Add PfadBereinigt(CStr(v))
            Next t
            ' Eine Sammeldatei allein: Name und Anzahl stehen schon in der Kopfzeile, nur
            ' übersprungene Kopien ergänzen (ab XL2E 1.52.1, vorher doppelt)
            If dateien.Count = 1 Then
                k = InStr(1, mInfo, " Kopie(n)")
                If k > 0 Then k = InStrRev(mInfo, ", ", k)
                If k > 0 Then hinweis = Trim$(hinweis & " " & Mid$(mInfo, k + 2))
            ElseIf Len(mInfo) > 0 Then
                hinweis = Trim$(hinweis & " " & mInfo)
            End If
        End If
    Next v
    If neu.Count = 0 Then Exit Function
    ' Eine Sammeldatei mit höchstens "Stapel anhängen bis" Rechnungen bei offenem
    ' Stapelfenster: anhängen (ab XL2E 1.53.0, Frank 16.12.2026)
    If sammel = 1 And dateien.Count = 1 Then
        If StapelAnhaengenMoeglich("", neu.Count) Then
            StapelAusSammlung = StapelAnhaengen(neu, herkunft, hinweis)
            Exit Function
        End If
    End If
    If sammel = 1 And dateien.Count = 1 Then
        bez = erste                         ' Anzahl zeigt die Kopfzeile selbst (StapelKopf)
    ElseIf sammel > 0 Then
        bez = dateien.Count & " abgelegte Dateien"   ' Anzahl Rechnungen nennt StapelKopf (ab XL2E 1.52.3)
    End If
    StapelAusSammlung = StapelAusDateien(neu, hinweis, herkunft, bez)
End Function

' Teildateien fehlen (TEMP aufgeräumt): Sammeldatei erneut aufteilen (modStapel
' über Application.Run). Die Namen der Teildateien bleiben gleich.
Public Sub SammelTeileNeu(ByVal sammelPfad As String)
    On Error Resume Next
    mPfad = vbNullString
    SammelTeile sammelPfad
End Sub

'------------------------------------------------------------------------------
' Aufteilen
'------------------------------------------------------------------------------

' Teildateien der Sammeldatei in der Reihenfolge der Datei; Nothing = nur eine
' Rechnung (normaler Ablauf) oder Datei nicht lesbar (Fehler meldet das Einlesen).
Public Function SammelTeile(ByVal pfad As String) As Collection
    Dim wb As Workbook, ws As Worksheet, stand As Date
    Dim von() As Long, bis() As Long, nr() As String, n As Long, k As Long, j As Long
    Dim kopie() As Boolean, sig() As String, ordner As String, ziel As String, namen As Object
    Dim teile As New Collection, uebersprungen As String, anzKopie As Long
    Dim bildschirm As Boolean, warnungen As Boolean, vorher As Workbook, fNr As Long, fTxt As String

    pfad = PfadBereinigt(pfad)
    If Not DateiVorhanden(pfad) Then Exit Function
    On Error Resume Next
    stand = FileDateTime(pfad)
    On Error GoTo 0
    If StrComp(pfad, mPfad, vbTextCompare) = 0 And stand = mStand Then
        Set SammelTeile = mTeile
        Exit Function
    End If
    mPfad = vbNullString: Set mTeile = Nothing: mInfo = vbNullString

    bildschirm = Application.ScreenUpdating
    warnungen = Application.DisplayAlerts
    Set vorher = ActiveWorkbook
    Application.ScreenUpdating = False
    On Error GoTo Fehler
    Set wb = QuelleOeffnen(pfad)
    Set ws = QuellBlatt(wb)
    n = Abschnitte(ws, von, bis, nr)
    If n < 2 Then
        wb.Close SaveChanges:=False
        Set wb = Nothing
        GoTo Merken
    End If

    ' Kopien erkennen: Vermerk im Kopf oder gleiche Nummer mit gleichem Inhalt
    ReDim kopie(1 To n): ReDim sig(1 To n)
    For k = 1 To n
        sig(k) = Signatur(ws, von(k), bis(k))
        If KopieVermerk(ws, von(k), bis(k)) Then kopie(k) = True
        If Not kopie(k) And Len(nr(k)) > 0 Then
            For j = 1 To k - 1
                If nr(j) = nr(k) And sig(j) = sig(k) Then kopie(k) = True: Exit For
            Next j
        End If
        If kopie(k) Then
            anzKopie = anzKopie + 1
            uebersprungen = uebersprungen & IIf(Len(uebersprungen) > 0, ", ", "") & IIf(Len(nr(k)) > 0, nr(k), "ohne Nr.")
            Protokoll "Info", "Sammeldatei " & DateiName(pfad) & ": Kopie der Rechnung " & IIf(Len(nr(k)) > 0, nr(k), "ohne Nummer") & _
                              " (Zeilen " & von(k) & "-" & bis(k) & ") übersprungen."
        End If
    Next k

    ordner = SammelOrdner(pfad)
    If Not OrdnerAnlegen(ordner) Then
        wb.Close SaveChanges:=False
        Set wb = Nothing
        Application.ScreenUpdating = bildschirm
        MsgBox "Die Datei enthält " & n & " Rechnungen. Für die Aufteilung konnte der Arbeitsordner nicht angelegt werden:" & vbLf & _
               ordner & vbLf & vbLf & "Umgebungsvariable TEMP und Schreibrechte prüfen. Eingelesen wird nur die erste Rechnung.", vbExclamation, TOOL_NAME
        Exit Function
    End If
    AlteTeileLoeschen ordner

    Set namen = CreateObject("Scripting.Dictionary")
    namen.CompareMode = vbTextCompare
    Application.DisplayAlerts = False
    For k = 1 To n
        If Not kopie(k) Then
            Application.StatusBar = TOOL_NAME & ": Sammeldatei wird aufgeteilt, Rechnung " & k & " von " & n & " ..."
            ziel = TEIL_PRAEFIX & IIf(Len(nr(k)) > 0, nr(k), "ohne_Nr_" & k)
            If namen.Exists(ziel) Then ziel = ziel & "_" & k      ' gleiche Nummer, anderer Inhalt
            namen(ziel) = True
            ziel = ordner & "\" & DateinameBereinigt(ziel) & ".xlsx"
            TeilSchreiben ws, von(k), bis(k), ziel
            teile.Add ziel
            If Len(nr(k)) = 0 Then Protokoll "Info", "Sammeldatei " & DateiName(pfad) & ": Rechnung ohne Nummer (Zeilen " & _
                                              von(k) & "-" & bis(k) & ") als " & DateiName(ziel) & " übernommen."
        End If
    Next k
    Application.DisplayAlerts = warnungen
    Application.StatusBar = False
    wb.Close SaveChanges:=False
    Set wb = Nothing
    On Error Resume Next
    If Not vorher Is Nothing Then vorher.Activate
    On Error GoTo 0
    Application.ScreenUpdating = bildschirm

    mInfo = DateiName(pfad) & ": " & n - anzKopie & " Rechnung" & IIf(n - anzKopie = 1, "", "en") & _
            IIf(anzKopie > 0, ", " & anzKopie & " Kopie(n) übersprungen (" & uebersprungen & ")", "") & "."
    Protokoll "Info", "Sammeldatei aufgeteilt: " & mInfo & " Arbeitsordner: " & ordner
    Set mTeile = teile
Merken:
    mPfad = pfad
    mStand = stand
    Application.ScreenUpdating = bildschirm
    Set SammelTeile = mTeile
    Exit Function

Fehler:
    fNr = Err.Number: fTxt = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Application.DisplayAlerts = warnungen
    Application.StatusBar = False
    Application.ScreenUpdating = bildschirm
    If Not vorher Is Nothing Then vorher.Activate
    On Error GoTo 0
    ' Datei nicht lesbar (z. B. schon geöffnet): kein Stapel, das Einlesen meldet den Grund
    If n >= 2 Then
        MsgBox "Die Datei enthält " & n & " Rechnungen, konnte aber nicht aufgeteilt werden:" & vbLf & pfad & vbLf & vbLf & _
               FehlerMitHinweis(fNr, fTxt), vbExclamation, TOOL_NAME
    End If
    Protokoll "Info", "Sammeldatei-Prüfung " & DateiName(pfad) & ": " & fTxt & " (Fehler " & fNr & ")"
End Function

' Rechnungen im Blatt suchen: von/bis = erste/letzte Zeile, nr = Rechnungsnummer
' (leer = keine). Rückgabe: Anzahl Rechnungen (0 = kein Kopf gefunden).
Private Function Abschnitte(ByVal ws As Worksheet, ByRef von() As Long, ByRef bis() As Long, ByRef nr() As String) As Long
    Dim letzte As Long, spalten As Long, z As Long, n As Long, k As Long
    Dim kopf() As Long, summe() As Long, aktNr As String, wert As String, g As String
    Dim neu As Boolean, ende As Boolean, r As Long, vorEnde As Long, adr As Long, lc As Long

    letzte = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    spalten = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If spalten < 12 Then spalten = 12
    ReDim kopf(1 To 1): ReDim summe(1 To 1): ReDim nr(1 To 1)
    For z = 1 To letzte
        If InStr(ZellText(ws, z, 9), "Kun-Nr") > 0 Then
            wert = KopfNummer(ZellText(ws, z + 1, 9))
            neu = (n = 0) Or ende Or (Len(wert) > 0 And Len(aktNr) > 0 And wert <> aktNr)
            If neu Then
                n = n + 1
                ReDim Preserve kopf(1 To n): ReDim Preserve summe(1 To n): ReDim Preserve nr(1 To n)
                kopf(n) = z: nr(n) = wert: aktNr = wert: ende = False
            ElseIf Len(aktNr) = 0 And Len(wert) > 0 Then
                aktNr = wert: nr(n) = wert
            End If
        ElseIf n > 0 Then
            g = UCase$(Replace(Replace(ZellText(ws, z, 7), " ", ""), "-", ""))
            If g = "RECHNUNGSBETRAG" Or g = "MINUSRECHNUNGSBETRAG" Or g = "GUTSCHRIFT" Then
                ende = True
                summe(n) = z
            End If
        End If
    Next z
    Abschnitte = n
    If n = 0 Then Exit Function

    ReDim von(1 To n): ReDim bis(1 To n)
    von(1) = 1
    For k = 2 To n
        vorEnde = summe(k - 1)
        If vorEnde = 0 Then vorEnde = kopf(k - 1) + 1
        r = kopf(k) - 1
        Do While r > vorEnde And ZeileLeer(ws, r, spalten): r = r - 1: Loop      ' Leerzeilen über dem Kopf
        Do While r > vorEnde And Not ZeileLeer(ws, r, spalten): r = r - 1: Loop  ' Anschriftblock
        adr = r + 1
        lc = r
        Do While lc > vorEnde And ZeileLeer(ws, lc, spalten): lc = lc - 1: Loop  ' letzte belegte Zeile davor
        von(k) = adr - LEER_VOR_ANSCHRIFT
        If von(k) <= lc Then von(k) = lc + 1
        bis(k - 1) = von(k) - 1
    Next k
    bis(n) = letzte
End Function

' Rechnungsnummer aus der Wertezeile unter "Kun-Nr.    RechNr" (" 10503       2602701")
Private Function KopfNummer(ByVal s As String) As String
    Dim m As Object
    Set m = Treffer(NeuesRegex("^\s*\d+\s+(\d{5,})"), s)
    If Not m Is Nothing Then KopfNummer = m.SubMatches(0)
End Function

' Vermerk "Duplikat" oder "Kopie" als eigene Zelle im Kopfbereich (bis zur Zeile Art-Nr)
Private Function KopieVermerk(ByVal ws As Worksheet, ByVal von As Long, ByVal bis As Long) As Boolean
    Dim z As Long, sp As Long, t As String
    For z = von To bis
        If ZellText(ws, z, 2) = "Art-Nr" Then Exit Function
        For sp = 1 To 14
            t = UCase$(Replace(ZellText(ws, z, sp), " ", ""))
            If t = "DUPLIKAT" Or t = "KOPIE" Or t = "RECHNUNGSKOPIE" Then KopieVermerk = True: Exit Function
        Next sp
    Next z
End Function

' Inhalt einer Rechnung als Text (zum Vergleich gleicher Nummern)
Private Function Signatur(ByVal ws As Worksheet, ByVal von As Long, ByVal bis As Long) As String
    Dim werte As Variant, z As Long, sp As Long, s As String
    werte = ws.Range(ws.Cells(von, 1), ws.Cells(bis, 14)).Value
    For z = 1 To UBound(werte, 1)
        For sp = 1 To UBound(werte, 2)
            If Not IsError(werte(z, sp)) Then s = s & Trim$(CStr(werte(z, sp)))
            s = s & Chr$(1)
        Next sp
    Next z
    Signatur = s
End Function

' Teildatei: Kopie des Blatts (Spaltenbreiten, Seiteneinrichtung, Schrift bleiben),
' Zeilen außerhalb der Rechnung gelöscht, als .xlsx gespeichert
Private Sub TeilSchreiben(ByVal ws As Worksheet, ByVal von As Long, ByVal bis As Long, ByVal ziel As String)
    Dim wbT As Workbook, t As Worksheet, letzte As Long, fNr As Long, fTxt As String
    letzte = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    ws.Copy                                     ' neue, ungespeicherte Mappe mit dem Blatt
    Set wbT = ActiveWorkbook
    On Error GoTo Fehler
    Set t = wbT.Worksheets(1)
    If bis < letzte Then t.Range(t.Rows(bis + 1), t.Rows(letzte)).Delete
    If von > 1 Then t.Range(t.Rows(1), t.Rows(von - 1)).Delete
    If DateiVorhanden(ziel) Then Kill ziel
    wbT.SaveAs Filename:=ziel, FileFormat:=51   ' xlOpenXMLWorkbook
    wbT.Close SaveChanges:=False
    Exit Sub
Fehler:
    fNr = Err.Number: fTxt = Err.Description
    On Error Resume Next
    wbT.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise fNr, , "Teildatei " & ziel & ": " & fTxt
End Sub

' Arbeitsordner %TEMP%\XL2E\<Dateiname der Sammeldatei> (ohne Backslash am Ende)
Private Function SammelOrdner(ByVal pfad As String) As String
    Dim t As String
    t = Environ$("TEMP")
    If Len(t) = 0 Then t = Environ$("TMP")
    If Len(t) = 0 Then t = ThisWorkbook.Path
    SammelOrdner = PfadBereinigt(t) & "\" & TOOL_NAME & "\" & DateinameBereinigt(DateiName(pfad))
End Function

' Teildateien eines früheren Aufteilens entfernen (andere Dateien bleiben)
Private Sub AlteTeileLoeschen(ByVal ordner As String)
    Dim d As String, liste As New Collection, v As Variant
    On Error Resume Next
    d = Dir$(ordner & "\" & TEIL_PRAEFIX & "*.xlsx")
    Do While Len(d) > 0
        liste.Add ordner & "\" & d
        d = Dir$()
    Loop
    For Each v In liste
        Kill CStr(v)
    Next v
End Sub

Private Function ZeileLeer(ByVal ws As Worksheet, ByVal z As Long, ByVal spalten As Long) As Boolean
    Dim sp As Long
    For sp = 1 To spalten
        If Len(ZellText(ws, z, sp)) > 0 Then Exit Function
    Next sp
    ZeileLeer = True
End Function

Private Function ZellText(ByVal ws As Worksheet, ByVal z As Long, ByVal sp As Long) As String
    Dim v As Variant
    v = ws.Cells(z, sp).Value
    If Not IsError(v) Then ZellText = Trim$(CStr(v))
End Function

Private Function DateiName(ByVal pfad As String) As String
    DateiName = Mid$(pfad, InStrRev(pfad, "\") + 1)
End Function
