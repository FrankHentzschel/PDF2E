Attribute VB_Name = "modSelbsttest"
'==============================================================================
' Selbsttest (ab PDF2E 1.32.0 / XL2E 1.23.0), gemeinsam für PDF2E und XL2E
'
' Liest alle Rechnungen im Ordner aus der Einstellung "Musterrechnungen-Ordner"
' (Dateiendungen wie im Ablagefenster: ABLAGE_ENDUNGEN) mit dem echten VBA-Code
' ein und lässt die normale Prüfung laufen (Abgleich mit den Summen der
' Rechnung). Es wird KEINE E-Rechnung erzeugt.
'
' Erwartung.csv im selben Ordner: Datei;RechNr;Netto;MwSt;Brutto;Positionen;Ergebnis
' Fehlt sie, wird sie nach dem Lauf aus den Ergebnissen angelegt (nach Rückfrage).
' Neue Dateien im Ordner werden angehängt. Danach meldet jeder Lauf Abweichungen.
' Zum Neuaufbau Erwartung.csv löschen.
'
' Ergebnis im Blatt "Selbsttest". Achtung: Einlesen legt wie sonst auch neue
' Empfänger, Pfandartikel und Konditionen an (bei Mehrplatz im Backend).
' Aufruf: Makro <Produkt>_Selbsttest.
'==============================================================================
Option Explicit

Public Const BLATT_SELBSTTEST As String = "Selbsttest"
Private Const ERWARTUNG_DATEI As String = "Erwartung.csv"

Public Sub Selbsttest()
    If Not AktionBeginnen("Selbsttest") Then Exit Sub
    On Error GoTo Fehler
    SelbsttestAblauf
    ExcelZuruecksetzen
    AktionBeenden
    Exit Sub
Fehler:
    AktionFehler "Selbsttest"
End Sub

Private Sub SelbsttestAblauf()
    Dim ordner As String, dateien As Collection, erw As Object, ws As Worksheet
    Dim i As Long, z As Long, datei As String, pfad As String, schluessel As String
    Dim ok As Boolean, txt As String, vergleich As String, e As Variant
    Dim nOk As Long, nFehler As Long, nAbw As Long, nNeu As Long, neu As String
    Dim rechNr As String, netto As Currency, mwst As Currency, brutto As Currency, pos As Long

    ordner = PfadEinstellung("Musterrechnungen-Ordner")
    If Len(ordner) = 0 Then
        MsgBox "Für den Selbsttest im Blatt 'Einstellungen' die Zeile 'Musterrechnungen-Ordner' mit dem Ordner " & _
               "der Musterrechnungen füllen." & vbLf & "Fehlt die Zeile, in Spalte A 'Musterrechnungen-Ordner' und in Spalte B den Pfad eintragen.", _
               vbInformation, TOOL_NAME
        Exit Sub
    End If
    If Not OrdnerVorhanden(ordner) Then
        MsgBox "Der Musterrechnungen-Ordner wurde nicht gefunden oder ist nicht erreichbar:" & vbLf & ordner, vbExclamation, TOOL_NAME
        Exit Sub
    End If
    If Right$(ordner, 1) <> "\" Then ordner = ordner & "\"
    Set dateien = Musterdateien(ordner)
    If dateien.Count = 0 Then
        MsgBox "Im Musterrechnungen-Ordner liegen keine Dateien vom Typ " & ABLAGE_ENDUNGEN & ":" & vbLf & ordner, vbInformation, TOOL_NAME
        Exit Sub
    End If
    Set erw = ErwartungLesen(ordner & ERWARTUNG_DATEI)

    Set ws = SelbsttestBlatt()
    Protokoll "Info", "Selbsttest: " & dateien.Count & " Musterrechnungen in " & ordner
    z = 3
    For i = 1 To dateien.Count
        datei = dateien(i)
        pfad = ordner & datei
        Application.StatusBar = TOOL_NAME & ": Selbsttest " & i & " von " & dateien.Count & " - " & datei
        DoEvents
        rechNr = "": netto = 0: mwst = 0: brutto = 0: pos = 0: ok = False: txt = ""
        On Error Resume Next
        RechnungEinlesenPfad pfad, True
        If Err.Number <> 0 Then txt = "Einlesen fehlgeschlagen: " & Err.Description
        Err.Clear
        rechNr = CStr(Feld("f_RechNr").Value)
        netto = CCur(Feld("f_Netto").Value)
        mwst = CCur(Feld("f_MwSt").Value)
        brutto = Zahlbetrag()
        pos = PositionenAnzahl()
        If Len(txt) = 0 Then txt = CStr(Feld("f_Status").Value)
        On Error GoTo 0
        ok = (Left$(txt, 2) = "OK")

        schluessel = LCase$(datei)
        If erw.Exists(schluessel) Then
            e = erw(schluessel)
            vergleich = Abweichung(e, rechNr, netto, mwst, brutto, pos, ok)
            If Len(vergleich) = 0 Then vergleich = "wie erwartet" Else nAbw = nAbw + 1
        Else
            vergleich = "neu"
            nNeu = nNeu + 1
            neu = neu & CsvZeile(datei, rechNr, netto, mwst, brutto, pos, ok) & vbCrLf
        End If
        If ok Then nOk = nOk + 1 Else nFehler = nFehler + 1

        z = z + 1
        ws.Cells(z, 1).Value = datei
        ws.Cells(z, 2).NumberFormat = "@"
        ws.Cells(z, 2).Value = rechNr
        ws.Cells(z, 3).Value = txt
        ws.Cells(z, 4).Value = netto
        ws.Cells(z, 5).Value = mwst
        ws.Cells(z, 6).Value = brutto
        ws.Cells(z, 7).Value = pos
        ws.Cells(z, 8).Value = vergleich
        ws.Cells(z, 3).Interior.Color = IIf(ok, RGB(198, 239, 206), RGB(255, 199, 206))
        Select Case vergleich
            Case "wie erwartet": ws.Cells(z, 8).Interior.Color = RGB(198, 239, 206)
            Case "neu": ws.Cells(z, 8).Interior.Color = RGB(221, 235, 247)
            Case Else: ws.Cells(z, 8).Interior.Color = RGB(255, 199, 206)
        End Select
    Next i
    Application.StatusBar = False
    ws.Range(ws.Cells(4, 4), ws.Cells(z, 6)).NumberFormat = "#,##0.00"
    ws.Range("A2").Value = dateien.Count & " Rechnungen: " & nOk & " OK, " & nFehler & " mit Fehler, " & _
                           nAbw & " abweichend von der Erwartung, " & nNeu & " neu"
    ws.Range("A2").Font.Bold = True
    ws.Range("A2").Font.Color = IIf(nFehler + nAbw > 0, RGB(192, 0, 0), RGB(0, 97, 0))
    Protokoll IIf(nFehler + nAbw > 0, "Warnung", "Info"), "Selbsttest: " & ws.Range("A2").Value
    ws.Activate

    If nNeu > 0 Then
        If MsgBox(ws.Range("A2").Value & vbLf & vbLf & nNeu & " Rechnung(en) stehen noch nicht in " & ERWARTUNG_DATEI & "." & vbLf & _
                  "Die jetzigen Ergebnisse als Erwartung speichern?" & vbLf & vbLf & _
                  "Nur mit Ja beantworten, wenn die Ergebnisse stimmen (Spalte Prüfung = OK).", _
                  vbYesNo + vbQuestion, TOOL_NAME) = vbYes Then
            ErwartungAnhaengen ordner & ERWARTUNG_DATEI, neu
            Protokoll "Info", "Selbsttest: " & nNeu & " Rechnung(en) in " & ordner & ERWARTUNG_DATEI & " aufgenommen."
        End If
    Else
        MsgBox ws.Range("A2").Value, IIf(nFehler + nAbw > 0, vbExclamation, vbInformation), TOOL_NAME
    End If
End Sub

' Dateien im Ordner mit einer Endung aus ABLAGE_ENDUNGEN, ohne Sperrdateien (~$), sortiert.
' ABLAGE_ENDUNGEN = "*" (TXT2E, Spool-Dateien ohne Endung): jede Datei außer Erwartung.csv
Private Function Musterdateien(ByVal ordner As String) As Collection
    Dim fso As Object, f As Object, n As String, endung As String, c As New Collection
    Dim arr() As String, i As Long, j As Long, tmp As String, anzahl As Long
    Set fso = CreateObject("Scripting.FileSystemObject")
    For Each f In fso.GetFolder(ordner).Files
        n = f.Name
        If ABLAGE_ENDUNGEN = "*" Then
            endung = IIf(Left$(n, 2) = "~$" Or StrComp(n, ERWARTUNG_DATEI, vbTextCompare) = 0, "", "*")
        ElseIf InStr(n, ".") > 0 And Left$(n, 2) <> "~$" Then
            endung = LCase$(Mid$(n, InStrRev(n, ".")))
        Else
            endung = ""
        End If
        If Len(endung) > 0 Then
            If endung = "*" Or InStr(1, ";" & LCase$(ABLAGE_ENDUNGEN) & ";", ";" & endung & ";") > 0 Then
                anzahl = anzahl + 1
                ReDim Preserve arr(1 To anzahl)
                arr(anzahl) = n
            End If
        End If
    Next f
    For i = 1 To anzahl - 1
        For j = i + 1 To anzahl
            If StrComp(arr(j), arr(i), vbTextCompare) < 0 Then tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
        Next j
    Next i
    For i = 1 To anzahl
        c.Add arr(i)
    Next i
    Set Musterdateien = c
End Function

Private Function PositionenAnzahl() As Long
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    PositionenAnzahl = LetzteZeile(ws, SP_TYP) - 1
    If PositionenAnzahl < 0 Then PositionenAnzahl = 0
End Function

Private Function SelbsttestBlatt() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(BLATT_SELBSTTEST)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = BLATT_SELBSTTEST
    End If
    ws.Cells.Clear
    ws.Range("A1").Value = TOOL_NAME & " " & TOOL_VERSION & ": Selbsttest vom " & Format$(Now, "dd.mm.yyyy hh:nn")
    ws.Range("A1").Font.Bold = True
    ws.Range("A3:H3").Value = Array("Datei", "RechNr", "Prüfung", "Netto", "MwSt", "Brutto", "Positionen", "Vergleich mit Erwartung")
    ws.Range("A3:H3").Font.Bold = True
    ws.Columns(1).ColumnWidth = 40
    ws.Columns(2).ColumnWidth = 12
    ws.Columns(3).ColumnWidth = 45
    ws.Columns("D:G").ColumnWidth = 12
    ws.Columns(8).ColumnWidth = 60
    SpaltenBlattWiederherstellen ws      ' gemerkte Breiten dieses Arbeitsplatzes (modSpalten)
    Set SelbsttestBlatt = ws
End Function

' Unterschiede zur Erwartung als Text, leer = gleich
Private Function Abweichung(ByVal e As Variant, ByVal rechNr As String, ByVal netto As Currency, ByVal mwst As Currency, _
                            ByVal brutto As Currency, ByVal pos As Long, ByVal ok As Boolean) As String
    Dim s As String
    If CStr(e(1)) <> rechNr Then s = s & "RechNr " & e(1) & " -> " & rechNr & "; "
    If CCur(e(2)) <> netto Then s = s & "Netto " & Format$(CCur(e(2)), "0.00") & " -> " & Format$(netto, "0.00") & "; "
    If CCur(e(3)) <> mwst Then s = s & "MwSt " & Format$(CCur(e(3)), "0.00") & " -> " & Format$(mwst, "0.00") & "; "
    If CCur(e(4)) <> brutto Then s = s & "Brutto " & Format$(CCur(e(4)), "0.00") & " -> " & Format$(brutto, "0.00") & "; "
    If CLng(e(5)) <> pos Then s = s & "Positionen " & e(5) & " -> " & pos & "; "
    If CBool(e(6)) <> ok Then s = s & "Prüfung " & IIf(CBool(e(6)), "OK", "Fehler") & " -> " & IIf(ok, "OK", "Fehler") & "; "
    Abweichung = s
End Function

' Erwartung.csv lesen: Schlüssel = Dateiname klein, Wert = Array(Datei, RechNr, Netto, MwSt, Brutto, Positionen, OK)
Private Function ErwartungLesen(ByVal pfad As String) As Object
    Dim d As Object, f As Integer, zeile As String, t() As String
    Set d = CreateObject("Scripting.Dictionary")
    Set ErwartungLesen = d
    If Not DateiVorhanden(pfad) Then Exit Function
    f = FreeFile
    Open pfad For Input As #f
    Do While Not EOF(f)
        Line Input #f, zeile
        t = Split(zeile, ";")
        If UBound(t) >= 6 Then
            If LCase$(t(0)) <> "datei" Then
                d(LCase$(t(0))) = Array(t(0), t(1), CCur(Val(t(2))), CCur(Val(t(3))), CCur(Val(t(4))), CLng(Val(t(5))), (UCase$(t(6)) = "OK"))
            End If
        End If
    Loop
    Close #f
End Function

' Zahlen mit Punkt (Val-kompatibel, unabhängig von den Ländereinstellungen)
Private Function CsvZeile(ByVal datei As String, ByVal rechNr As String, ByVal netto As Currency, ByVal mwst As Currency, _
                          ByVal brutto As Currency, ByVal pos As Long, ByVal ok As Boolean) As String
    CsvZeile = datei & ";" & rechNr & ";" & Trim$(Str$(netto)) & ";" & Trim$(Str$(mwst)) & ";" & Trim$(Str$(brutto)) & ";" & _
               pos & ";" & IIf(ok, "OK", "Fehler")
End Function

Private Sub ErwartungAnhaengen(ByVal pfad As String, ByVal zeilen As String)
    Dim f As Integer, neu As Boolean
    neu = Not DateiVorhanden(pfad)
    f = FreeFile
    Open pfad For Append As #f
    If neu Then Print #f, "Datei;RechNr;Netto;MwSt;Brutto;Positionen;Ergebnis"
    Print #f, zeilen;
    Close #f
End Sub
