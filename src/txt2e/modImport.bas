Attribute VB_Name = "modImport"
'==============================================================================
' Empfänger importieren (ab PDF2E 1.38.0 / XL2E 1.28.0 / TXT2E 1.8.0), gemeinsam
'
' Liest eine Excel-Liste mit Kundendaten (z. B. Mailadressen aus der
' Warenwirtschaft) ins Blatt "Empfaenger". Erste Zeile = Spaltenköpfe wie im
' Blatt "Empfaenger" (mindestens "Kundennr."), Reihenfolge beliebig, fremde
' Spalten werden ignoriert. Gelesen wird das erste Blatt.
' - Kundennr. neu: Zeile wird unten angefügt.
' - Kundennr. vorhanden: nur leere Felder werden gefüllt, nichts wird
'   überschrieben; abweichende Werte stehen als Warnung im Protokoll.
' Bei Mehrplatz wird jede Zeile ins Backend gespeichert (ZeileSpeichern).
' Aufruf: Makro <Produkt>_EmpfaengerImportieren.
'==============================================================================
Option Explicit

Private Const IMPORT_BLATT As String = "Empfaenger"

Public Sub EmpfaengerImportieren()
    If Not AktionBeginnen("Empfänger importieren") Then Exit Sub
    On Error GoTo Fehler
    EmpfaengerImportierenAblauf
    ExcelZuruecksetzen
    AktionBeenden
    Exit Sub
Fehler:
    AktionFehler "Empfänger importieren"
End Sub

Private Sub EmpfaengerImportierenAblauf()
    Dim datei As Variant, wbQ As Workbook, wsQ As Worksheet, wsE As Worksheet
    Dim zuordnung() As Long, spQ As Long, spE As Long, letzteQ As Long, letzteSpQ As Long
    Dim zQ As Long, zE As Long, schluessel As String, wert As String, alt As String
    Dim nNeu As Long, nErgaenzt As Long, nAbw As Long, nGleich As Long, geaendert As Boolean, neu As Boolean
    Dim spalten As String, nSpE As Long

    datei = Application.GetOpenFilename("Excel-Dateien (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls", , _
                                        "Empfänger-Liste importieren")
    If VarType(datei) = vbBoolean Then Exit Sub         ' Abbrechen
    If Not DateiVorhanden(CStr(datei)) Then
        MsgBox "Die Datei wurde nicht gefunden:" & vbLf & datei, vbExclamation, TOOL_NAME
        Exit Sub
    End If

    StammdatenLaden                                     ' Mehrplatz: aktueller Stand aus dem Backend
    Set wsE = ThisWorkbook.Worksheets(IMPORT_BLATT)
    EmpfaengerSpaltenSicherstellen                      ' Überschriften wie "Kunden-IBAN", "Steuernummer", "E-Mail Gutschrift" (Zuordnung der Listenspalten)
    nSpE = SP_E_GSMAIL

    Application.ScreenUpdating = False
    Application.EnableEvents = False                    ' keine Makros der Liste beim Öffnen
    Set wbQ = Workbooks.Open(CStr(datei), UpdateLinks:=0, ReadOnly:=True)
    Application.EnableEvents = True
    Set wsQ = wbQ.Worksheets(1)
    letzteSpQ = wsQ.Cells(1, wsQ.Columns.Count).End(xlToLeft).Column
    ReDim zuordnung(1 To letzteSpQ)
    For spQ = 1 To letzteSpQ
        For spE = 1 To nSpE
            If LCase$(Trim$(CStr(wsQ.Cells(1, spQ).Value))) = LCase$(Trim$(CStr(wsE.Cells(1, spE).Value))) Then
                zuordnung(spQ) = spE
                spalten = spalten & ", " & Trim$(CStr(wsE.Cells(1, spE).Value))
                Exit For
            End If
        Next spE
    Next spQ
    If Not SpalteZugeordnet(zuordnung, 1) Then
        wbQ.Close SaveChanges:=False
        ExcelZuruecksetzen
        MsgBox "In der ersten Zeile der Liste fehlt die Spalte '" & wsE.Cells(1, 1).Value & "'." & vbLf & _
               "Die Spaltenköpfe müssen wie im Blatt '" & IMPORT_BLATT & "' heißen.", vbExclamation, TOOL_NAME
        Exit Sub
    End If
    letzteQ = wsQ.Cells(wsQ.Rows.Count, QuellSpalte(zuordnung, 1)).End(xlUp).Row
    Application.ScreenUpdating = True
    If MsgBox(letzteQ - 1 & " Zeilen aus" & vbLf & datei & vbLf & "ins Blatt '" & IMPORT_BLATT & "' übernehmen?" & vbLf & vbLf & _
              "Spalten: " & Mid$(spalten, 3) & vbLf & _
              "Vorhandene Einträge werden nicht überschrieben, nur leere Felder gefüllt.", _
              vbQuestion + vbYesNo, TOOL_NAME) <> vbYes Then
        wbQ.Close SaveChanges:=False
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False                    ' gespeichert wird je Zeile unten
    For zQ = 2 To letzteQ
        schluessel = Trim$(CStr(wsQ.Cells(zQ, QuellSpalte(zuordnung, 1)).Value))
        If Len(schluessel) > 0 Then
            Application.StatusBar = "Empfänger importieren: " & zQ - 1 & " von " & letzteQ - 1
            zE = TabellenZeile(IMPORT_BLATT, schluessel)
            neu = (zE = 0)
            If neu Then zE = wsE.Cells(wsE.Rows.Count, 1).End(xlUp).Row + 1
            geaendert = neu
            For spQ = 1 To letzteSpQ
                spE = zuordnung(spQ)
                If spE > 0 Then
                    wert = Trim$(CStr(wsQ.Cells(zQ, spQ).Value))
                    alt = Trim$(CStr(wsE.Cells(zE, spE).Value))
                    If Len(wert) > 0 Then
                        If Len(alt) = 0 Then
                            wsE.Cells(zE, spE).NumberFormat = "@"
                            wsE.Cells(zE, spE).Value = wert
                            geaendert = True
                        ElseIf alt <> wert And spE > 1 Then
                            nAbw = nAbw + 1
                            Protokoll "Warnung", "Import Empfänger " & schluessel & ", Spalte '" & wsE.Cells(1, spE).Value & _
                                      "': im Blatt '" & alt & "', in der Liste '" & wert & "' - nicht überschrieben."
                        End If
                    End If
                End If
            Next spQ
            If neu Then
                nNeu = nNeu + 1
            ElseIf geaendert Then
                nErgaenzt = nErgaenzt + 1
            Else
                nGleich = nGleich + 1
            End If
            If geaendert Then
                If Not ZeileSpeichern(IMPORT_BLATT, zE) Then
                    Protokoll "Fehler", "Import Empfänger " & schluessel & ": Zeile nicht gespeichert, Import abgebrochen."
                    Exit For
                End If
            End If
        End If
    Next zQ
    Application.EnableEvents = True
    wbQ.Close SaveChanges:=False
    ExcelZuruecksetzen

    Protokoll "Info", "Empfänger importiert aus " & datei & ": " & nNeu & " neu, " & nErgaenzt & " ergänzt, " & _
                      nGleich & " unverändert, " & nAbw & " abweichende Werte nicht überschrieben."
    MsgBox "Empfänger importiert:" & vbLf & vbLf & _
           nNeu & " neu angelegt" & vbLf & nErgaenzt & " ergänzt (leere Felder gefüllt)" & vbLf & _
           nGleich & " unverändert" & vbLf & nAbw & " abweichende Werte nicht überschrieben (siehe Blatt 'Protokoll')", _
           vbInformation, TOOL_NAME
End Sub

' Wurde der Zielspalte sp eine Spalte der Liste zugeordnet?
Private Function SpalteZugeordnet(zuordnung() As Long, ByVal sp As Long) As Boolean
    SpalteZugeordnet = (QuellSpalte(zuordnung, sp) > 0)
End Function

' Spalte der Liste, die zur Zielspalte sp gehört (0 = keine)
Private Function QuellSpalte(zuordnung() As Long, ByVal sp As Long) As Long
    Dim i As Long
    For i = LBound(zuordnung) To UBound(zuordnung)
        If zuordnung(i) = sp Then QuellSpalte = i: Exit Function
    Next i
End Function
