Attribute VB_Name = "modSpalten"
'==============================================================================
' Spaltenbreiten der Blätter je Arbeitsplatz merken (ab PDF2E 1.64.17 /
' XL2E 1.56.16 / TXT2E 1.36.17, Frank 28.12.2026: "die Spaltenbreite geht immer
' verloren"). Gemeinsames Modul (src/gemeinsam.txt).
'
' Ursache: Mit Backend wird die Programmmappe beim Schließen nicht gespeichert
' (modAnwendung.SpeicherfrageVermeiden), und ein Update ersetzt die Mappe. Eine
' geänderte Spaltenbreite ging dadurch beim nächsten Start verloren.
'
' Lösung: Breiten in der Registry des Windows-Benutzers (SaveSetting), Bereich
' HKEY_CURRENT_USER\Software\VB and VBA Program Settings\<Tool>\Spaltenbreiten, ein
' Wert je Blatt (Name des Blatts). Gilt je PC und Windows-Benutzer, auch bei
' schreibgeschützter Programmmappe und nach einem Update.
' - Zuordnung über die Überschrift in Zeile 1 (bleibt richtig, wenn ein Update
'   eine Spalte einfügt), wenn Zeile 1 mindestens zwei Überschriften hat; ohne,
'   mit doppelter Überschrift oder bei Blättern mit nur einem Titel in Zeile 1
'   (z. B. Einrichtung) über die Spaltennummer ("#3").
' - Bis 1.64.17 / 1.56.16 / 1.36.17 hieß der Bereich "Spalten". Dort konnten
'   falsche Breiten 16 stehen (BlattLaden setzte sie bei jedem Blattwechsel),
'   deshalb wird er beim Start gelöscht und nicht übernommen.
' - Blätter, die das Programm neu aufbaut (Einrichtung, Selbsttest), rufen danach
'   SpaltenBlattWiederherstellen auf.
' - Ausgeblendete Spalten (z. B. ID/Rev der Stammdaten) werden weder gemerkt noch
'   gesetzt, eingeblendet wird nie etwas.
' - Merken: beim Verlassen eines Blatts (Workbook_SheetActivate über
'   modDaten.DatenBlattAktiviert) und beim Schließen der Mappe (über
'   SpeicherfrageVermeiden), nur wenn sich etwas geändert hat.
' - Wiederherstellen: einmal beim Start (ProduktNachStart, nach der Einrichtungsprüfung). Bis dahin wird
'   nichts gemerkt, damit die Breiten der Mappe die gemerkten nicht überschreiben.
' - Die Mappe gilt danach nicht als geändert (keine zusätzliche Speicherfrage).
' - Zurücksetzen: Makro <Tool>_SpaltenZuruecksetzen.
'==============================================================================
Option Explicit

Private Const REG_BEREICH As String = "Spaltenbreiten"
Private Const REG_BEREICH_ALT As String = "Spalten"   ' bis 1.64.17 / 1.56.16 / 1.36.17, verworfen
Private Const MAX_SPALTEN As Long = 100            ' mehr Spalten werden nicht gemerkt
Private Const TRENNER_EINTRAG As String = "|"
Private mWartet As Boolean                         ' True vom Start bis zum Wiederherstellen
Private mAus As Boolean                            ' True nach SpaltenZuruecksetzen (bis Excel-Ende)
Private mLetztesBlatt As String                    ' zuletzt aktives Blatt (zum Merken beim Verlassen)
Private mGemerkt As Object                         ' Blattname -> zuletzt geschriebener Wert

' Anfang AnwendungStart: bis zum Wiederherstellen nichts merken
Public Sub SpaltenStartBeginn()
    mWartet = True
    mLetztesBlatt = ""
    On Error Resume Next
    DeleteSetting TOOL_NAME, REG_BEREICH_ALT        ' fehlt der Bereich: Fehler, wird übergangen
    Err.Clear
End Sub

' Nach dem Neuaufbau eines Blatts durch das Programm (Einrichtung, Selbsttest):
' gemerkte Breiten wieder darauf anwenden, Mappe bleibt ungeändert
Public Sub SpaltenBlattWiederherstellen(ByVal ws As Worksheet)
    Dim gespeichert As Boolean
    On Error Resume Next
    gespeichert = ThisWorkbook.Saved
    BlattWiederherstellen ws
    ThisWorkbook.Saved = gespeichert
    Err.Clear
End Sub

' ProduktNachStart (nach der Einrichtungsprüfung): gemerkte Breiten auf alle Blätter anwenden
Public Sub SpaltenbreitenWiederherstellen()
    Dim ws As Worksheet, gespeichert As Boolean, bild As Boolean, anzahl As Long
    On Error Resume Next
    gespeichert = ThisWorkbook.Saved
    bild = Application.ScreenUpdating
    Application.ScreenUpdating = False
    For Each ws In ThisWorkbook.Worksheets
        anzahl = anzahl + BlattWiederherstellen(ws)
    Next ws
    Application.ScreenUpdating = bild
    ThisWorkbook.Saved = gespeichert
    mWartet = False
    mLetztesBlatt = ActiveSheet.Name
    Err.Clear
    FensterLog "Spalten: " & anzahl & " Spaltenbreite(n) wiederhergestellt"
End Sub

' Workbook_SheetActivate (über DatenBlattAktiviert): das verlassene Blatt merken
Public Sub SpaltenBlattWechsel(ByVal sh As Object)
    On Error Resume Next
    If Len(mLetztesBlatt) > 0 And mLetztesBlatt <> sh.Name Then BlattMerken mLetztesBlatt
    mLetztesBlatt = sh.Name
End Sub

' Beim Schließen der Mappe (SpeicherfrageVermeiden): alle Blätter merken
Public Sub SpaltenbreitenMerken()
    Dim ws As Worksheet
    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        BlattMerken ws.Name
    Next ws
End Sub

' Makro <Tool>_SpaltenZuruecksetzen: gemerkte Breiten löschen; ab dem nächsten
' Start gelten die Breiten der Programmmappe
Public Sub SpaltenZuruecksetzen()
    On Error Resume Next
    DeleteSetting TOOL_NAME, REG_BEREICH
    Err.Clear
    mAus = True
    Set mGemerkt = Nothing
    MsgBox "Die gemerkten Spaltenbreiten sind gelöscht." & vbLf & _
           "Nach dem nächsten Start von " & TOOL_NAME & " gelten wieder die Standardbreiten.", _
           vbInformation, TOOL_NAME
End Sub

'------------------------------------------------------------------------------

Private Sub BlattMerken(ByVal blatt As String)
    Dim ws As Worksheet, wert As String
    If mWartet Or mAus Then Exit Sub
    On Error GoTo Ende
    Set ws = ThisWorkbook.Worksheets(blatt)
    wert = BreitenText(ws)
    If mGemerkt Is Nothing Then Set mGemerkt = CreateObject("Scripting.Dictionary")
    If mGemerkt.Exists(blatt) Then
        If mGemerkt(blatt) = wert Then Exit Sub
    ElseIf GetSetting(TOOL_NAME, REG_BEREICH, blatt, "") = wert Then
        mGemerkt(blatt) = wert
        Exit Sub
    End If
    If Len(wert) = 0 Then Exit Sub                  ' leeres Blatt: Gemerktes nicht löschen
    SaveSetting TOOL_NAME, REG_BEREICH, blatt, wert
    mGemerkt(blatt) = wert
Ende:
End Sub

' "Kundennr.<Tab>12.5|Name<Tab>34|#7<Tab>8" (Breite mit Punkt, unabhängig von der Ländereinstellung)
Private Function BreitenText(ByVal ws As Worksheet) As String
    Dim s As Long, letzte As Long, schl() As String, teile() As String, n As Long
    letzte = LetzteSpalte(ws)
    If letzte = 0 Then Exit Function
    schl = Schluesselliste(ws, letzte)
    ReDim teile(1 To letzte)
    For s = 1 To letzte
        If Not ws.Columns(s).Hidden Then
            n = n + 1
            teile(n) = schl(s) & vbTab & Trim$(Str$(ws.Columns(s).ColumnWidth))
        End If
    Next s
    If n = 0 Then Exit Function
    ReDim Preserve teile(1 To n)
    BreitenText = Join(teile, TRENNER_EINTRAG)
End Function

Private Function BlattWiederherstellen(ByVal ws As Worksheet) As Long
    Dim wert As String, eintraege() As String, i As Long, p As Long, schl As String
    Dim breite As Double, s As Long, letzte As Long, karte As Object, liste() As String
    On Error Resume Next                            ' ein fehlerhafter Eintrag oder ein geschütztes Blatt hält nichts auf
    wert = GetSetting(TOOL_NAME, REG_BEREICH, ws.Name, "")
    If Len(wert) = 0 Then Exit Function
    letzte = LetzteSpalte(ws)
    If letzte = 0 Then Exit Function
    Set karte = CreateObject("Scripting.Dictionary")
    liste = Schluesselliste(ws, letzte)
    For s = 1 To letzte
        If Not karte.Exists(liste(s)) Then karte.Add liste(s), s
    Next s
    eintraege = Split(wert, TRENNER_EINTRAG)
    For i = 0 To UBound(eintraege)
        p = InStr(eintraege(i), vbTab)
        If p > 1 Then
            schl = Left$(eintraege(i), p - 1)
            breite = Val(Mid$(eintraege(i), p + 1))
            If karte.Exists(schl) And breite > 0 And breite <= 255 Then
                s = karte(schl)
                If Not ws.Columns(s).Hidden Then
                    If Abs(ws.Columns(s).ColumnWidth - breite) > 0.01 Then
                        Err.Clear
                        ws.Columns(s).ColumnWidth = breite   ' geschütztes Blatt: Fehler, Spalte bleibt
                        If Err.Number = 0 Then BlattWiederherstellen = BlattWiederherstellen + 1
                    End If
                End If
            End If
        End If
    Next i
End Function

' Schlüssel je Spalte 1..letzte: Überschrift in Zeile 1, wenn sie im Blatt
' eindeutig ist und Zeile 1 mindestens zwei Überschriften hat, sonst
' "#Spaltennummer". Zeile 1 wird einmal gelesen.
Private Function Schluesselliste(ByVal ws As Worksheet, ByVal letzte As Long) As String()
    Dim werte As Variant, t() As String, s As Long, zahl As Object, belegt As Long
    ReDim t(1 To letzte)
    If letzte = 1 Then
        ReDim werte(1 To 1, 1 To 1)
        werte(1, 1) = ws.Cells(1, 1).Value
    Else
        werte = ws.Range(ws.Cells(1, 1), ws.Cells(1, letzte)).Value
    End If
    Set zahl = CreateObject("Scripting.Dictionary")
    For s = 1 To letzte
        t(s) = UeberschriftText(werte(1, s))
        If Len(t(s)) > 0 Then zahl(t(s)) = zahl(t(s)) + 1: belegt = belegt + 1
    Next s
    For s = 1 To letzte
        If Len(t(s)) > 0 Then
            If zahl(t(s)) > 1 Or belegt < 2 Then t(s) = ""
        End If
        If Len(t(s)) = 0 Then t(s) = "#" & s
    Next s
    Schluesselliste = t
End Function

Private Function UeberschriftText(ByVal v As Variant) As String
    Dim t As String
    If IsError(v) Then Exit Function
    t = CStr(v)
    t = Replace(Replace(Replace(Replace(t, vbCr, " "), vbLf, " "), vbTab, " "), TRENNER_EINTRAG, " ")
    t = Trim$(t)
    If Left$(t, 1) = "#" Then t = "'" & t           ' nie mit einer Spaltennummer verwechseln
    UeberschriftText = t
End Function

' Letzte benutzte Spalte (höchstens MAX_SPALTEN), 0 bei leerem Blatt
Private Function LetzteSpalte(ByVal ws As Worksheet) As Long
    Dim r As Range
    Set r = ws.UsedRange
    LetzteSpalte = r.Column + r.Columns.Count - 1
    If LetzteSpalte > MAX_SPALTEN Then LetzteSpalte = MAX_SPALTEN
    If LetzteSpalte = 1 And r.Rows.Count = 1 Then
        If IsEmpty(ws.Cells(1, 1).Value) Then LetzteSpalte = 0
    End If
End Function
