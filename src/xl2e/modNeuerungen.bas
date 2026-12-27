Attribute VB_Name = "modNeuerungen"
'==============================================================================
' Neuerungen nach einem Update (ab PDF2E 1.64.0 / XL2E 1.56.0 / TXT2E 1.36.0)
'
' Der Starter (ab 1.4.3) kennt nach einem Update die bisherige und die neue
' Version. Er öffnet die Programmmappe und ruft NeuerungenZeigen(bisher, neu)
' auf, bevor das Programm startet. Das Fenster frmNeuerungen listet dann die
' Anwendertexte aller Versionen nach "bisher" bis zur aktuellen (Funktion
' Neuerungen in modProdukt). Liefert die Funktion False (oder fehlt sie in
' einer älteren Programmversion), zeigt der Starter seine bisherige Meldung
' "... wurde auf Version x umgestellt".
'
' Anwendertexte: modProdukt.Neuerungen, je Version ein kurzer Satz für die
' Sachbearbeiter. Leerer Text = nur interne Änderung, erscheint nicht.
' Versionen ohne Eintrag (älter als die erste Zeile in Neuerungen) werden mit
' einem Verweis auf das Blatt Versionshistorie zusammengefasst.
' Test: tests/neuerungen_test.py (jede neue Version braucht einen Eintrag).
'==============================================================================
Option Explicit

' Aufruf aus der Starter-Mappe: Application.Run "'<Mappe>'!NeuerungenZeigen", bisher, neu
' True = Fenster gezeigt (Starter zeigt keine eigene Meldung mehr)
Public Function NeuerungenZeigen(ByVal bisher As String, Optional ByVal neu As String = "") As Boolean
    Dim text As String
    On Error GoTo Fehler
    bisher = Trim$(bisher)
    If Len(neu) = 0 Then neu = TOOL_VERSION
    If Len(bisher) = 0 Then Exit Function
    If VersionsVergleich(bisher, TOOL_VERSION) >= 0 Then Exit Function    ' kein Update nach oben
    text = NeuerungenText(bisher)
    frmNeuerungen.Anzeigen TOOL_NAME & " " & TOOL_VERSION & DatumZusatz(TOOL_VERSION), _
        "Ihr Programm wurde aktualisiert. Bisherige Version: " & bisher & DatumZusatz(bisher) & ". Das ist neu:", text
    NeuerungenZeigen = True
    Exit Function
Fehler:
    NeuerungenZeigen = False                ' Starter zeigt dann seine eigene Meldung
End Function

' Zum Ausprobieren (Alt+F8 über <Produkt>_Neuerungen): Neuerungen seit einer
' frei gewählten Version anzeigen
Public Sub NeuerungenSeitVersion()
    Dim v As String
    v = InputBox("Neuerungen seit welcher Version anzeigen?" & vbLf & "(z. B. " & AeltesteNeuerung() & ")", TOOL_NAME, AeltesteNeuerung())
    If Len(Trim$(v)) = 0 Then Exit Sub
    If Not NeuerungenZeigen(v) Then MsgBox "Version " & v & " ist nicht älter als " & TOOL_VERSION & ".", vbInformation, TOOL_NAME
End Sub

' Text für das Fenster: je Version nach "bisher" eine Zwischenüberschrift
' "Version x vom tt.mm.jjjj" mit ihren Anwendertexten, neueste zuerst.
' Versionen ohne Anwendertext (nur intern) erscheinen nicht; ein Satz, der bei
' einer neueren Version schon steht, wird nicht wiederholt. Datum mit Uhrzeit,
' soweit die Versionsliste sie führt (ab PDF2E 1.64.2 / XL2E 1.56.2 / TXT2E 1.36.2).
Public Function NeuerungenText(ByVal bisher As String) As String
    Dim texte As Object, gesehen As Object, v As Variant, n As Variant
    Dim t As String, erg As String, ohneText As Boolean, nurIntern As Boolean
    Set texte = CreateObject("Scripting.Dictionary")
    For Each n In Neuerungen()
        texte(CStr(n(0))) = CStr(n(1))
    Next n
    Set gesehen = CreateObject("Scripting.Dictionary")
    For Each v In Versionen()
        If VersionsVergleich(CStr(v(0)), bisher) > 0 And VersionsVergleich(CStr(v(0)), TOOL_VERSION) <= 0 Then
            If texte.Exists(CStr(v(0))) Then
                t = Trim$(texte(CStr(v(0))))
                If Len(t) = 0 Then
                    nurIntern = True
                ElseIf gesehen.Exists(t) Then
                    nurIntern = True                ' gleicher Satz steht schon bei einer neueren Version
                Else
                    gesehen(t) = True
                    erg = erg & "Version " & CStr(v(0)) & " vom " & DatumText(CStr(v(1))) & vbCrLf & _
                          ChrW$(8226) & " " & t & vbCrLf & vbCrLf
                End If
            Else
                ohneText = True
            End If
        End If
    Next v
    If Len(erg) = 0 Then
        erg = "Diese Version enthält nur technische Verbesserungen im Hintergrund. " & _
              "An der Bedienung ändert sich für Sie nichts." & vbCrLf & vbCrLf
    ElseIf nurIntern Then
        erg = erg & "Dazu kleinere technische Verbesserungen im Hintergrund." & vbCrLf & vbCrLf
    End If
    If ohneText Then
        erg = erg & "Änderungen vor Version " & AeltesteNeuerung() & " stehen im Blatt 'Versionshistorie'." & vbCrLf
    Else
        erg = erg & "Alle Einzelheiten stehen im Blatt 'Versionshistorie'." & vbCrLf
    End If
    NeuerungenText = erg
End Function

' " vom tt.mm.jjjj" aus der Versionsliste, "" wenn die Version dort fehlt
Private Function DatumZusatz(ByVal version As String) As String
    Dim v As Variant
    On Error Resume Next
    For Each v In Versionen()
        If VersionsVergleich(CStr(v(0)), version) = 0 Then
            DatumZusatz = " vom " & DatumText(CStr(v(1)))
            Exit Function
        End If
    Next v
End Function

' Älteste Version mit Anwendertext (unterste Zeile in modProdukt.Neuerungen)
Private Function AeltesteNeuerung() As String
    Dim n As Variant
    For Each n In Neuerungen()
        AeltesteNeuerung = CStr(n(0))
    Next n
End Function

' "27.12.2026 22:40" -> "27.12.2026, 22:40 Uhr"; ohne Uhrzeit nur das Datum
Private Function DatumText(ByVal d As String) As String
    d = Trim$(d)
    If Len(d) > 10 Then
        DatumText = Left$(d, 10) & ", " & Trim$(Mid$(d, 11)) & " Uhr"
    Else
        DatumText = d
    End If
End Function

' -1, 0, 1 wie StrComp, Teile numerisch (1.9.0 < 1.10.0); fehlende Teile = 0
Public Function VersionsVergleich(ByVal a As String, ByVal b As String) As Long
    Dim ta() As String, tb() As String, i As Long, x As Long, y As Long, n As Long
    ta = Split(Trim$(a), ".")
    tb = Split(Trim$(b), ".")
    n = UBound(ta)
    If UBound(tb) > n Then n = UBound(tb)
    For i = 0 To n
        x = 0: y = 0
        If i <= UBound(ta) Then If IsNumeric(ta(i)) Then x = CLng(ta(i))
        If i <= UBound(tb) Then If IsNumeric(tb(i)) Then y = CLng(tb(i))
        If x < y Then VersionsVergleich = -1: Exit Function
        If x > y Then VersionsVergleich = 1: Exit Function
    Next i
End Function
