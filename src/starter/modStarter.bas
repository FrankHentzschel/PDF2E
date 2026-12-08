Attribute VB_Name = "modStarter"
'==============================================================================
' Starter für PDF2E, XL2E und TXT2E (eine Mappe für alle Produkte)
'
' Die Starter-Mappe (Start.xlsm, ältere Plätze: Start_PDF2E.xlsm) liegt lokal,
' die Desktop-Verknüpfung zeigt auf sie. Welches Produkt sie startet, steht im
' Blatt "Starter" unter "Produkt". Beim Öffnen:
'   1. Einstellungen und Pfade prüfen (Blatt "Starter")
'   2. Ist der letzte Start nicht fertig geworden (Merker <Produkt>.start im
'      lokalen Programmordner), Vorversion anbieten
'   3. Vorgegebene Version bestimmen:
'        - Versionsdatei <Produkt>.version.txt im Update-Ordner vorhanden:
'          deren "Version" gilt, auch wenn sie niedriger ist als die lokale
'          (Rückschritt bzw. Korrekturversion zentral steuerbar)
'        - sonst wie bisher: Version der Mappe im Update-Ordner (Blatt Start,
'          Zelle Z1), geholt wird nur eine neuere
'   4. Weicht die lokale Version ab: Mappe unter Temp-Namen kopieren, prüfen
'      (Größe, Version), bisherige Mappe in "Vorversionen" sichern (die zwei
'      neuesten bleiben), dann ersetzen
'   5. Lokale Mappe ohne Ereignisse öffnen, Bereich 2 in das Blatt
'      "Arbeitsplatz" übertragen, Programm starten (AnwendungStart)
'   6. Liegt im Update-Ordner ein neuerer Starter (Start.version.txt +
'      Start.xlsm), ersetzt sich der Starter selbst; die Einträge im Blatt
'      "Starter" werden in die neue Mappe übernommen
'
' Vorversion: beim Öffnen Strg oder Umschalt gedrückt halten, dann zeigt der
' Starter sein Blatt mit den Schaltflächen "Jetzt starten" und "Vorversion
' starten". Die Vorversion läuft einmalig; beim nächsten normalen Start gilt
' wieder die Vorgabe aus dem Update-Ordner.
'
' Pfade dürfen absolut (C:\..., \\SERVER\...) oder relativ zum Ordner dieser
' Starter-Mappe angegeben werden (z. B. Programm, .\Daten\PDF2E_Daten.accdb,
' ..\Update). Relative Pfade werden beim Start in absolute umgerechnet, auch
' die Pfade aus Bereich 2 (Einträge mit "Pfad" oder "Ordner" im Namen).
'
' Ereignisse schreibt der Starter in Starter.log im lokalen Programmordner.
'==============================================================================
Option Explicit

Private Const BLATT As String = "Starter"
Private Const BEREICH2 As String = "Einstellung für die Programmmappe"
Private Const STARTER_VERSION As String = "1.2.1"
Private Const PRODUKTE As String = "|PDF2E|XL2E|TXT2E|"
Private Const ORDNER_VORVERSIONEN As String = "Vorversionen"
Private Const VORVERSIONEN_BEHALTEN As Long = 2
Private Const STARTER_NAME As String = "Start"            ' Start.xlsm / Start.version.txt im Update-Ordner
Private Const PROTOKOLL_DATEI As String = "Starter.log"

Private mLokal As String                ' lokaler Programmordner (für Protokoll und Vorversionen)

#If VBA7 Then
    Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
#Else
    Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
#End If

' Aufruf aus Workbook_Open
Public Sub StarterOeffnen()
    If GetKeyState(&H11) < 0 Or GetKeyState(&H10) < 0 Then       ' Strg oder Umschalt gedrückt
        On Error Resume Next
        SchaltflaechenSicherstellen
        On Error GoTo 0
        ThisWorkbook.Worksheets(BLATT).Activate
        Exit Sub
    End If
    Application.OnTime Now, "'" & ThisWorkbook.Name & "'!Starten"    ' erst nach dem vollständigen Öffnen
End Sub

' Makro für die Schaltfläche "Jetzt starten" (und den normalen Start)
Public Sub Starten()
    StartAblauf False
End Sub

' Makro für die Schaltfläche "Vorversion starten": einmalig, ohne Update
Public Sub VorversionStarten()
    StartAblauf True
End Sub

Private Sub StartAblauf(ByVal vorversion As Boolean)
    Dim produkt As String, quelle As String, mappe As String, lok As String
    Dim vLok As String, vNeu As String, wb As Workbook, ereignisse As Boolean
    Dim geaendert As Long, meldung As String, vv As String, merker As String

    On Error GoTo Fehler
    produkt = UCase$(Wert("Produkt"))
    quelle = PfadAbsolut(OhneBackslash(Wert("Update-Ordner")))
    mLokal = PfadAbsolut(OhneBackslash(Wert("Programmordner lokal")))
    If InStr(1, PRODUKTE, "|" & produkt & "|") = 0 Or Len(produkt) = 0 Then Abbruch "Produkt muss PDF2E, XL2E oder TXT2E sein (Blatt '" & BLATT & "')."
    If Len(mLokal) = 0 Then Abbruch "Bitte 'Programmordner lokal' eintragen."
    mappe = produkt & ".xlsm"
    lok = mLokal & "\" & mappe
    merker = mLokal & "\" & produkt & ".start"

    ' Programm schon offen: nur nach vorne holen
    If MappeOffen(mappe) Then
        Workbooks(mappe).Activate
        ThisWorkbook.Close False
        Exit Sub
    End If

    If Not OrdnerExistiert(mLokal) Then
        On Error Resume Next
        OrdnerAnlegen mLokal
        On Error GoTo Fehler
        If Not OrdnerExistiert(mLokal) Then Abbruch "Der lokale Programmordner fehlt und kann nicht angelegt werden:" & vbLf & mLokal & vbLf & _
            "Laufwerk vorhanden, Schreibrechte? Bitte 'Programmordner lokal' prüfen."
    End If
    AltSicherungUebernehmen produkt, lok
    If DateiDa(lok) Then vLok = VersionLesen(lok)

    ' Letzter Start nicht fertig geworden? Dann Vorversion anbieten
    If Not vorversion And DateiDa(merker) Then
        DateiLoeschen merker
        vv = VorversionSuchen(produkt, vLok)
        Protokoll "Letzter Start von " & produkt & " " & vLok & " wurde nicht abgeschlossen."
        If Len(vv) > 0 Then
            If MsgBox("Der letzte Start von " & produkt & " " & vLok & " wurde nicht abgeschlossen." & vbLf & vbLf & _
                      "Soll einmalig die Vorversion " & VersionAusName(vv, produkt) & " gestartet werden?" & vbLf & _
                      "(Nein = Version " & vLok & " erneut starten)", vbQuestion + vbYesNo, "Starter") = vbYes Then vorversion = True
        End If
    End If

    If vorversion Then
        vv = VorversionSuchen(produkt, vLok)
        If Len(vv) = 0 Then Abbruch "Es ist keine Vorversion vorhanden (Ordner " & mLokal & "\" & ORDNER_VORVERSIONEN & ")."
        vNeu = VersionAusName(vv, produkt)
        Application.StatusBar = "Starter: Vorversion " & vNeu & " wird geladen ..."
        Installieren vv, lok, produkt, vLok, vNeu, 0
        Protokoll "Vorversion " & vNeu & " einmalig gestartet (bisher " & IIf(Len(vLok) > 0, vLok, "keine lokale Mappe") & ")."
        meldung = produkt & " startet einmalig mit der Vorversion " & vNeu & "." & vbLf & _
                  "Beim nächsten normalen Start wird wieder die vorgegebene Version geladen."
    Else
        vNeu = UpdatePruefen(quelle, lok, produkt, vLok)
        If Len(vNeu) > 0 Then meldung = produkt & " wurde auf Version " & vNeu & " umgestellt" & _
                                        IIf(Len(vLok) > 0, " (bisher " & vLok & ").", ".")
    End If
    If Not DateiDa(lok) Then Abbruch "Keine Programmmappe gefunden:" & vbLf & lok

    ' Lokale Mappe ohne Workbook_Open öffnen, Einstellungen abgleichen
    ereignisse = Application.EnableEvents
    Application.EnableEvents = False
    Set wb = Workbooks.Open(lok, UpdateLinks:=0)
    Application.EnableEvents = ereignisse
    geaendert = EinstellungenAbgleichen(wb)
    If geaendert > 0 Then wb.Save
    Application.StatusBar = False

    If Len(meldung) > 0 Then MsgBox meldung, vbInformation, "Starter"

    ' Merker: bleibt er stehen (Absturz beim Start), bietet der nächste Start die Vorversion an
    TextSchreiben merker, VersionLesenOffen(wb) & vbTab & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Application.Run "'" & wb.Name & "'!AnwendungStart"
    DateiLoeschen merker

    If Not vorversion Then StarterAktualisieren quelle
    ThisWorkbook.Close False
    Exit Sub

Fehler:
    Dim nr As Long, txt As String
    nr = Err.Number: txt = Err.Description
    Application.EnableEvents = True
    Application.StatusBar = False
    Protokoll "Fehler: " & txt
    On Error Resume Next
    ThisWorkbook.Worksheets(BLATT).Activate
    SchaltflaechenSicherstellen
    MsgBox "Start nicht möglich:" & vbLf & txt & FehlerHinweis(nr) & vbLf & vbLf & _
           "Einstellungen im Blatt '" & BLATT & "' prüfen und 'Jetzt starten' wählen.", vbExclamation, "Starter " & STARTER_VERSION
End Sub

'------------------------------------------------------------------------------
' Update-Prüfung. Rückgabe: geladene Version, leer = nichts geändert.
' Ohne erreichbaren Update-Ordner wird mit der lokalen Mappe gestartet.
'------------------------------------------------------------------------------
Private Function UpdatePruefen(ByVal quelle As String, ByVal lok As String, ByVal produkt As String, ByVal vLok As String) As String
    Dim vd As Object, netz As String, vZiel As String, groesse As Double, vorgabe As Boolean, laden As Boolean

    If Len(quelle) = 0 Then Exit Function                 ' keine Update-Prüfung eingestellt
    If Not OrdnerExistiert(quelle) Then
        If Not DateiDa(lok) Then Abbruch "Der Update-Ordner ist nicht erreichbar und lokal gibt es noch keine Programmmappe:" & vbLf & quelle
        Protokoll "Update-Ordner nicht erreichbar: " & quelle
        MsgBox "Der Update-Ordner ist nicht erreichbar:" & vbLf & quelle & vbLf & vbLf & _
               "Es wird ohne Update-Prüfung gestartet.", vbExclamation, "Starter"
        Exit Function
    End If

    Set vd = VersionsdateiLesen(quelle & "\" & produkt & ".version.txt")
    If Not vd Is Nothing Then
        vorgabe = True
        vZiel = vd("Version")
        netz = quelle & "\" & IIf(Len(vd("Datei")) > 0, vd("Datei"), produkt & ".xlsm")
        groesse = Val(vd("Groesse"))
        If Len(vZiel) = 0 Then Abbruch "In der Versionsdatei fehlt die Zeile 'Version=...':" & vbLf & quelle & "\" & produkt & ".version.txt"
    Else
        netz = quelle & "\" & produkt & ".xlsm"
    End If
    If Not DateiDa(netz) Then
        If Not DateiDa(lok) Then Abbruch "Im Update-Ordner liegt keine Programmmappe:" & vbLf & netz
        If vorgabe Then Protokoll "Mappe aus der Versionsdatei fehlt: " & netz
        Exit Function
    End If
    If Not vorgabe Then vZiel = VersionLesen(netz)

    If Not DateiDa(lok) Then
        laden = True
    ElseIf vorgabe Then
        laden = (VersionVergleich(vZiel, vLok) <> 0)      ' Vorgabe gilt, auch niedriger
    Else
        laden = (VersionVergleich(vZiel, vLok) > 0)       ' ohne Versionsdatei nur neuere
    End If
    If Not laden Then Exit Function

    Application.StatusBar = "Starter: Version " & vZiel & " wird geladen ..."
    Installieren netz, lok, produkt, vLok, vZiel, groesse
    Protokoll produkt & " " & vZiel & " geladen aus " & netz & " (bisher " & IIf(Len(vLok) > 0, vLok, "keine") & ")."
    UpdatePruefen = vZiel
End Function

'------------------------------------------------------------------------------
' Mappe "von" als lokale Programmmappe einsetzen: erst unter Temp-Namen
' kopieren und prüfen, dann die bisherige sichern und ersetzen. So bleibt bei
' einem Abbruch die bisherige lokale Mappe unverändert.
'------------------------------------------------------------------------------
Private Sub Installieren(ByVal von As String, ByVal lok As String, ByVal produkt As String, _
                         ByVal vLok As String, ByVal vZiel As String, ByVal groesse As Double)
    Dim fso As Object, tmp As String, vTmp As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    tmp = mLokal & "\~" & produkt & "_neu.xlsm"
    If DateiDa(tmp) Then fso.DeleteFile tmp, True
    ' FileSystemObject statt FileCopy: kopiert auch, wenn die Quelle anderswo geöffnet ist
    fso.CopyFile von, tmp, True
    If groesse > 0 Then
        If fso.GetFile(tmp).Size <> groesse Then
            fso.DeleteFile tmp, True
            Abbruch "Die Programmmappe im Update-Ordner ist unvollständig (Größe stimmt nicht mit der Versionsdatei überein):" & vbLf & von & vbLf & _
                    "Bitte später erneut starten oder den Betreuer informieren."
        End If
    End If
    If Len(vZiel) > 0 Then
        vTmp = VersionLesen(tmp)
        If VersionVergleich(vTmp, vZiel) <> 0 Then
            fso.DeleteFile tmp, True
            Abbruch "Die Programmmappe hat Version " & IIf(Len(vTmp) > 0, vTmp, "(unbekannt)") & ", erwartet wird " & vZiel & ":" & vbLf & von
        End If
    End If
    If DateiDa(lok) Then
        VorversionSichern lok, produkt, vLok
        fso.DeleteFile lok, True
    End If
    fso.MoveFile tmp, lok
    VorversionenAufraeumen produkt
End Sub

'------------------------------------------------------------------------------
' Vorversionen: <lokal>\Vorversionen\<Produkt>_<Version>.xlsm
'------------------------------------------------------------------------------
Private Sub VorversionSichern(ByVal lok As String, ByVal produkt As String, ByVal v As String)
    Dim ordner As String
    ordner = mLokal & "\" & ORDNER_VORVERSIONEN
    On Error GoTo Fehler
    If Not OrdnerExistiert(ordner) Then OrdnerAnlegen ordner
    CreateObject("Scripting.FileSystemObject").CopyFile lok, ordner & "\" & produkt & "_" & IIf(Len(v) > 0, v, "0") & ".xlsm", True
    Exit Sub
Fehler:
    ' Sicherung geöffnet oder schreibgeschützt: Update trotzdem fortsetzen
    Protokoll "Sicherung der Version " & v & " übersprungen: " & Err.Description
End Sub

' Neueste Vorversion unterhalb der lokalen Version, sonst die neueste andere.
' Rückgabe: vollständiger Pfad oder leer.
Private Function VorversionSuchen(ByVal produkt As String, ByVal vLok As String) As String
    Dim f As Variant, v As String, bestUnter As String, vUnter As String, bestAnder As String, vAnder As String
    For Each f In Vorversionen(produkt)
        v = VersionAusName(CStr(f), produkt)
        If VersionVergleich(v, vLok) <> 0 Then
            If VersionVergleich(v, vLok) < 0 Then
                If Len(bestUnter) = 0 Or VersionVergleich(v, vUnter) > 0 Then bestUnter = CStr(f): vUnter = v
            Else
                If Len(bestAnder) = 0 Or VersionVergleich(v, vAnder) > 0 Then bestAnder = CStr(f): vAnder = v
            End If
        End If
    Next f
    If Len(bestUnter) > 0 Then VorversionSuchen = bestUnter Else VorversionSuchen = bestAnder
End Function

' Nur die neuesten VORVERSIONEN_BEHALTEN Versionen behalten
Private Sub VorversionenAufraeumen(ByVal produkt As String)
    Dim liste As Collection, f As Variant, i As Long, j As Long, n As Long, a() As String, t As String
    Set liste = Vorversionen(produkt)
    n = liste.Count
    If n <= VORVERSIONEN_BEHALTEN Then Exit Sub
    ReDim a(1 To n)
    For Each f In liste
        i = i + 1: a(i) = CStr(f)
    Next f
    For i = 1 To n - 1                                    ' absteigend nach Version sortieren
        For j = i + 1 To n
            If VersionVergleich(VersionAusName(a(j), produkt), VersionAusName(a(i), produkt)) > 0 Then t = a(i): a(i) = a(j): a(j) = t
        Next j
    Next i
    On Error Resume Next
    For i = VORVERSIONEN_BEHALTEN + 1 To n
        CreateObject("Scripting.FileSystemObject").DeleteFile a(i), True
    Next i
End Sub

Private Function Vorversionen(ByVal produkt As String) As Collection
    Dim fso As Object, ordner As String, f As Object
    Set Vorversionen = New Collection
    ordner = mLokal & "\" & ORDNER_VORVERSIONEN
    If Not OrdnerExistiert(ordner) Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    For Each f In fso.GetFolder(ordner).Files
        If UCase$(f.Name) Like UCase$(produkt) & "_*.XLSM" Then Vorversionen.Add f.Path
    Next f
End Function

Private Function VersionAusName(ByVal pfad As String, ByVal produkt As String) As String
    Dim n As String
    n = CreateObject("Scripting.FileSystemObject").GetBaseName(pfad)
    VersionAusName = Mid$(n, Len(produkt) + 2)
End Function

' Starter bis 1.1.x sicherten als <Produkt>_alt.xlsm im Programmordner: einmalig übernehmen
Private Sub AltSicherungUebernehmen(ByVal produkt As String, ByVal lok As String)
    Dim alt As String, v As String
    alt = mLokal & "\" & produkt & "_alt.xlsm"
    If Not DateiDa(alt) Then Exit Sub
    On Error GoTo Fehler
    v = VersionLesen(alt)
    VorversionSichern alt, produkt, v
    CreateObject("Scripting.FileSystemObject").DeleteFile alt, True
    VorversionenAufraeumen produkt
    Exit Sub
Fehler:
    Protokoll "Alte Sicherung " & alt & " nicht übernommen: " & Err.Description
End Sub

'------------------------------------------------------------------------------
' Selbst-Update des Starters: Start.version.txt und Start.xlsm im Update-Ordner.
' Läuft nach dem Programmstart; Fehler werden nur protokolliert.
'------------------------------------------------------------------------------
Private Sub StarterAktualisieren(ByVal quelle As String)
    Dim vd As Object, neu As String, tmp As String, ziel As String, wbNeu As Workbook, ereignisse As Boolean
    Dim fso As Object, schritt As String, vZiel As String

    If Len(quelle) = 0 Then Exit Sub
    On Error GoTo Fehler
    schritt = "Versionsdatei lesen"
    Set vd = VersionsdateiLesen(quelle & "\" & STARTER_NAME & ".version.txt")
    If vd Is Nothing Then Exit Sub
    vZiel = vd("Version")
    If Len(vZiel) = 0 Or VersionVergleich(vZiel, STARTER_VERSION) = 0 Then Exit Sub
    neu = quelle & "\" & IIf(Len(vd("Datei")) > 0, vd("Datei"), STARTER_NAME & ".xlsm")
    If Not DateiDa(neu) Then Exit Sub
    If StrComp(neu, ThisWorkbook.FullName, vbTextCompare) = 0 Then Exit Sub    ' Master-Starter im Update-Ordner selbst

    Set fso = CreateObject("Scripting.FileSystemObject")
    ziel = ThisWorkbook.FullName
    tmp = ThisWorkbook.Path & "\~" & STARTER_NAME & "_neu.xlsm"
    schritt = "Kopieren"
    If DateiDa(tmp) Then fso.DeleteFile tmp, True
    fso.CopyFile neu, tmp, True
    If Val(vd("Groesse")) > 0 Then
        If fso.GetFile(tmp).Size <> Val(vd("Groesse")) Then
            fso.DeleteFile tmp, True
            Protokoll "Starter " & vZiel & " im Update-Ordner unvollständig, nicht übernommen."
            Exit Sub
        End If
    End If

    ' Einträge dieses Starters in die neue Mappe übernehmen
    schritt = "Einstellungen übernehmen"
    ereignisse = Application.EnableEvents
    Application.EnableEvents = False
    Set wbNeu = Workbooks.Open(tmp, UpdateLinks:=0)
    Application.EnableEvents = ereignisse
    StarterWerteUebertragen ThisWorkbook.Worksheets(BLATT), wbNeu.Worksheets(BLATT)
    wbNeu.Close True
    Set wbNeu = Nothing

    ' Diese Mappe freigeben (schreibgeschützt weiter offen) und ersetzen
    schritt = "Ersetzen"
    ThisWorkbook.ChangeFileAccess Mode:=xlReadOnly
    fso.DeleteFile ziel, True
    fso.MoveFile tmp, ziel
    Protokoll "Starter von " & STARTER_VERSION & " auf " & vZiel & " aktualisiert."
    Exit Sub

Fehler:
    Application.EnableEvents = True
    Protokoll "Starter-Update auf " & vZiel & " fehlgeschlagen (" & schritt & "): " & Err.Description
    On Error Resume Next
    If Not wbNeu Is Nothing Then wbNeu.Close False
End Sub

' Werte (Spalte B) aus dem bisherigen Blatt "Starter" in das neue übertragen.
' Bereich 1: je Eintrag mit gleichem Namen. Bereich 2: die ganze Liste.
Private Sub StarterWerteUebertragen(ByVal alt As Worksheet, ByVal neu As Worksheet)
    Dim b2Alt As Range, b2Neu As Range, z As Long, k As String, zNeu As Long

    Set b2Alt = alt.Columns(1).Find(What:=BEREICH2, LookIn:=xlValues, LookAt:=xlWhole)
    Set b2Neu = neu.Columns(1).Find(What:=BEREICH2, LookIn:=xlValues, LookAt:=xlWhole)
    If b2Alt Is Nothing Or b2Neu Is Nothing Then Err.Raise vbObjectError + 3, , "Bereich '" & BEREICH2 & "' fehlt im Blatt '" & BLATT & "'."

    ' Ab Zeile 4: Titel/Hinweis oben nicht vergleichen (Range.Find bricht bei Texten
    ' über 255 Zeichen mit Fehler 13 ab, daher eigener Vergleich je Zeile)
    For z = 4 To b2Alt.Row - 1
        k = ZellText(alt.Cells(z, 1))
        If Len(k) > 0 Then
            For zNeu = 4 To b2Neu.Row - 1
                If StrComp(ZellText(neu.Cells(zNeu, 1)), k, vbTextCompare) = 0 Then
                    neu.Cells(zNeu, 2).Value = alt.Cells(z, 2).Value
                    Exit For
                End If
            Next zNeu
        End If
    Next z

    ' Bereich 2: Liste des neuen Starters durch die bisherige ersetzen
    zNeu = b2Neu.Row + 1
    Do While Len(ZellText(neu.Cells(zNeu, 1))) > 0
        zNeu = zNeu + 1
    Loop
    If zNeu > b2Neu.Row + 1 Then neu.Range(neu.Cells(b2Neu.Row + 1, 1), neu.Cells(zNeu - 1, 3)).Delete xlShiftUp
    z = b2Alt.Row + 1
    zNeu = b2Neu.Row + 1
    Do While Len(ZellText(alt.Cells(z, 1))) > 0
        neu.Range(neu.Cells(zNeu, 1), neu.Cells(zNeu, 3)).Insert xlShiftDown
        alt.Range(alt.Cells(z, 1), alt.Cells(z, 3)).Copy neu.Cells(zNeu, 1)
        z = z + 1: zNeu = zNeu + 1
    Loop
End Sub

'------------------------------------------------------------------------------
' Schaltflächen im Blatt "Starter" (werden bei Bedarf angelegt)
'------------------------------------------------------------------------------
' Einmalig oder nach Änderungen ausführen (Alt+F8); läuft auch beim Öffnen mit Strg/Umschalt
Public Sub StarterEinrichten()
    SchaltflaechenSicherstellen True
End Sub

Private Sub SchaltflaechenSicherstellen(Optional ByVal neu As Boolean = False)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(BLATT)
    Schaltflaeche ws, "Starter_Starten", "Jetzt starten", "Starten", 0, neu
    Schaltflaeche ws, "Starter_Vorversion", "Vorversion starten", "VorversionStarten", 36, neu
End Sub

Private Sub Schaltflaeche(ByVal ws As Worksheet, ByVal shpName As String, ByVal beschriftung As String, _
                          ByVal makro As String, ByVal versatz As Single, ByVal neu As Boolean)
    Dim shp As Shape, i As Long
    For i = ws.Shapes.Count To 1 Step -1
        If ws.Shapes(i).Name = shpName Then
            If Not neu Then Exit Sub
            ws.Shapes(i).Delete
        End If
    Next i
    Set shp = ws.Shapes.AddShape(5, ws.Range("D5").Left + 8, ws.Range("D5").Top + versatz, 140, 28)    ' abgerundetes Rechteck
    With shp
        .Name = shpName
        .OnAction = makro
        .Fill.ForeColor.RGB = RGB(122, 74, 18)
        .Line.Visible = msoFalse
        .TextFrame2.TextRange.Text = beschriftung
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextFrame2.TextRange.ParagraphFormat.Alignment = 2
        .TextFrame2.VerticalAnchor = 3
    End With
End Sub

'------------------------------------------------------------------------------
' Für Frank: Versionsdatei für diesen Starter schreiben (Start.version.txt
' neben dieser Mappe). Ablauf: Starter-Mappe mit gedrückter Umschalttaste
' öffnen, Code importieren, speichern, Alt+F8 > StarterVersionsdateiSchreiben.
' Mappe und Versionsdatei dann in den Update-Ordner kopieren (Mappe als
' Start.xlsm).
'------------------------------------------------------------------------------
Public Sub StarterVersionsdateiSchreiben()
    Dim pfad As String
    ThisWorkbook.Save
    pfad = ThisWorkbook.Path & "\" & STARTER_NAME & ".version.txt"
    TextSchreiben pfad, "Version=" & STARTER_VERSION & vbCrLf & _
                        "Datei=" & STARTER_NAME & ".xlsm" & vbCrLf & _
                        "Groesse=" & FileLen(ThisWorkbook.FullName) & vbCrLf & _
                        "Stand=" & Format$(Now, "yyyy-mm-dd hh:nn")
    MsgBox "Versionsdatei geschrieben:" & vbLf & pfad & vbLf & vbLf & _
           "Diese Mappe als " & STARTER_NAME & ".xlsm zusammen mit der Versionsdatei in den Update-Ordner kopieren." & vbLf & _
           "Wird die Mappe danach noch einmal gespeichert, das Makro erneut ausführen (Größe ändert sich).", vbInformation, "Starter " & STARTER_VERSION
End Sub

Private Sub Abbruch(ByVal text As String)
    Err.Raise vbObjectError + 1, , text
End Sub

'------------------------------------------------------------------------------
' Versionsdatei lesen: Zeilen "Schlüssel=Wert", # = Kommentar.
' Rückgabe: Dictionary (Version, Datei, Groesse immer vorhanden) oder Nothing.
'------------------------------------------------------------------------------
Private Function VersionsdateiLesen(ByVal pfad As String) As Object
    Dim f As Integer, zeile As String, p As Long, d As Object
    If Not DateiDa(pfad) Then Exit Function
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1                                      ' TextCompare
    d("Version") = "": d("Datei") = "": d("Groesse") = ""
    f = FreeFile
    Open pfad For Input As #f
    Do While Not EOF(f)
        Line Input #f, zeile
        zeile = Trim$(Replace(zeile, ChrW$(&HFEFF), ""))
        If Left$(zeile, 3) = "ï»¿" Then zeile = Mid$(zeile, 4)    ' UTF-8-BOM
        p = InStr(zeile, "=")
        If p > 1 And Left$(zeile, 1) <> "#" Then d(Trim$(Left$(zeile, p - 1))) = Trim$(Mid$(zeile, p + 1))
    Loop
    Close #f
    Set VersionsdateiLesen = d
End Function

'------------------------------------------------------------------------------
' Version lesen: zuerst aus der geschlossenen Mappe (ExecuteExcel4Macro),
' sonst schreibgeschützt öffnen. Leer = unbekannt (ältere Mappe).
'------------------------------------------------------------------------------
Private Function VersionLesen(ByVal pfad As String) As String
    Dim ordner As String, datei As String, v As Variant, wb As Workbook, ereignisse As Boolean
    ordner = Left$(pfad, InStrRev(pfad, "\") - 1)
    datei = Mid$(pfad, InStrRev(pfad, "\") + 1)
    On Error Resume Next
    v = Application.ExecuteExcel4Macro("'" & ordner & "\[" & datei & "]Start'!R1C26")
    If Err.Number = 0 And Not IsError(v) Then
        If Len(CStr(v)) > 0 And CStr(v) <> "0" Then
            VersionLesen = CStr(v)
            Exit Function
        End If
    End If
    Err.Clear
    ' Rückfall
    ereignisse = Application.EnableEvents
    Application.EnableEvents = False
    Set wb = Workbooks.Open(pfad, UpdateLinks:=0, ReadOnly:=True)
    Application.EnableEvents = ereignisse
    If Not wb Is Nothing Then
        VersionLesen = Trim$(CStr(wb.Worksheets("Start").Range("Z1").Value))
        wb.Close False
    End If
End Function

Private Function VersionLesenOffen(ByVal wb As Workbook) As String
    On Error Resume Next
    VersionLesenOffen = Trim$(CStr(wb.Worksheets("Start").Range("Z1").Value))
End Function

' > 0: a ist neuer, 0: gleich, < 0: b ist neuer. Leer gilt als ältester Stand.
Private Function VersionVergleich(ByVal a As String, ByVal b As String) As Long
    Dim ta() As String, tb() As String, i As Long, x As Long, y As Long
    If a = b Then Exit Function
    If Len(b) = 0 Then VersionVergleich = 1: Exit Function
    If Len(a) = 0 Then VersionVergleich = -1: Exit Function
    ta = Split(a, ".")
    tb = Split(b, ".")
    For i = 0 To 2
        x = 0: y = 0
        If i <= UBound(ta) Then x = CLng(Val(ta(i)))
        If i <= UBound(tb) Then y = CLng(Val(tb(i)))
        If x <> y Then VersionVergleich = Sgn(x - y): Exit Function
    Next i
End Function

'------------------------------------------------------------------------------
' Bereich 2 des Starters in das Blatt "Arbeitsplatz" der Programmmappe
' übernehmen (platzbezogene Werte, sie gehen bei einem Update der Mappe nicht
' verloren, weil der Starter sie bei jedem Start setzt). Nur abweichende Werte
' werden geschrieben, fehlende Einträge angehängt. Rückgabe: Anzahl Änderungen.
'------------------------------------------------------------------------------
Private Function EinstellungenAbgleichen(ByVal wb As Workbook) As Long
    Dim ws As Worksheet, wsE As Worksheet, start As Range, z As Long, k As String, v As String, c As Range, n As Long
    Set ws = ThisWorkbook.Worksheets(BLATT)
    Set wsE = ArbeitsplatzBlatt(wb)
    Set start = ws.Columns(1).Find(What:=BEREICH2, LookIn:=xlValues, LookAt:=xlWhole)
    If start Is Nothing Then Exit Function
    z = start.Row + 1
    Do While Len(Trim$(CStr(ws.Cells(z, 1).Value))) > 0
        k = Trim$(CStr(ws.Cells(z, 1).Value))
        v = Trim$(CStr(ws.Cells(z, 2).Value))
        If InStr(1, k, "Pfad", vbTextCompare) > 0 Or InStr(1, k, "Ordner", vbTextCompare) > 0 Then v = PfadAbsolut(v)
        Set c = wsE.Columns(1).Find(What:=k, LookIn:=xlValues, LookAt:=xlWhole)
        If c Is Nothing Then
            Set c = wsE.Cells(wsE.Rows.Count, 1).End(xlUp).Offset(1, 0)
            c.Value = k
            c.Offset(0, 2).Value = "vom Starter angelegt"
        End If
        If CStr(c.Offset(0, 1).Value) <> v Then
            c.Offset(0, 1).NumberFormat = "@"
            c.Offset(0, 1).Value = v
            n = n + 1
        End If
        z = z + 1
    Loop
    EinstellungenAbgleichen = n
End Function

'------------------------------------------------------------------------------
' Hilfen
'------------------------------------------------------------------------------
Private Function ArbeitsplatzBlatt(ByVal wb As Workbook) As Worksheet
    On Error Resume Next
    Set ArbeitsplatzBlatt = wb.Worksheets("Arbeitsplatz")
    On Error GoTo 0
    If Not ArbeitsplatzBlatt Is Nothing Then Exit Function
    Set ArbeitsplatzBlatt = wb.Worksheets.Add(After:=wb.Worksheets("Einstellungen"))
    With ArbeitsplatzBlatt
        .Name = "Arbeitsplatz"
        .Range("A1:C1").Value = Array("Einstellung", "Wert", "Hinweis")
        .Range("A1:C1").Font.Bold = True
        .Columns(1).ColumnWidth = 22
        .Columns(2).ColumnWidth = 60
        .Columns(3).ColumnWidth = 60
    End With
End Function

Private Function Wert(ByVal schluessel As String) As String
    Dim c As Range
    Set c = ThisWorkbook.Worksheets(BLATT).Columns(1).Find(What:=schluessel, LookIn:=xlValues, LookAt:=xlWhole)
    If c Is Nothing Then Err.Raise vbObjectError + 2, , "Eintrag '" & schluessel & "' fehlt im Blatt '" & BLATT & "'."
    Wert = Trim$(CStr(c.Offset(0, 1).Value))
End Function

'------------------------------------------------------------------------------
' Relativen Pfad auf den Ordner der Starter-Mappe beziehen. Absolut ist ein
' Pfad mit Laufwerk (C:\...) oder UNC (\\SERVER\...); leer bleibt leer.
' . und .. werden aufgelöst.
'------------------------------------------------------------------------------
Private Function PfadAbsolut(ByVal pfad As String) As String
    pfad = Trim$(pfad)
    If Len(pfad) = 0 Or Left$(pfad, 2) = "\\" Or Mid$(pfad, 2, 1) = ":" Then
        PfadAbsolut = pfad
        Exit Function
    End If
    If Left$(pfad, 1) = "\" Then pfad = Mid$(pfad, 2)          ' "\Daten" wie "Daten" behandeln
    PfadAbsolut = CreateObject("Scripting.FileSystemObject").GetAbsolutePathName(ThisWorkbook.Path & "\" & pfad)
End Function

Private Function OhneBackslash(ByVal s As String) As String
    s = Trim$(s)
    Do While Len(s) > 3 And Right$(s, 1) = "\"
        s = Left$(s, Len(s) - 1)
    Loop
    OhneBackslash = s
End Function

Private Function MappeOffen(ByVal mappenName As String) As Boolean
    Dim wb As Workbook
    On Error Resume Next
    Set wb = Workbooks(mappenName)
    MappeOffen = Not wb Is Nothing
End Function

Private Function OrdnerExistiert(ByVal ordner As String) As Boolean
    If Len(ordner) = 0 Then Exit Function
    On Error Resume Next
    OrdnerExistiert = CreateObject("Scripting.FileSystemObject").FolderExists(ordner)
End Function

' Legt auch fehlende übergeordnete Ordner an
Private Sub OrdnerAnlegen(ByVal ordner As String)
    Dim fso As Object, eltern As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(ordner) Then Exit Sub
    eltern = fso.GetParentFolderName(ordner)
    If Len(eltern) > 0 And Not fso.FolderExists(eltern) Then OrdnerAnlegen eltern
    fso.CreateFolder ordner
End Sub

' Datei vorhanden? Ohne Laufzeitfehler bei nicht erreichbarem Laufwerk
' Zellinhalt als Text; Fehlerwerte (#NV usw.) ergeben "" statt Fehler 13
Private Function ZellText(ByVal c As Range) As String
    If IsError(c.Value) Then Exit Function
    ZellText = Trim$(CStr(c.Value))
End Function

Private Function DateiDa(ByVal pfad As String) As Boolean
    If Len(pfad) = 0 Then Exit Function
    On Error Resume Next
    DateiDa = CreateObject("Scripting.FileSystemObject").FileExists(pfad)
End Function

Private Sub DateiLoeschen(ByVal pfad As String)
    On Error Resume Next
    If DateiDa(pfad) Then CreateObject("Scripting.FileSystemObject").DeleteFile pfad, True
End Sub

Private Sub TextSchreiben(ByVal pfad As String, ByVal text As String)
    Dim f As Integer
    On Error Resume Next
    f = FreeFile
    Open pfad For Output As #f
    Print #f, text
    Close #f
End Sub

' Eine Zeile in Starter.log im lokalen Programmordner (Fehler werden ignoriert)
Private Sub Protokoll(ByVal text As String)
    Dim f As Integer
    If Len(mLokal) = 0 Or Not OrdnerExistiert(mLokal) Then Exit Sub
    On Error Resume Next
    f = FreeFile
    Open mLokal & "\" & PROTOKOLL_DATEI For Append As #f
    Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbTab & Environ$("COMPUTERNAME") & vbTab & Environ$("USERNAME") & vbTab & _
              "Starter " & STARTER_VERSION & vbTab & text
    Close #f
End Sub

Private Function FehlerHinweis(ByVal nr As Long) As String
    Select Case nr
        Case 52, 68: FehlerHinweis = vbLf & "(Fehler " & nr & ": Laufwerk bzw. Netzwerkfreigabe nicht erreichbar oder Pfad ungültig)"
        Case 53: FehlerHinweis = vbLf & "(Fehler 53: Datei nicht gefunden)"
        Case 70, 75: FehlerHinweis = vbLf & "(Fehler " & nr & ": Zugriff verweigert, Datei geöffnet oder schreibgeschützt)"
        Case 76: FehlerHinweis = vbLf & "(Fehler 76: ein Ordner im Pfad fehlt oder ist nicht erreichbar)"
    End Select
End Function
