Attribute VB_Name = "modFenster"
'==============================================================================
' Schwebende Fenster (Ablagefenster frmAblage, Stapelfenster frmStapel):
' Größe mit der Maus ändern und Position/Größe je Arbeitsplatz merken
' (ab PDF2E 1.60.0 / XL2E 1.52.0 / TXT2E 1.32.0, Frank 16.12.2026).
' Gemeinsames Modul (src/gemeinsam.txt).
'
' - Größe ändern: VBA-UserForms haben keinen ziehbaren Rand. FensterRahmen schaltet
'   ihn per Windows-API ein (Fensterstil WS_THICKFRAME). Kein Eingriff in die
'   Fensterverarbeitung (kein Subclassing): Die Mindestgröße setzt das Fenster in
'   seinem Ereignis Resize selbst durch (FensterMindestgroesse).
' - Merken: Registry des angemeldeten Windows-Benutzers (SaveSetting), Bereich
'   HKEY_CURRENT_USER\Software\VB and VBA Program Settings\<Tool>\Fenster.
'   Damit gilt es je PC und Benutzer, auch bei schreibgeschützter Programmmappe
'   und nach einem Update. Gespeichert wird beim Verbergen und Schließen, und nur,
'   wenn der Anwender das Fenster verschoben oder seine Größe geändert hat (sonst
'   bleibt die automatische Position neben bzw. unter den Schaltflächen).
' - Bildschirm: Liegt die gemerkte Titelleiste auf keinem Bildschirm mehr (z. B.
'   zweiter Monitor fehlt), gilt die Standardposition. Sonst wird das Fenster ganz
'   in den Arbeitsbereich dieses Bildschirms geschoben und höchstens so groß wie er.
' - Modale Fenster (frmNeuerungen): nur FensterRandEin (Rand zum Ziehen), nichts gemerkt.
' - Zurücksetzen: Makro <Tool>_FensterZuruecksetzen (Alt+F8).
' - Schließen (ab PDF2E 1.60.2 / XL2E 1.52.2 / TXT2E 1.32.2): Beim Schließen der Mappe
'   blinkten bei Frank beide Fenster ohne Ende und Excel schloss nicht. Deshalb ab
'   FensterBeenden (Workbook_BeforeClose über AblageEntladen/StapelEntladen) einige
'   Sekunden lang kein Anzeigen, kein Rand-Umschalten und keine Größenkorrektur mehr.
'   Die Größe wird außerdem nur korrigiert, wenn das Fenster sichtbar und nicht
'   minimiert ist und Excel sichtbar ist; mehr als 15 Korrekturen in 2 Sekunden
'   gelten als Schleife und werden nicht mehr ausgeführt.
' - Relativ zum Excel-Fenster (ab PDF2E 1.63.0 / XL2E 1.55.0 / TXT2E 1.35.0, Frank
'   23.12.2026): Gemerkt wird der Abstand zur linken oberen Ecke des Excel-Fensters
'   der Programmmappe ("R;dx;dy;b;h"), nicht mehr die Bildschirmposition. Alte
'   Einträge (4 Werte) gelten bis zum nächsten Speichern weiter als Bildschirmposition.
'   Ab 1.63.1 / 1.55.1 / 1.35.1: "P;x;y;b;h", x/y in Pixeln bei 100 % Skalierung,
'   umgerechnet mit der Skalierung des Bildschirms, auf dem Excel steht.
'   Wird Excel verschoben (auch auf einen anderen Bildschirm), ziehen die Fenster
'   mit: FensterFolgenPruefen läuft per OnTime jede Sekunde, solange eines der
'   Fenster geladen ist, und wird in FensterBeenden abgemeldet. Die Fenster gehören
'   (Windows-Besitzer) zum Excel-Fenster: Excel minimiert -> Fenster unsichtbar,
'   Excel wiederhergestellt -> wieder da, wenn sie vorher sichtbar waren.
'==============================================================================
Option Explicit

Private Const REG_BEREICH As String = "Fenster"
Private Const FORM_KLASSE As String = "ThunderDFrame"   ' Fensterklasse der UserForms (Excel 2000 und neuer)
Private Const GWL_STYLE As Long = -16
Private Const WS_THICKFRAME As Long = &H40000
Private Const SWP_NOSIZE As Long = &H1
Private Const SWP_NOMOVE As Long = &H2
Private Const SWP_NOZORDER As Long = &H4
Private Const SWP_NOACTIVATE As Long = &H10
Private Const LVM_GETITEMRECT As Long = &H100E       ' LVM_FIRST + 14
Private Const LVM_GETHEADER As Long = &H101F         ' LVM_FIRST + 31
Private Const LVIR_BOUNDS As Long = 0
Private Const SM_CYHSCROLL As Long = 3
Private Const SM_CYEDGE As Long = 46
Private Const SWP_FRAMECHANGED As Long = &H20
Private Const BEENDEN_SEKUNDEN As Single = 4         ' so lange nach FensterBeenden nichts anzeigen
Private Const BREMSE_ANZAHL As Long = 15            ' mehr Korrekturen in BREMSE_SEKUNDEN = Schleife
Private Const BREMSE_SEKUNDEN As Single = 2
Private Const MONITOR_DEFAULTTONULL As Long = 0
Private Const LOGPIXELSX As Long = 88
Private Const LOGPIXELSY As Long = 90
Private Const TITEL_HOEHE As Single = 20                ' Punkte: Titelleiste muss sichtbar sein
Private Const ABWEICHUNG As Single = 2                  ' Punkte: kleiner gilt als nicht verschoben
Private Const GWLP_HWNDPARENT As Long = -8              ' Besitzer-Fenster
Private Const MONITOR_DEFAULTTONEAREST As Long = 2
Private Const FOLGEN_SEKUNDEN As Long = 1               ' Takt für das Mitziehen
Private Const FOLGEN_MAKRO As String = "FensterFolgenPruefen"

Private Type FENSTER_RECHTECK
    Links As Long
    Oben As Long
    Rechts As Long
    Unten As Long
End Type

Private Type MONITOR_INFO
    cbSize As Long
    rcMonitor As FENSTER_RECHTECK
    rcWork As FENSTER_RECHTECK
    dwFlags As Long
End Type

Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
#If Win64 Then
Private Declare PtrSafe Function GetWindowLongPtrA Lib "user32" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongPtrA Lib "user32" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#Else
Private Declare PtrSafe Function GetWindowLongPtrA Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongPtrA Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#End If
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hwnd As LongPtr, ByVal hWndInsertAfter As LongPtr, _
    ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare PtrSafe Function MonitorFromRect Lib "user32" (ByRef lprc As FENSTER_RECHTECK, ByVal dwFlags As Long) As LongPtr
Private Declare PtrSafe Function GetMonitorInfoA Lib "user32" (ByVal hMonitor As LongPtr, ByRef lpmi As MONITOR_INFO) As Long
Private Declare PtrSafe Function SendMessageA Lib "user32" (ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByRef lParam As Any) As LongPtr
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, ByRef lpRect As FENSTER_RECHTECK) As Long
Private Declare PtrSafe Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare PtrSafe Function IsIconic Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function GetDpiForWindow Lib "user32" (ByVal hwnd As LongPtr) As Long

Private mNichtMerken As Boolean     ' True während FensterZuruecksetzen
Private mBeendenZeit As Single      ' Timer bei FensterBeenden (0 = nicht beim Schließen)
Private mBremseStart As Single      ' Beginn des Zählfensters für Größenkorrekturen
Private mBremseAnzahl As Long
Private mFolgenZeit As Date         ' geplanter OnTime-Zeitpunkt (0 = keiner geplant)
Private mWunsch(0 To 1) As Boolean      ' je Fenster (0 Ablage, 1 Stapel): Wunschlage bekannt
Private mWunschX(0 To 1) As Double      ' Wunschlage: Abstand zu Excel in Pixeln bei 96 dpi
Private mWunschY(0 To 1) As Double
Private mGesetzt(0 To 1) As Boolean     ' Lage zuletzt gesetzt/gesehen (Pixel)
Private mSetzX(0 To 1) As Long
Private mSetzY(0 To 1) As Long
Private mVomAnwender(0 To 1) As Boolean ' seit dem Anzeigen vom Anwender verschoben

'------------------------------------------------------------------------------
' Ziehbaren Rand einschalten (mehrfacher Aufruf schadet nicht). Die Beschriftung
' des Fensters muss vorher gesetzt sein (Suche über den Fenstertitel).
'------------------------------------------------------------------------------
Public Sub FensterRahmen(ByVal f As Object)
    Dim h As LongPtr, stil As LongPtr
    On Error GoTo Ende
    If FensterBeendet() Then Exit Sub
    h = FindWindowA(FORM_KLASSE, CStr(f.Caption))
    If h = 0 Then Exit Sub
    BesitzerSetzen h
    If FensterNr(CStr(f.Name)) >= 0 Then
        If Not mGesetzt(FensterNr(CStr(f.Name))) Then WunschUebernehmen f
    End If
    FensterFolgenPlanen
    stil = GetWindowLongPtrA(h, GWL_STYLE)
    If (stil And WS_THICKFRAME) <> 0 Then Exit Sub
    SetWindowLongPtrA h, GWL_STYLE, stil Or WS_THICKFRAME
    SetWindowPos h, 0, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or SWP_NOACTIVATE Or SWP_FRAMECHANGED
Ende:
End Sub

'------------------------------------------------------------------------------
' Nur den ziehbaren Rand einschalten, ohne Merken, Mitziehen und Besitzer-Wechsel
' (modale Fenster wie frmNeuerungen, ab PDF2E 1.64.9 / XL2E 1.56.8 / TXT2E 1.36.9).
' Aufruf aus UserForm_Activate, die Beschriftung muss gesetzt sein. True = Rand an.
'------------------------------------------------------------------------------
Public Function FensterRandEin(ByVal f As Object) As Boolean
    Dim h As LongPtr, stil As LongPtr
    On Error GoTo Ende
    h = FindWindowA(FORM_KLASSE, CStr(f.Caption))
    If h = 0 Then Exit Function
    stil = GetWindowLongPtrA(h, GWL_STYLE)
    If (stil And WS_THICKFRAME) = 0 Then
        SetWindowLongPtrA h, GWL_STYLE, stil Or WS_THICKFRAME
        SetWindowPos h, 0, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or SWP_NOACTIVATE Or SWP_FRAMECHANGED
    End If
    FensterRandEin = True
Ende:
End Function

'------------------------------------------------------------------------------
' Aus UserForm_Resize: Fenster nicht kleiner als die Mindestgröße (Innenmaße in
' Punkten). Wurde am linken bzw. oberen Rand gezogen, bleibt der rechte bzw.
' untere Rand stehen. lL/lT/lW/lH: zuletzt bekannte Lage (Variablen des Fensters).
' True, wenn das Fenster korrigiert wurde.
'------------------------------------------------------------------------------
Public Function FensterMindestgroesse(ByVal f As Object, ByVal minInnenB As Single, ByVal minInnenH As Single, _
                                      ByRef lL As Single, ByRef lT As Single, ByRef lW As Single, ByRef lH As Single) As Boolean
    Dim minB As Single, minH As Single
    On Error GoTo Ende
    If Not FensterAnpassbar(f) Then Exit Function  ' Lage nicht übernehmen (Fenster verborgen/minimiert)
    minB = minInnenB + (f.Width - f.InsideWidth)
    minH = minInnenH + (f.Height - f.InsideHeight)
    ' Linker bzw. oberer Rand gezogen: rechter bzw. unterer Rand steht noch an der alten
    ' Stelle, die Kante links/oben hat sich bewegt
    If f.Width < minB - 0.5 Then
        If lW > 0 And Abs((f.Left + f.Width) - (lL + lW)) < 0.5 And Abs(f.Left - lL) > 0.5 Then f.Left = lL + lW - minB
        f.Width = minB
        FensterMindestgroesse = True
    End If
    If f.Height < minH - 0.5 Then
        If lH > 0 And Abs((f.Top + f.Height) - (lT + lH)) < 0.5 And Abs(f.Top - lT) > 0.5 Then f.Top = lT + lH - minH
        f.Height = minH
        FensterMindestgroesse = True
    End If
    If FensterMindestgroesse Then BremseZaehlen
Ende:
    On Error Resume Next
    lL = f.Left: lT = f.Top: lW = f.Width: lH = f.Height
End Function

'------------------------------------------------------------------------------
' Gemerkte Lage setzen. False (nichts geändert), wenn keine gemerkt ist oder sie
' auf keinem Bildschirm mehr liegt; dann gilt die Standardposition.
'------------------------------------------------------------------------------
Public Function FensterGemerktSetzen(ByVal f As Object, ByVal schluessel As String) As Boolean
    Dim l As Single, t As Single, w As Single, h As Single
    Dim al As Single, at As Single, ar As Single, au As Single
    Dim art As String, ex As LongPtr, re As FENSTER_RECHTECK, d As Double, sx As Double, sy As Double
    On Error GoTo Ende
    If Not GemerktLesen(schluessel, l, t, w, h, art) Then Exit Function
    ' Größe immer übernehmen, auch wenn die Lage (noch) nicht bestimmbar ist, z. B.
    ' Excel beim Öffnen noch minimiert/unsichtbar. Sonst stand das Fenster in
    ' Standardgröße da und diese wurde beim Schließen gespeichert (ab 1.64.10 /
    ' 1.56.9 / 1.36.10, Frank 28.12.2026: Lage und Größe nach Update verloren)
    On Error Resume Next
    f.StartUpPosition = 0                   ' manuell
    f.Width = w
    f.Height = h
    On Error GoTo Ende
    If Len(art) > 0 Then
        ' Relativ zu Excel: hier nur ungefähr (Punkte); genau nach dem Anzeigen in
        ' FensterRahmen -> WunschUebernehmen (Pixel, Skalierung des Bildschirms)
        If Not ExcelRechteck(ex, re, d) Then Exit Function   ' Excel minimiert: Standardposition
        If Not Dpi(sx, sy) Then Exit Function
        If art = "R" Then
            l = re.Links * 72 / sx + l: t = re.Oben * 72 / sy + t
        Else
            l = re.Links * 72 / sx + l * 72 / 96: t = re.Oben * 72 / sy + t * 72 / 96
        End If
        If Not Arbeitsbereich(l, t, w, al, at, ar, au, True) Then Exit Function
    ElseIf Not Arbeitsbereich(l, t, w, al, at, ar, au) Then
        Exit Function
    End If
    If w > ar - al Then w = ar - al
    If h > au - at Then h = au - at
    If l + w > ar Then l = ar - w
    If t + h > au Then t = au - h
    If l < al Then l = al
    If t < at Then t = at
    On Error Resume Next
    f.StartUpPosition = 0                   ' manuell
    On Error GoTo Ende
    f.Width = w
    f.Height = h
    f.Left = l
    f.Top = t
    FensterStand f
    FensterGemerktSetzen = True
Ende:
End Function

' Gibt es für dieses Fenster eine gemerkte Lage? (dann keine automatische Ausrichtung)
Public Function FensterIstGemerkt(ByVal schluessel As String) As Boolean
    Dim l As Single, t As Single, w As Single, h As Single, art As String
    FensterIstGemerkt = GemerktLesen(schluessel, l, t, w, h, art)
End Function

' Lage merken, die das Programm selbst gesetzt hat (Vergleich in FensterMerken)
Public Sub FensterStand(ByVal f As Object)
    On Error Resume Next
    f.Tag = LageText(f.Left, f.Top, f.Width, f.Height)
End Sub

'------------------------------------------------------------------------------
' Beim Verbergen/Schließen: Lage in die Registry, wenn der Anwender das Fenster
' verschoben oder seine Größe geändert hat oder schon eine Lage gemerkt ist.
'------------------------------------------------------------------------------
Public Sub FensterMerken(ByVal f As Object, ByVal schluessel As String)
    Dim alt() As String, aenderung As Boolean, i As Long, x As Double, y As Double
    Dim hf As LongPtr, ex As LongPtr, rf As FENSTER_RECHTECK, re As FENSTER_RECHTECK, d As Double
    Dim gl As Single, gt As Single, gw As Single, gh As Single, art As String
    On Error GoTo Ende
    i = FensterNr(CStr(f.Name))
    If mNichtMerken Then GoTo Ende
    If Not f.Visible Then GoTo Ende
    If f.Width < 20 Or f.Height < 20 Then GoTo Ende ' minimiert oder nicht aufgebaut
    If Not ExcelRechteck(ex, re, d) Then GoTo Ende   ' Excel minimiert: Lage nicht aussagekräftig
    hf = FindWindowA(FORM_KLASSE, CStr(f.Caption))
    If hf = 0 Then GoTo Ende
    If GetWindowRect(hf, rf) = 0 Then GoTo Ende
    If i >= 0 Then
        ' Seit dem letzten Prüfen bewegt? Dann zählt die aktuelle Lage
        If mGesetzt(i) And (Abs(rf.Links - mSetzX(i)) > 2 Or Abs(rf.Oben - mSetzY(i)) > 2) Then
            If Not IstProgrammLage(f) Then mVomAnwender(i) = True
            mWunsch(i) = False
        End If
    End If
    If i >= 0 Then
        If mWunsch(i) Then
            x = mWunschX(i): y = mWunschY(i)   ' Wunschlage, nicht die wegen Platzmangel verschobene
        Else
            x = (rf.Links - re.Links) * 96# / d: y = (rf.Oben - re.Oben) * 96# / d
        End If
    Else
        x = (rf.Links - re.Links) * 96# / d: y = (rf.Oben - re.Oben) * 96# / d
    End If
    ' Nur speichern, was der Anwender in dieser Sitzung verändert hat: verschoben
    ' oder Größe geändert. Eine vom Programm gesetzte Lage (Standardposition, weil
    ' die gemerkte gerade nicht bestimmbar war) überschreibt nie die gemerkte
    ' (ab 1.64.10 / 1.56.9 / 1.36.10; vorher: immer speichern, sobald gemerkt).
    If i >= 0 Then aenderung = mVomAnwender(i)
    If aenderung Then
        ' vom Anwender verschoben
    ElseIf Len(CStr(f.Tag)) > 0 Then
        alt = Split(CStr(f.Tag), ";")       ' Größe geändert?
        If UBound(alt) = 3 Then
            aenderung = Abs(f.Width - Val(alt(2))) > ABWEICHUNG Or Abs(f.Height - Val(alt(3))) > ABWEICHUNG
        End If
    End If
    If Not aenderung Then GoTo Ende
    ' Nur die Größe geändert, nicht verschoben: gemerkte Lage behalten
    If i >= 0 Then
        If Not mVomAnwender(i) Then
            If GemerktLesen(schluessel, gl, gt, gw, gh, art) Then
                If art = "P" Then x = gl: y = gt
            End If
        End If
    End If
    SaveSetting TOOL_NAME, REG_BEREICH, schluessel, "P;" & LageText(CSng(x), CSng(y), f.Width, f.Height)
Ende:
    On Error Resume Next
    If i >= 0 Then mGesetzt(i) = False      ' beim nächsten Anzeigen neu übernehmen
End Sub

'------------------------------------------------------------------------------
' Beim Schließen der Mappe (AblageEntladen, StapelEntladen): einige Sekunden lang
' keine Fenster mehr anzeigen und nichts mehr an ihnen ändern
'------------------------------------------------------------------------------
Public Sub FensterBeenden()
    mBeendenZeit = Timer
    If mBeendenZeit = 0 Then mBeendenZeit = 0.01
    FensterFolgenAbmelden
End Sub

'------------------------------------------------------------------------------
' Mitziehen mit dem Excel-Fenster (ab PDF2E 1.63.0 / XL2E 1.55.0 / TXT2E 1.35.0,
' in Pixeln mit der Skalierung des Bildschirms ab 1.63.1 / 1.55.1 / 1.35.1)
'
' Je Fenster gilt eine Wunschlage: Abstand zur linken oberen Ecke des Excel-
' Fensters in Pixeln bei 100 % Skalierung (96 dpi). Daraus wird die Lage in
' Pixeln mit der Skalierung des Bildschirms berechnet, auf dem Excel steht, und
' ganz auf diesen Bildschirm geschoben. Das Schieben wegen Platzmangel ändert die
' Wunschlage nicht: Zurück auf dem alten Bildschirm stimmt die Lage wieder.
' Die Wunschlage ändert sich nur, wenn das Fenster selbst bewegt wurde (Anwender
' oder Programm, z. B. Standardposition neben den Schaltflächen).
'------------------------------------------------------------------------------
' Nächste Prüfung in FOLGEN_SEKUNDEN planen (höchstens eine geplant)
Public Sub FensterFolgenPlanen()
    On Error GoTo Ende
    If FensterBeendet() Then Exit Sub
    If mFolgenZeit <> 0 Then Exit Sub
    mFolgenZeit = Now + TimeSerial(0, 0, FOLGEN_SEKUNDEN)
    Application.OnTime mFolgenZeit, FolgenMakro()
    Exit Sub
Ende:
    mFolgenZeit = 0
End Sub

' Geplante Prüfung abmelden (beim Schließen der Mappe). Sonst öffnet Excel die
' Mappe nach dem Schließen wieder, um das Makro auszuführen.
Public Sub FensterFolgenAbmelden()
    If mFolgenZeit = 0 Then Exit Sub
    On Error Resume Next
    Application.OnTime mFolgenZeit, FolgenMakro(), , False
    mFolgenZeit = 0
End Sub

' Per OnTime: jedes sichtbare Fenster an seine Wunschlage relativ zu Excel setzen.
' Neu planen, solange eines geladen ist.
Public Sub FensterFolgenPruefen()
    Dim f As Object, geladen As Boolean, i As Long
    mFolgenZeit = 0
    On Error GoTo Ende
    If FensterBeendet() Then Exit Sub
    For Each f In VBA.UserForms
        i = FensterNr(CStr(f.Name))
        If i >= 0 Then
            geladen = True
            If f.Visible Then Anordnen f, i
        End If
    Next f
Ende:
    On Error Resume Next
    If geladen Then FensterFolgenPlanen
End Sub

' Ein Fenster prüfen: selbst bewegt -> neue Wunschlage; sonst an die Wunschlage
' relativ zu Excel setzen (nur wenn nötig, kein Flackern)
Private Sub Anordnen(ByVal f As Object, ByVal i As Long)
    Dim hf As LongPtr, ex As LongPtr, rf As FENSTER_RECHTECK, re As FENSTER_RECHTECK
    Dim d As Double, x As Long, y As Long, w As Long, h As Long, vomProgramm As Boolean
    On Error GoTo Ende
    hf = FindWindowA(FORM_KLASSE, CStr(f.Caption))
    If hf = 0 Then Exit Sub
    If IsIconic(hf) <> 0 Then Exit Sub
    If Not ExcelRechteck(ex, re, d) Then Exit Sub   ' Excel minimiert/unsichtbar
    If GetWindowRect(hf, rf) = 0 Then Exit Sub
    If Not mGesetzt(i) Or Abs(rf.Links - mSetzX(i)) > 2 Or Abs(rf.Oben - mSetzY(i)) > 2 Then
        ' Neu angezeigt oder bewegt: aktuelle Lage ist die Wunschlage
        If mGesetzt(i) And Not IstProgrammLage(f) Then mVomAnwender(i) = True
        mWunschX(i) = (rf.Links - re.Links) * 96# / d
        mWunschY(i) = (rf.Oben - re.Oben) * 96# / d
        mWunsch(i) = True
        mSetzX(i) = rf.Links: mSetzY(i) = rf.Oben: mGesetzt(i) = True
        Exit Sub
    End If
    If Not mWunsch(i) Then Exit Sub
    w = rf.Rechts - rf.Links: h = rf.Unten - rf.Oben
    x = re.Links + CLng(mWunschX(i) * d / 96#)
    y = re.Oben + CLng(mWunschY(i) * d / 96#)
    AufBildschirm x, y, w, h
    If Abs(x - rf.Links) > 1 Or Abs(y - rf.Oben) > 1 Then
        vomProgramm = IstProgrammLage(f)
        SetWindowPos hf, 0, x, y, 0, 0, SWP_NOSIZE Or SWP_NOZORDER Or SWP_NOACTIVATE
        If GetWindowRect(hf, rf) <> 0 Then x = rf.Links: y = rf.Oben
        If vomProgramm Then TagLageSetzen f   ' eigenes Verschieben ist keine Anwender-Änderung
    End If
    mSetzX(i) = x: mSetzY(i) = y
Ende:
End Sub

' Lage (Pixel) ganz in den Arbeitsbereich des nächstgelegenen Bildschirms schieben
Private Sub AufBildschirm(ByRef x As Long, ByRef y As Long, ByVal w As Long, ByVal h As Long)
    Dim r As FENSTER_RECHTECK, mi As MONITOR_INFO, hMon As LongPtr
    On Error GoTo Ende
    r.Links = x: r.Oben = y: r.Rechts = x + w: r.Unten = y + h
    hMon = MonitorFromRect(r, MONITOR_DEFAULTTONEAREST)
    If hMon = 0 Then Exit Sub
    mi.cbSize = LenB(mi)
    If GetMonitorInfoA(hMon, mi) = 0 Then Exit Sub
    If x + w > mi.rcWork.Rechts Then x = mi.rcWork.Rechts - w
    If y + h > mi.rcWork.Unten Then y = mi.rcWork.Unten - h
    If x < mi.rcWork.Links Then x = mi.rcWork.Links
    If y < mi.rcWork.Oben Then y = mi.rcWork.Oben
Ende:
End Sub

' Lage so, wie das Programm sie gesetzt hat (FensterStand)? Dann kein Anwender-Merken.
Private Function IstProgrammLage(ByVal f As Object) As Boolean
    Dim alt() As String
    On Error GoTo Ende
    alt = Split(CStr(f.Tag), ";")
    If UBound(alt) <> 3 Then Exit Function
    IstProgrammLage = Abs(f.Left - Val(alt(0))) <= ABWEICHUNG And Abs(f.Top - Val(alt(1))) <= ABWEICHUNG
Ende:
End Function

' Lage im Tag nachführen, Größe im Tag behalten (Vergleich in FensterMerken)
Private Sub TagLageSetzen(ByVal f As Object)
    Dim alt() As String
    On Error GoTo Ende
    alt = Split(CStr(f.Tag), ";")
    If UBound(alt) <> 3 Then Exit Sub
    f.Tag = LageText(f.Left, f.Top, Val(alt(2)), Val(alt(3)))
Ende:
End Sub

' Nach dem Anzeigen: gemerkte Wunschlage übernehmen und sofort anwenden, sonst
' gilt die vom Programm gesetzte Lage als Wunschlage (beim nächsten Prüfen)
Private Sub WunschUebernehmen(ByVal f As Object)
    Dim i As Long, l As Single, t As Single, w As Single, h As Single, art As String
    Dim hf As LongPtr, rf As FENSTER_RECHTECK
    On Error GoTo Ende
    i = FensterNr(CStr(f.Name))
    If i < 0 Then Exit Sub
    mGesetzt(i) = False: mWunsch(i) = False: mVomAnwender(i) = False
    If Not GemerktLesen(Schluessel(i), l, t, w, h, art) Then Exit Sub
    If art = "P" Then
        mWunschX(i) = l: mWunschY(i) = t
    ElseIf art = "R" Then                   ' 1.63.0: Punkte relativ zu Excel
        mWunschX(i) = l * 96 / 72: mWunschY(i) = t * 96 / 72
    Else
        Exit Sub                            ' alte Bildschirmposition: so übernehmen
    End If
    mWunsch(i) = True
    hf = FindWindowA(FORM_KLASSE, CStr(f.Caption))
    If hf = 0 Then Exit Sub
    If GetWindowRect(hf, rf) = 0 Then Exit Sub
    mSetzX(i) = rf.Links: mSetzY(i) = rf.Oben   ' gilt als gesetzt, nicht als bewegt
    mGesetzt(i) = True
    Anordnen f, i                           ' sofort an die Wunschlage
Ende:
End Sub

Private Function FensterNr(ByVal formName As String) As Long
    Select Case formName
        Case "frmAblage": FensterNr = 0
        Case "frmStapel": FensterNr = 1
        Case Else: FensterNr = -1
    End Select
End Function

Private Function Schluessel(ByVal i As Long) As String
    Schluessel = IIf(i = 0, "Ablage", "Stapel")
End Function

Private Function FolgenMakro() As String
    FolgenMakro = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & FOLGEN_MAKRO
End Function

' Fensterhandle des Excel-Fensters der Programmmappe (Excel 2013+: je Mappe ein
' Fenster), sonst das Excel-Hauptfenster
Private Function ExcelFenster() As LongPtr
    Dim w As Object
    On Error Resume Next
    Set w = ThisWorkbook.Windows(1)
    If Not w Is Nothing Then ExcelFenster = CLngPtr(w.Hwnd)
    If ExcelFenster = 0 Then ExcelFenster = CLngPtr(Application.Hwnd)
End Function

' Excel-Fenster in Pixeln und seine Skalierung (dpi). False, wenn minimiert/unsichtbar.
Private Function ExcelRechteck(ByRef h As LongPtr, ByRef r As FENSTER_RECHTECK, ByRef d As Double) As Boolean
    Dim dx As Double, dy As Double
    On Error GoTo Ende
    If Not Application.Visible Then Exit Function
    h = ExcelFenster()
    If h = 0 Then Exit Function
    If IsIconic(h) <> 0 Then Exit Function
    If GetWindowRect(h, r) = 0 Then Exit Function
    d = FensterDpi(h)
    If d <= 0 Then
        If Not Dpi(dx, dy) Then Exit Function
        d = dx
    End If
    ExcelRechteck = True
Ende:
End Function

' Skalierung, mit der Excel gerade zeichnet (dpi), sonst 0. Gemessen an Excel selbst:
' Bildschirmpixel für 1000 Punkte Tabelle, geteilt durch den Zoom. GetDpiForWindow
' lieferte bei Frank (zwei Bildschirme, unterschiedliche Skalierung) nicht die
' Skalierung des Bildschirms (ab 1.63.2 / 1.55.2 / 1.35.2); nur noch als Ersatz.
Private Function FensterDpi(ByVal h As LongPtr) As Double
    Dim w As Object, px As Double, z As Double
    On Error Resume Next
    Set w = ThisWorkbook.Windows(1)
    If Not w Is Nothing Then
        z = CDbl(w.Zoom)
        If z >= 10 Then
            px = w.PointsToScreenPixelsX(1000) - w.PointsToScreenPixelsX(0)
            If px > 0 Then FensterDpi = px / 1000# * 72# / (z / 100#)
        End If
    End If
    If FensterDpi < 60 Or FensterDpi > 600 Then
        Err.Clear
        FensterDpi = GetDpiForWindow(h)
        If Err.Number <> 0 Then FensterDpi = 0
    End If
End Function

' Fenster gehört dem Excel-Fenster: wird mit ihm minimiert und wiederhergestellt
' und liegt immer über ihm
Private Sub BesitzerSetzen(ByVal h As LongPtr)
    Dim ex As LongPtr
    On Error GoTo Ende
    ex = ExcelFenster()
    If ex = 0 Or ex = h Then Exit Sub
    If GetWindowLongPtrA(h, GWLP_HWNDPARENT) = ex Then Exit Sub
    SetWindowLongPtrA h, GWLP_HWNDPARENT, ex
Ende:
End Sub

' True kurz nach FensterBeenden: AblageZeigen/FensterZeigen zeigen dann nichts
Public Function FensterBeendet() As Boolean
    Dim d As Single
    If mBeendenZeit = 0 Then Exit Function
    d = Timer - mBeendenZeit
    If d < 0 Then d = d + 86400!            ' Mitternacht
    If d < BEENDEN_SEKUNDEN Then
        FensterBeendet = True
    Else
        mBeendenZeit = 0                    ' Schließen abgebrochen: Fenster wieder normal
    End If
End Function

' Darf die Größe jetzt korrigiert werden? Nicht beim Schließen, nicht bei verborgenem,
' minimiertem oder noch nicht aufgebautem Fenster, nicht bei verborgenem/minimiertem
' Excel, nicht in einer Schleife (Bremse)
Public Function FensterAnpassbar(ByVal f As Object) As Boolean
    Dim h As LongPtr
    On Error GoTo Ende
    If FensterBeendet() Then Exit Function
    If Not f.Visible Then Exit Function
    If f.InsideWidth < 20 Or f.InsideHeight < 20 Then Exit Function
    If Not Application.Visible Then Exit Function
    If Application.WindowState = xlMinimized Then Exit Function
    h = FindWindowA(FORM_KLASSE, CStr(f.Caption))
    If h <> 0 Then If IsIconic(h) <> 0 Then Exit Function
    If BremseAktiv() Then Exit Function
    FensterAnpassbar = True
Ende:
End Function

Private Sub BremseZaehlen()
    Dim d As Single
    d = Timer - mBremseStart
    If d < 0 Or d > BREMSE_SEKUNDEN Then
        mBremseStart = Timer
        mBremseAnzahl = 0
    End If
    mBremseAnzahl = mBremseAnzahl + 1
End Sub

Private Function BremseAktiv() As Boolean
    Dim d As Single
    d = Timer - mBremseStart
    If d < 0 Or d > BREMSE_SEKUNDEN Then mBremseAnzahl = 0: Exit Function
    BremseAktiv = (mBremseAnzahl >= BREMSE_ANZAHL)
End Function

'------------------------------------------------------------------------------
' Makro <Tool>_FensterZuruecksetzen: gemerkte Lagen löschen, Fenster wieder an
' der Standardposition in Standardgröße
'------------------------------------------------------------------------------
Public Sub FensterZuruecksetzen()
    On Error Resume Next
    mNichtMerken = True
    AblageEntladen
    StapelSchliessen
    DeleteSetting TOOL_NAME, REG_BEREICH
    Err.Clear
    mNichtMerken = False
    mBeendenZeit = 0                        ' AblageEntladen/StapelEntladen haben FensterBeenden gesetzt
    AblageAuffrischen
    StapelAuffrischen
    MsgBox "Position und Größe von Ablage- und Stapelfenster sind zurückgesetzt." & vbLf & _
           "Die Fenster stehen wieder an der Standardposition.", vbInformation, TOOL_NAME
End Sub

'------------------------------------------------------------------------------
' Höhe in Punkten, die eine ListView (Berichtsansicht) für zeilen ganze Zeilen
' braucht: Kopfzeile + Zeilen + waagrechter Scrollbalken + Rand, gemessen in
' Pixeln (Zeilenhöhe der ersten Zeile, Höhe der Kopfzeile), damit es bei jeder
' Bildschirmskalierung stimmt (ab PDF2E 1.60.3 / XL2E 1.52.3 / TXT2E 1.32.3).
' False, wenn nicht messbar (keine Zeile, kein Fenster).
'------------------------------------------------------------------------------
Public Function ListViewHoehe(ByVal lv As Object, ByVal zeilen As Long, ByRef punkte As Single) As Boolean
    Dim h As LongPtr, hk As LongPtr, r As FENSTER_RECHTECK, zeile As Long, kopf As Long
    Dim dx As Double, dy As Double, px As Long
    On Error GoTo Ende
    If lv.ListItems.Count = 0 Then Exit Function
    h = CLngPtr(lv.hWnd)
    If h = 0 Then Exit Function
    r.Links = LVIR_BOUNDS
    If SendMessageA(h, LVM_GETITEMRECT, 0, r) = 0 Then Exit Function
    zeile = r.Unten - r.Oben
    If zeile <= 0 Then Exit Function
    hk = SendMessageA(h, LVM_GETHEADER, 0, ByVal 0&)
    If hk <> 0 Then
        If GetWindowRect(hk, r) <> 0 Then kopf = r.Unten - r.Oben
    End If
    If kopf <= 0 Then kopf = zeile + 4
    px = kopf + zeilen * zeile + GetSystemMetrics(SM_CYHSCROLL) + 2 * GetSystemMetrics(SM_CYEDGE) + 4
    If Not Dpi(dx, dy) Then Exit Function
    punkte = px * 72 / dy
    ListViewHoehe = (punkte > 20 And punkte < 600)
Ende:
End Function

'------------------------------------------------------------------------------
' Hilfen
'------------------------------------------------------------------------------
' art: "" = Bildschirmposition in Punkten (bis 1.62.0), "R" = Abstand zu Excel in
' Punkten (1.63.0), "P" = Abstand zu Excel in Pixeln bei 96 dpi (ab 1.63.1)
Private Function GemerktLesen(ByVal schluessel As String, ByRef l As Single, ByRef t As Single, _
                              ByRef w As Single, ByRef h As Single, ByRef art As String) As Boolean
    Dim s As String, teile() As String, i As Long
    On Error GoTo Ende
    s = GetSetting(TOOL_NAME, REG_BEREICH, schluessel, "")
    If Len(s) = 0 Then Exit Function
    teile = Split(s, ";")
    If UBound(teile) = 4 And (teile(0) = "R" Or teile(0) = "P") Then
        art = teile(0): i = 1
    ElseIf UBound(teile) = 3 Then
        art = "": i = 0
    Else
        Exit Function
    End If
    l = Val(teile(i)): t = Val(teile(i + 1)): w = Val(teile(i + 2)): h = Val(teile(i + 3))
    GemerktLesen = (w >= 20 And h >= 20)
Ende:
End Function

' Punkte mit Dezimalpunkt, unabhängig von den Ländereinstellungen (Val liest sie)
Private Function LageText(ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As String
    LageText = Zahl(l) & ";" & Zahl(t) & ";" & Zahl(w) & ";" & Zahl(h)
End Function

Private Function Zahl(ByVal x As Single) As String
    Zahl = Trim$(Str$(Round(x, 1)))
End Function

' Arbeitsbereich (ohne Taskleiste) des Bildschirms, auf dem die Titelleiste liegt,
' in Punkten. False, wenn sie auf keinem Bildschirm liegt (naechster: dann der
' nächstgelegene Bildschirm).
Private Function Arbeitsbereich(ByVal l As Single, ByVal t As Single, ByVal w As Single, _
                                ByRef al As Single, ByRef at As Single, ByRef ar As Single, ByRef au As Single, _
                                Optional ByVal naechster As Boolean = False) As Boolean
    Dim r As FENSTER_RECHTECK, mi As MONITOR_INFO, hMon As LongPtr, dx As Double, dy As Double
    On Error GoTo Ende
    If Not Dpi(dx, dy) Then Exit Function
    r.Links = CLng(l * dx / 72)
    r.Oben = CLng(t * dy / 72)
    r.Rechts = CLng((l + w) * dx / 72)
    r.Unten = CLng((t + TITEL_HOEHE) * dy / 72)
    hMon = MonitorFromRect(r, IIf(naechster, MONITOR_DEFAULTTONEAREST, MONITOR_DEFAULTTONULL))
    If hMon = 0 Then Exit Function
    mi.cbSize = LenB(mi)
    If GetMonitorInfoA(hMon, mi) = 0 Then Exit Function
    al = mi.rcWork.Links * 72 / dx
    at = mi.rcWork.Oben * 72 / dy
    ar = mi.rcWork.Rechts * 72 / dx
    au = mi.rcWork.Unten * 72 / dy
    Arbeitsbereich = (ar - al > 50 And au - at > 50)
Ende:
End Function

' Bildschirm-DPI (wie modAblage: UserForm-Punkte <-> Bildschirmpixel)
Private Function Dpi(ByRef dx As Double, ByRef dy As Double) As Boolean
    Dim hdc As LongPtr
    hdc = GetDC(0)
    If hdc = 0 Then Exit Function
    dx = GetDeviceCaps(hdc, LOGPIXELSX)
    dy = GetDeviceCaps(hdc, LOGPIXELSY)
    ReleaseDC 0, hdc
    Dpi = (dx > 0 And dy > 0)
End Function
