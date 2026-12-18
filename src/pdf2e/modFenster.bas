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
' - Zurücksetzen: Makro <Tool>_FensterZuruecksetzen (Alt+F8).
' - Schließen (ab PDF2E 1.60.2 / XL2E 1.52.2 / TXT2E 1.32.2): Beim Schließen der Mappe
'   blinkten bei Frank beide Fenster ohne Ende und Excel schloss nicht. Deshalb ab
'   FensterBeenden (Workbook_BeforeClose über AblageEntladen/StapelEntladen) einige
'   Sekunden lang kein Anzeigen, kein Rand-Umschalten und keine Größenkorrektur mehr.
'   Die Größe wird außerdem nur korrigiert, wenn das Fenster sichtbar und nicht
'   minimiert ist und Excel sichtbar ist; mehr als 15 Korrekturen in 2 Sekunden
'   gelten als Schleife und werden nicht mehr ausgeführt.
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

#If VBA7 Then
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
#Else
' Excel 2007 und älter (VBA6, immer 32 Bit): kein PtrSafe/LongPtr (ab PDF2E 1.61.7 / XL2E 1.53.6 / TXT2E 1.33.7)
Private Declare Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare Function GetWindowLongPtrA Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLongPtrA Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, _
    ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare Function MonitorFromRect Lib "user32" (ByRef lprc As FENSTER_RECHTECK, ByVal dwFlags As Long) As Long
Private Declare Function GetMonitorInfoA Lib "user32" (ByVal hMonitor As Long, ByRef lpmi As MONITOR_INFO) As Long
Private Declare Function SendMessageA Lib "user32" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByRef lParam As Any) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, ByRef lpRect As FENSTER_RECHTECK) As Long
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare Function IsIconic Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long) As Long
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long
#End If

Private mNichtMerken As Boolean     ' True während FensterZuruecksetzen
Private mBeendenZeit As Single      ' Timer bei FensterBeenden (0 = nicht beim Schließen)
Private mBremseStart As Single      ' Beginn des Zählfensters für Größenkorrekturen
Private mBremseAnzahl As Long

'------------------------------------------------------------------------------
' Ziehbaren Rand einschalten (mehrfacher Aufruf schadet nicht). Die Beschriftung
' des Fensters muss vorher gesetzt sein (Suche über den Fenstertitel).
'------------------------------------------------------------------------------
Public Sub FensterRahmen(ByVal f As Object)
#If VBA7 Then
    Dim h As LongPtr, stil As LongPtr
#Else
    Dim h As Long, stil As Long
#End If
    On Error GoTo Ende
    If FensterBeendet() Then Exit Sub
    h = FindWindowA(FORM_KLASSE, CStr(f.Caption))
    If h = 0 Then Exit Sub
    stil = GetWindowLongPtrA(h, GWL_STYLE)
    If (stil And WS_THICKFRAME) <> 0 Then Exit Sub
    SetWindowLongPtrA h, GWL_STYLE, stil Or WS_THICKFRAME
    SetWindowPos h, 0, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or SWP_NOACTIVATE Or SWP_FRAMECHANGED
Ende:
End Sub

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
    On Error GoTo Ende
    If Not GemerktLesen(schluessel, l, t, w, h) Then Exit Function
    If Not Arbeitsbereich(l, t, w, al, at, ar, au) Then Exit Function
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
    Dim l As Single, t As Single, w As Single, h As Single
    FensterIstGemerkt = GemerktLesen(schluessel, l, t, w, h)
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
    Dim alt() As String, aenderung As Boolean, jetzt As String
    On Error GoTo Ende
    If mNichtMerken Then Exit Sub
    If Not f.Visible Then Exit Sub
    If f.Width < 20 Or f.Height < 20 Then Exit Sub  ' minimiert oder nicht aufgebaut
    jetzt = LageText(f.Left, f.Top, f.Width, f.Height)
    If FensterIstGemerkt(schluessel) Then
        aenderung = True
    ElseIf Len(CStr(f.Tag)) = 0 Then
        aenderung = False                   ' Lage unbekannt: lieber nichts merken
    Else
        alt = Split(CStr(f.Tag), ";")
        If UBound(alt) = 3 Then
            aenderung = Abs(f.Left - Val(alt(0))) > ABWEICHUNG Or Abs(f.Top - Val(alt(1))) > ABWEICHUNG Or _
                        Abs(f.Width - Val(alt(2))) > ABWEICHUNG Or Abs(f.Height - Val(alt(3))) > ABWEICHUNG
        Else
            aenderung = True
        End If
    End If
    If aenderung Then SaveSetting TOOL_NAME, REG_BEREICH, schluessel, jetzt
Ende:
End Sub

'------------------------------------------------------------------------------
' Beim Schließen der Mappe (AblageEntladen, StapelEntladen): einige Sekunden lang
' keine Fenster mehr anzeigen und nichts mehr an ihnen ändern
'------------------------------------------------------------------------------
Public Sub FensterBeenden()
    mBeendenZeit = Timer
    If mBeendenZeit = 0 Then mBeendenZeit = 0.01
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
#If VBA7 Then
    Dim h As LongPtr
#Else
    Dim h As Long
#End If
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
#If VBA7 Then
    Dim h As LongPtr, hk As LongPtr, r As FENSTER_RECHTECK, zeile As Long, kopf As Long
#Else
    Dim h As Long, hk As Long, r As FENSTER_RECHTECK, zeile As Long, kopf As Long
#End If
    Dim dx As Double, dy As Double, px As Long
    On Error GoTo Ende
    If lv.ListItems.Count = 0 Then Exit Function
    h = lv.hWnd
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
Private Function GemerktLesen(ByVal schluessel As String, ByRef l As Single, ByRef t As Single, _
                              ByRef w As Single, ByRef h As Single) As Boolean
    Dim s As String, teile() As String
    On Error GoTo Ende
    s = GetSetting(TOOL_NAME, REG_BEREICH, schluessel, "")
    If Len(s) = 0 Then Exit Function
    teile = Split(s, ";")
    If UBound(teile) <> 3 Then Exit Function
    l = Val(teile(0)): t = Val(teile(1)): w = Val(teile(2)): h = Val(teile(3))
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
' in Punkten. False, wenn sie auf keinem Bildschirm liegt.
Private Function Arbeitsbereich(ByVal l As Single, ByVal t As Single, ByVal w As Single, _
                                ByRef al As Single, ByRef at As Single, ByRef ar As Single, ByRef au As Single) As Boolean
#If VBA7 Then
    Dim r As FENSTER_RECHTECK, mi As MONITOR_INFO, hMon As LongPtr, dx As Double, dy As Double
#Else
    Dim r As FENSTER_RECHTECK, mi As MONITOR_INFO, hMon As Long, dx As Double, dy As Double
#End If
    On Error GoTo Ende
    If Not Dpi(dx, dy) Then Exit Function
    r.Links = CLng(l * dx / 72)
    r.Oben = CLng(t * dy / 72)
    r.Rechts = CLng((l + w) * dx / 72)
    r.Unten = CLng((t + TITEL_HOEHE) * dy / 72)
    hMon = MonitorFromRect(r, MONITOR_DEFAULTTONULL)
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
#If VBA7 Then
    Dim hdc As LongPtr
#Else
    Dim hdc As Long
#End If
    hdc = GetDC(0)
    If hdc = 0 Then Exit Function
    dx = GetDeviceCaps(hdc, LOGPIXELSX)
    dy = GetDeviceCaps(hdc, LOGPIXELSY)
    ReleaseDC 0, hdc
    Dpi = (dx > 0 And dy > 0)
End Function
