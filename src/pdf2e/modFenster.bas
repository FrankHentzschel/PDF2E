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
'   Ab PDF2E 1.64.12 / XL2E 1.56.11 / TXT2E 1.36.12: je Bildschirm (Wert "Ablage@3840x2160"
'   usw.) "X;dx;dy;b;h", dx/dy in echten Pixeln, ohne Umrechnung. Alte Werte ohne
'   Bildschirm ("Ablage", "Stapel") liefern nur noch die Größe. Gespeichert wird
'   schon beim Verschieben (Takt), jede Entscheidung steht in %TEMP%\<Tool>\Fenster.log.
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
Private Const LVM_GETSELECTIONMARK As Long = &H1042  ' LVM_FIRST + 66
Private Const LVM_SETSELECTIONMARK As Long = &H1043  ' LVM_FIRST + 67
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
' Gleiche Funktion mit Zahl als lParam (32 und 64 Bit), für LVM_SETSELECTIONMARK
Private Declare PtrSafe Function SendMessageWert Lib "user32" Alias "SendMessageA" (ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, ByRef lpRect As FENSTER_RECHTECK) As Long
Private Declare PtrSafe Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare PtrSafe Function IsIconic Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long

Private mNichtMerken As Boolean     ' True während FensterZuruecksetzen
Private mBeendenZeit As Single      ' Timer bei FensterBeenden (0 = nicht beim Schließen)
Private mBremseStart As Single      ' Beginn des Zählfensters für Größenkorrekturen
Private mBremseAnzahl As Long
Private mFolgenZeit As Date         ' geplanter OnTime-Zeitpunkt (0 = keiner geplant)
Private mWunsch(0 To 1) As Boolean      ' je Fenster (0 Ablage, 1 Stapel): Wunschlage bekannt
Private mWunschX(0 To 1) As Long        ' Wunschlage: Abstand zu Excel in Pixeln (je Bildschirm)
Private mWunschY(0 To 1) As Long
Private mMon(0 To 1) As String          ' Bildschirm, zu dem die Wunschlage gehört
Private mGroesseB(0 To 1) As Single     ' zuletzt bekannte Größe (Punkte), Änderung = Anwender
Private mGroesseH(0 To 1) As Single
Private mGesetzt(0 To 1) As Boolean     ' Lage zuletzt gesetzt/gesehen (Pixel)
Private mSetzX(0 To 1) As Long
Private mSetzY(0 To 1) As Long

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
' Gemerkte Lage setzen (vor dem Anzeigen). Gemerkt ist je Bildschirm, auf dem
' Excel steht: Abstand zur linken oberen Ecke des Excel-Fensters in echten
' Pixeln, ohne Umrechnung (ab PDF2E 1.64.12 / XL2E 1.56.11 / TXT2E 1.36.12).
' Hier nur ungefähr (Punkte), genau nach dem Anzeigen in WunschUebernehmen.
' False = keine (gültige) Lage für diesen Bildschirm: Standardposition. Die
' gemerkte Größe gilt trotzdem.
'------------------------------------------------------------------------------
Public Function FensterGemerktSetzen(ByVal f As Object, ByVal schluessel As String) As Boolean
    Dim dx As Long, dy As Long, w As Single, h As Single, mon As String
    Dim ex As LongPtr, re As FENSTER_RECHTECK, d As Double, sx As Double, sy As Double
    On Error GoTo Ende
    If Not ExcelRechteck(ex, re, d) Then
        GroesseAusAlt f, schluessel
        FensterLog schluessel & ": Excel-Fenster nicht bereit (minimiert/unsichtbar), Standardlage"
        Exit Function
    End If
    mon = MonitorKennung(re)
    If Not LageLesen(schluessel, mon, dx, dy, w, h) Then
        GroesseAusAlt f, schluessel
        FensterLog schluessel & ": keine Lage für Bildschirm " & mon & ", Standardlage"
        Exit Function
    End If
    GroesseSetzen f, w, h
    If Not LageGueltig(re, dx, dy) Then
        FensterLog schluessel & ": gemerkte Lage " & dx & ";" & dy & " liegt nicht auf dem Bildschirm " & mon & ", Standardlage"
        Exit Function
    End If
    If Not Dpi(sx, sy) Then Exit Function
    On Error Resume Next
    f.StartUpPosition = 0                   ' manuell
    On Error GoTo Ende
    f.Left = (re.Links + dx) * 72 / sx
    f.Top = (re.Oben + dy) * 72 / sy
    FensterStand f
    FensterLog schluessel & ": Lage " & dx & ";" & dy & " (Bildschirm " & mon & ") wiederhergestellt"
    FensterGemerktSetzen = True
Ende:
End Function

' Gibt es für dieses Fenster eine Lage auf dem Bildschirm von Excel? (dann keine
' automatische Ausrichtung)
Public Function FensterIstGemerkt(ByVal schluessel As String) As Boolean
    Dim dx As Long, dy As Long, w As Single, h As Single
    Dim ex As LongPtr, re As FENSTER_RECHTECK, d As Double
    On Error GoTo Ende
    If Not ExcelRechteck(ex, re, d) Then Exit Function
    If Not LageLesen(schluessel, MonitorKennung(re), dx, dy, w, h) Then Exit Function
    FensterIstGemerkt = LageGueltig(re, dx, dy)
Ende:
End Function

' Lage merken, die das Programm selbst gesetzt hat (Vergleich in FensterMerken)
Public Sub FensterStand(ByVal f As Object)
    On Error Resume Next
    f.Tag = LageText(f.Left, f.Top, f.Width, f.Height)
End Sub

'------------------------------------------------------------------------------
' Beim Verbergen/Schließen. Gespeichert wird schon beim Verschieben bzw. Ändern
' der Größe (FensterFolgenPruefen, jede Sekunde); hier nur noch, was seitdem
' geändert wurde. Jede Entscheidung steht in Fenster.log (FensterLog).
'------------------------------------------------------------------------------
Public Sub FensterMerken(ByVal f As Object, ByVal schluessel As String)
    Dim i As Long, grund As String
    On Error GoTo Ende
    i = FensterNr(CStr(f.Name))
    If mNichtMerken Then grund = "Zurücksetzen läuft": GoTo Ende
    If Not f.Visible Then grund = "Fenster nicht sichtbar": GoTo Ende
    If i < 0 Then grund = "unbekanntes Fenster": GoTo Ende
    grund = AenderungSpeichern(f, i, "beim Verbergen/Schließen")
Ende:
    On Error Resume Next
    If Len(grund) > 0 Then FensterLog schluessel & ": nicht gespeichert (" & grund & ")"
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
' Mitziehen mit dem Excel-Fenster (ab PDF2E 1.63.0 / XL2E 1.55.0 / TXT2E 1.35.0)
'
' Je Fenster gilt eine Wunschlage: Abstand zur linken oberen Ecke des Excel-
' Fensters in echten Pixeln, gemerkt je Bildschirm (Auflösung als Kennung, ab
' PDF2E 1.64.12 / XL2E 1.56.11 / TXT2E 1.36.12). Vorher wurde mit einer an Excel
' gemessenen Skalierung umgerechnet; ein Fehlmessen speicherte falsche Lagen
' (Frank 28.12.2026: Ablagefenster immer am rechten Rand).
' Das Schieben wegen Platzmangel ändert die Wunschlage nicht. Verschiebt der
' Anwender das Fenster oder ändert die Größe, wird beim nächsten Takt gespeichert.
' Wechselt Excel auf einen Bildschirm ohne gemerkte Lage, bleibt der Abstand in
' Pixeln, bis der Anwender dort selbst verschiebt.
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

' Per OnTime: Änderungen des Anwenders speichern, dann jedes sichtbare Fenster an
' seine Wunschlage relativ zu Excel setzen. Neu planen, solange eines geladen ist.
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

' Ein Fenster prüfen: vom Anwender verschoben/Größe geändert -> speichern; sonst
' an die Wunschlage relativ zu Excel setzen (nur wenn nötig, kein Flackern)
Private Sub Anordnen(ByVal f As Object, ByVal i As Long)
    Dim hf As LongPtr, ex As LongPtr, rf As FENSTER_RECHTECK, re As FENSTER_RECHTECK
    Dim d As Double, x As Long, y As Long, w As Long, h As Long, vomProgramm As Boolean
    Dim mon As String, dx As Long, dy As Long, gw As Single, gh As Single
    On Error GoTo Ende
    hf = FindWindowA(FORM_KLASSE, CStr(f.Caption))
    If hf = 0 Then Exit Sub
    If IsIconic(hf) <> 0 Then Exit Sub
    If Not ExcelRechteck(ex, re, d) Then Exit Sub   ' Excel minimiert/unsichtbar
    If GetWindowRect(hf, rf) = 0 Then Exit Sub
    mon = MonitorKennung(re)
    If mGesetzt(i) And mon <> mMon(i) Then
        ' Excel auf einen anderen Bildschirm geschoben: dessen gemerkte Lage, sonst
        ' derselbe Abstand in Pixeln
        If LageLesen(Schluessel(i), mon, dx, dy, gw, gh) Then
            If LageGueltig(re, dx, dy) Then
                mWunschX(i) = dx: mWunschY(i) = dy: mWunsch(i) = True
                FensterLog Schluessel(i) & ": Bildschirm " & mon & ", gemerkte Lage " & dx & ";" & dy
            End If
        End If
        mMon(i) = mon
    End If
    If Not mGesetzt(i) Or Abs(rf.Links - mSetzX(i)) > 2 Or Abs(rf.Oben - mSetzY(i)) > 2 Then
        If mGesetzt(i) And Not IstProgrammLage(f) Then
            AenderungSpeichern f, i, "verschoben"
        Else
            ' Neu angezeigt oder vom Programm gesetzt: aktuelle Lage ist die Wunschlage
            mWunschX(i) = rf.Links - re.Links: mWunschY(i) = rf.Oben - re.Oben
            mWunsch(i) = True: mMon(i) = mon
            mSetzX(i) = rf.Links: mSetzY(i) = rf.Oben: mGesetzt(i) = True
            mGroesseB(i) = f.Width: mGroesseH(i) = f.Height
        End If
        Exit Sub
    End If
    If Abs(f.Width - mGroesseB(i)) > ABWEICHUNG Or Abs(f.Height - mGroesseH(i)) > ABWEICHUNG Then
        AenderungSpeichern f, i, "Größe geändert"
        Exit Sub
    End If
    If Not mWunsch(i) Then Exit Sub
    w = rf.Rechts - rf.Links: h = rf.Unten - rf.Oben
    x = re.Links + mWunschX(i)
    y = re.Oben + mWunschY(i)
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

' Hat der Anwender das Fenster seit dem letzten Takt verschoben oder seine Größe
' geändert? Dann speichern (Registry, je Bildschirm). Rückgabe: Grund, warum nicht
' gespeichert wurde ("" = gespeichert).
Private Function AenderungSpeichern(ByVal f As Object, ByVal i As Long, ByVal anlass As String) As String
    Dim hf As LongPtr, ex As LongPtr, rf As FENSTER_RECHTECK, re As FENSTER_RECHTECK, d As Double
    Dim verschoben As Boolean, groesse As Boolean, dx As Long, dy As Long, mon As String
    On Error GoTo Fehler
    If Not ExcelRechteck(ex, re, d) Then AenderungSpeichern = "Excel minimiert/unsichtbar": Exit Function
    hf = FindWindowA(FORM_KLASSE, CStr(f.Caption))
    If hf = 0 Then AenderungSpeichern = "Fenster nicht gefunden": Exit Function
    If IsIconic(hf) <> 0 Then AenderungSpeichern = "Fenster minimiert": Exit Function
    If GetWindowRect(hf, rf) = 0 Then AenderungSpeichern = "Lage nicht lesbar": Exit Function
    If Not mGesetzt(i) Then AenderungSpeichern = "Lage seit dem Anzeigen noch nicht erfasst": Exit Function
    verschoben = (Abs(rf.Links - mSetzX(i)) > 2 Or Abs(rf.Oben - mSetzY(i)) > 2)
    If verschoben And IstProgrammLage(f) Then verschoben = False   ' vom Programm verschoben
    groesse = (Abs(f.Width - mGroesseB(i)) > ABWEICHUNG Or Abs(f.Height - mGroesseH(i)) > ABWEICHUNG)
    mon = MonitorKennung(re)
    If verschoben Then
        dx = rf.Links - re.Links: dy = rf.Oben - re.Oben
        mWunschX(i) = dx: mWunschY(i) = dy: mWunsch(i) = True
    ElseIf groesse Then
        If mWunsch(i) Then
            dx = mWunschX(i): dy = mWunschY(i)   ' Wunschlage, nicht die wegen Platzmangel verschobene
        Else
            dx = rf.Links - re.Links: dy = rf.Oben - re.Oben
        End If
    Else
        AenderungSpeichern = "keine Änderung durch den Anwender"
        Exit Function
    End If
    SaveSetting TOOL_NAME, REG_BEREICH, Schluessel(i) & "@" & mon, _
                "X;" & CStr(dx) & ";" & CStr(dy) & ";" & Zahl(f.Width) & ";" & Zahl(f.Height)
    FensterLog Schluessel(i) & ": gespeichert " & dx & ";" & dy & ";" & Zahl(f.Width) & ";" & Zahl(f.Height) & _
               " (Bildschirm " & mon & ", " & anlass & IIf(verschoben, ", verschoben", ", Größe") & ")"
    mMon(i) = mon
    mSetzX(i) = rf.Links: mSetzY(i) = rf.Oben: mGesetzt(i) = True
    mGroesseB(i) = f.Width: mGroesseH(i) = f.Height
    FensterStand f                          ' gespeicherte Lage gilt ab jetzt als Ausgangslage
    Exit Function
Fehler:
    AenderungSpeichern = "Fehler " & Err.Number & ": " & Err.Description
End Function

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

' Lage im Tag nachführen, Größe im Tag behalten
Private Sub TagLageSetzen(ByVal f As Object)
    Dim alt() As String
    On Error GoTo Ende
    alt = Split(CStr(f.Tag), ";")
    If UBound(alt) <> 3 Then Exit Sub
    f.Tag = LageText(f.Left, f.Top, Val(alt(2)), Val(alt(3)))
Ende:
End Sub

' Nach dem Anzeigen: gemerkte Lage dieses Bildschirms übernehmen und sofort
' anwenden, sonst gilt die vom Programm gesetzte Lage als Wunschlage (nächster Takt)
Private Sub WunschUebernehmen(ByVal f As Object)
    Dim i As Long, dx As Long, dy As Long, w As Single, h As Single, mon As String
    Dim hf As LongPtr, ex As LongPtr, rf As FENSTER_RECHTECK, re As FENSTER_RECHTECK, d As Double
    On Error GoTo Ende
    i = FensterNr(CStr(f.Name))
    If i < 0 Then Exit Sub
    mGesetzt(i) = False: mWunsch(i) = False
    If Not ExcelRechteck(ex, re, d) Then Exit Sub
    mon = MonitorKennung(re)
    If Not LageLesen(Schluessel(i), mon, dx, dy, w, h) Then Exit Sub
    If Not LageGueltig(re, dx, dy) Then Exit Sub
    hf = FindWindowA(FORM_KLASSE, CStr(f.Caption))
    If hf = 0 Then Exit Sub
    If GetWindowRect(hf, rf) = 0 Then Exit Sub
    mWunschX(i) = dx: mWunschY(i) = dy: mWunsch(i) = True: mMon(i) = mon
    mSetzX(i) = rf.Links: mSetzY(i) = rf.Oben   ' gilt als gesetzt, nicht als bewegt
    mGroesseB(i) = f.Width: mGroesseH(i) = f.Height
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

' Excel-Fenster in Pixeln (d = Bildschirm-dpi des Systems, nur für die ungefähre
' Umrechnung in Punkte vor dem Anzeigen). False, wenn minimiert/unsichtbar.
Private Function ExcelRechteck(ByRef h As LongPtr, ByRef r As FENSTER_RECHTECK, ByRef d As Double) As Boolean
    Dim dx As Double, dy As Double
    On Error GoTo Ende
    If Not Application.Visible Then Exit Function
    h = ExcelFenster()
    If h = 0 Then Exit Function
    If IsIconic(h) <> 0 Then Exit Function
    If GetWindowRect(h, r) = 0 Then Exit Function
    If r.Rechts - r.Links < 100 Or r.Unten - r.Oben < 100 Then Exit Function
    If Not Dpi(dx, dy) Then Exit Function
    d = dx
    ExcelRechteck = True
Ende:
End Function

' Kennung des Bildschirms, auf dem das Excel-Fenster (größtenteils) steht: Auflösung
' in Pixeln, z. B. "3840x2160"
Private Function MonitorKennung(ByRef re As FENSTER_RECHTECK) As String
    Dim mi As MONITOR_INFO, hMon As LongPtr
    On Error GoTo Ende
    hMon = MonitorFromRect(re, MONITOR_DEFAULTTONEAREST)
    If hMon = 0 Then GoTo Ende
    mi.cbSize = LenB(mi)
    If GetMonitorInfoA(hMon, mi) = 0 Then GoTo Ende
    MonitorKennung = CStr(mi.rcMonitor.Rechts - mi.rcMonitor.Links) & "x" & CStr(mi.rcMonitor.Unten - mi.rcMonitor.Oben)
    Exit Function
Ende:
    MonitorKennung = "unbekannt"
End Function

' Liegt eine gemerkte Lage sinnvoll auf dem Bildschirm von Excel? Die linke obere
' Ecke muss mindestens 100 Pixel vor dem rechten und 40 vor dem unteren Rand des
' Arbeitsbereichs liegen. Alte, falsch umgerechnete Lagen (z. B. am rechten Rand)
' fallen so heraus.
Private Function LageGueltig(ByRef re As FENSTER_RECHTECK, ByVal dx As Long, ByVal dy As Long) As Boolean
    Dim mi As MONITOR_INFO, hMon As LongPtr, x As Long, y As Long
    On Error GoTo Ende
    hMon = MonitorFromRect(re, MONITOR_DEFAULTTONEAREST)
    If hMon = 0 Then Exit Function
    mi.cbSize = LenB(mi)
    If GetMonitorInfoA(hMon, mi) = 0 Then Exit Function
    x = re.Links + dx: y = re.Oben + dy
    LageGueltig = (x >= mi.rcWork.Links - 20 And x <= mi.rcWork.Rechts - 100 And _
                   y >= mi.rcWork.Oben - 20 And y <= mi.rcWork.Unten - 40)
Ende:
End Function

' Gemerkte Lage für einen Bildschirm lesen ("X;dx;dy;b;h", dx/dy Pixel, b/h Punkte)
Private Function LageLesen(ByVal schluessel As String, ByVal mon As String, ByRef dx As Long, ByRef dy As Long, _
                           ByRef w As Single, ByRef h As Single) As Boolean
    Dim s As String, t() As String
    On Error GoTo Ende
    s = GetSetting(TOOL_NAME, REG_BEREICH, schluessel & "@" & mon, "")
    If Len(s) = 0 Then Exit Function
    t = Split(s, ";")
    If UBound(t) <> 4 Then Exit Function
    If t(0) <> "X" Then Exit Function
    dx = CLng(Val(t(1))): dy = CLng(Val(t(2))): w = Val(t(3)): h = Val(t(4))
    LageLesen = (w >= 20 And h >= 20)
Ende:
End Function

' Größe aus einem alten Eintrag ohne Bildschirm (bis 1.64.11) übernehmen; die
' Lage daraus nicht (Umrechnung war unzuverlässig)
Private Sub GroesseAusAlt(ByVal f As Object, ByVal schluessel As String)
    Dim s As String, t() As String, n As Long
    On Error GoTo Ende
    s = GetSetting(TOOL_NAME, REG_BEREICH, schluessel, "")
    If Len(s) = 0 Then Exit Sub
    t = Split(s, ";")
    n = UBound(t)
    If n < 3 Then Exit Sub
    GroesseSetzen f, Val(t(n - 1)), Val(t(n))
Ende:
End Sub

' Größe setzen, höchstens so groß wie der Arbeitsbereich des Bildschirms von Excel
Private Sub GroesseSetzen(ByVal f As Object, ByVal w As Single, ByVal h As Single)
    Dim ex As LongPtr, re As FENSTER_RECHTECK, d As Double, mi As MONITOR_INFO, hMon As LongPtr
    Dim sx As Double, sy As Double, mw As Single, mh As Single
    On Error GoTo Ende
    If w < 20 Or h < 20 Then Exit Sub
    If ExcelRechteck(ex, re, d) And Dpi(sx, sy) Then
        hMon = MonitorFromRect(re, MONITOR_DEFAULTTONEAREST)
        mi.cbSize = LenB(mi)
        If hMon <> 0 Then
            If GetMonitorInfoA(hMon, mi) <> 0 Then
                mw = (mi.rcWork.Rechts - mi.rcWork.Links) * 72 / sx
                mh = (mi.rcWork.Unten - mi.rcWork.Oben) * 72 / sy
                If mw > 50 And w > mw Then w = mw
                If mh > 50 And h > mh Then h = mh
            End If
        End If
    End If
    On Error Resume Next
    f.StartUpPosition = 0                   ' manuell
    f.Width = w
    f.Height = h
Ende:
End Sub

' Spur für die Fehlersuche: %TEMP%\<Tool>\Fenster.log (höchstens etwa 200 KB,
' dann neu). Nie ein Fehler nach außen.
Public Sub FensterLog(ByVal text As String)
    Dim ordner As String, datei As String, nr As Integer
    On Error GoTo Ende
    ordner = Environ$("TEMP")
    If Len(ordner) = 0 Then Exit Sub
    ordner = ordner & "\" & TOOL_NAME
    If Len(Dir$(ordner, vbDirectory)) = 0 Then MkDir ordner
    datei = ordner & "\Fenster.log"
    If Len(Dir$(datei)) > 0 Then
        If FileLen(datei) > 200000 Then Kill datei
    End If
    nr = FreeFile
    Open datei For Append As #nr
    Print #nr, Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  " & TOOL_VERSION & "  " & text
    Close #nr
    Exit Sub
Ende:
    On Error Resume Next
    If nr <> 0 Then Close #nr
End Sub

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
' Ausgangspunkt für Umschalt+Klick einer ListView (Auswahlmarke, Windows
' "selection mark", Index ab 0, -1 = keiner). Nach ListItems.Clear und Neuaufbau
' steht er auf keiner Zeile; Umschalt+Klick markierte dann ab Zeile 1 (Frank
' 30.12.2026). Das Stapelfenster setzt ihn nach jedem Neuaufbau wieder (ab PDF2E
' 1.65.1 / XL2E 1.57.1 / TXT2E 1.37.1). Ohne Fenster oder bei Fehlern -1 bzw. nichts.
'------------------------------------------------------------------------------
Public Function ListViewMarke(ByVal lv As Object) As Long
    Dim h As LongPtr
    ListViewMarke = -1
    On Error GoTo Ende
    h = CLngPtr(lv.hWnd)
    If h = 0 Then Exit Function
    ListViewMarke = CLng(SendMessageWert(h, LVM_GETSELECTIONMARK, 0, 0))
Ende:
End Function

Public Sub ListViewMarkeSetzen(ByVal lv As Object, ByVal index As Long)
    Dim h As LongPtr
    On Error GoTo Ende
    If index < 0 Or index >= lv.ListItems.Count Then Exit Sub
    h = CLngPtr(lv.hWnd)
    If h = 0 Then Exit Sub
    SendMessageWert h, LVM_SETSELECTIONMARK, 0, CLngPtr(index)
Ende:
End Sub

'------------------------------------------------------------------------------
' Hilfen
'------------------------------------------------------------------------------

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
