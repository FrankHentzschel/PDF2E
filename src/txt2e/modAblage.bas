Attribute VB_Name = "modAblage"
'==============================================================================
' Ablagefenster (PDF2E und XL2E): Rechnungsdatei aus dem Explorer hineinziehen,
' dann läuft derselbe Ablauf wie mit der Schaltfläche QUELLE_SCHALTFLAECHE
' ("PDF einlesen" bzw. "Excel einlesen": einlesen, Vorgaben, prüfen).
' Welche Dateien angenommen werden, steht in modProdukt (ABLAGE_DATEIART,
' ABLAGE_ENDUNGEN, ABLAGE_EINSTELLUNG). Gemeinsames Modul (src/gemeinsam.txt).
'
' Excel liefert beim Ablegen einer Datei auf Zellen keinen Pfad. Deshalb ein
' ListView-Steuerelement (MSCOMCTL.OCX, "Microsoft Windows Common Controls 6.0")
' mit OLEDropMode = manuell; dessen Ereignis OLEDragDrop liefert die Dateien.
'
' Ab 1.23.0 sitzt das Steuerelement in einem kleinen, frei schwebenden Fenster
' (UserForm frmAblage, ohne Rahmen-Code), nicht mehr im Blatt: Excel schaltete
' das Feld im Blatt immer wieder auf ein reines Bild zurück, Ablegen landete dann
' bei Excel selbst. Das Fenster erscheint nur, solange das Blatt "Rechnung" dieser
' Mappe angezeigt wird.
'
' Robustheit:
' - Nur wenn das Steuerelement für diese Excel-Bitness registriert ist und Excel
'   es zulässt (Trust Center, ActiveX). Sonst bleibt alles wie bisher (Schaltfläche).
' - Ereigniscode (clsDateiAblage, WithEvents ... As MSComctlLib.ListView) braucht
'   den Verweis "Microsoft Windows Common Controls 6.0 (SP6)". Dieses Modul ruft
'   ihn nur über Application.Run auf (modAblageKlasse); fehlt das Steuerelement,
'   wird er nie kompiliert. Fehlt nur der Verweis, setzt das Programm ihn, wenn der Zugriff
'   auf das VBA-Projektobjektmodell erlaubt ist.
' - Abschalten je Platz oder für alle: Einstellung ABLAGE_EINSTELLUNG = Nein
'   (PDF2E "PDF-Ablagefeld", XL2E "Excel-Ablagefeld").
' - Warum das Fenster fehlt: Blatt "Protokoll" (Einträge "Ablagefeld: ...") oder
'   Makro PDF2E_AblageDiagnose bzw. XL2E_AblageDiagnose (Alt+F8).
'==============================================================================
Option Explicit

Private Const ABLAGE_NAME As String = "PDF2E_Ablage"           ' altes Feld im Blatt (PDF2E 1.20/1.21), wird entfernt
Private Const ABLAGE_PROGID As String = "MSComctlLib.ListViewCtrl.2"
Private Const ABLAGE_VERWEIS As String = "MSComctlLib"
Private Const ABLAGE_VERWEIS_GUID As String = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}"
Private Const FENSTER_NAME As String = "frmAblage"
Private Const LISTE_NAME As String = "lvAblage"
Private Const FENSTER_BREITE As Single = 150
Private Const FENSTER_HOEHE As Single = 130
Private Const FENSTER_SCHLUESSEL As String = "Ablage"   ' gemerkte Lage in der Registry (modFenster)

Private Const ABSTAND_SCHALTFLAECHEN As Single = 12        ' Punkte rechts neben den Schaltflächen
Private Const LOGPIXELSX As Long = 88
Private Const LOGPIXELSY As Long = 90
Private Const FEHLER_NICHT_VERTRAUENSWUERDIG As Long = -2146762748   ' &H800B0004 TRUST_E_SUBJECT_NOT_TRUSTED
Private Const ACTIVEX_ABHILFE As String = "Abhilfe am Arbeitsplatz: Datei > Optionen > Trust Center > Einstellungen für das Trust Center > " & _
    "ActiveX-Einstellungen, statt 'Alle Steuerelemente ohne Benachrichtigung deaktivieren' die zweite oder dritte Option " & _
    "(mit Benachrichtigung) wählen, Excel neu starten. Einlesen über die Schaltfläche geht auch ohne Ablagefenster."

' Bildschirm-DPI, um Pixel (PointsToScreenPixels) in Punkte (UserForm.Left/Top) umzurechnen
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long

Private mDateien As Collection      ' abgelegte Dateien bis zur Verarbeitung (OnTime)
Private mStapel As Collection        ' mehrere abgelegte Dateien für den Stapel (PDF2E/XL2E)
Private mStapelHinweis As String
Private mVorgabe As String          ' Datei für den nächsten Aufruf von QuelleAuswaehlen
Private mLinks As Single, mOben As Single   ' zuletzt benutzte Fensterposition (0 = Standard)
Private mPositionGrund As String    ' warum das Fenster nicht neben den Schaltflächen steht (leer = steht dort)
Private mPositionGemeldet As String
Private mGeschlossen As Boolean     ' Anwender hat das Fenster mit X geschlossen
Private mSperre As String           ' Office lässt das Steuerelement nicht zu (ActiveX gesperrt): Grund, bis zum nächsten Öffnen kein neuer Versuch

'------------------------------------------------------------------------------
' Start (modAnwendung.ProduktNachStart, nach dem Splash)
'------------------------------------------------------------------------------
Public Sub AblageStart()
    On Error GoTo Ende
    FensterLog "AblageStart: altes Feld entfernen"
    AltesFeldEntfernen
    FensterLog "AblageStart: Registrierung prüfen"
    If Not AblageGewuenscht() Then
        Meldung "aus, Einstellung " & ABLAGE_EINSTELLUNG & " = " & EinstellungOderLeer(ABLAGE_EINSTELLUNG) & "."
        Exit Sub
    End If
    If Not AblageRegistriert() Then
        Meldung "nicht verfügbar. " & RegistrierungText()
        Exit Sub
    End If
    FensterLog "AblageStart: auffrischen"
    AblageAuffrischen
    Exit Sub
Ende:
    Meldung "Start fehlgeschlagen (" & Err.Number & ": " & Err.Description & ")."
End Sub

' Bei jedem Blattwechsel und beim Aktivieren der Mappe: Fenster zeigen, wenn das
' Blatt "Rechnung" dieser Mappe angezeigt wird, sonst verbergen
Public Sub AblageAuffrischen()
    On Error Resume Next
    If AktionLaeuft() Then Exit Sub
    If StartLaeuft() Then Exit Sub          ' erst nach ProduktNachStart (modAnwendung, ab 1.64.13)         ' kein Flackern während Einlesen/Erzeugen; AktionBeenden ruft erneut auf
    If ActiveWorkbook Is ThisWorkbook And ActiveSheet.Name = BLATT_RECHNUNG Then
        If AblageGewuenscht() And Not mGeschlossen Then AblageZeigen
    Else
        AblageVerbergen
    End If
End Sub

Public Sub AblageZeigen()
    Dim f As Object
    On Error GoTo Fehler
    If FensterBeendet() Then Exit Sub       ' Mappe wird geschlossen (modFenster)
    If Len(mSperre) > 0 Then Exit Sub       ' Office sperrt ActiveX: einmal gemeldet, nicht bei jedem Blattwechsel erneut
    If Not AblageRegistriert() Then Exit Sub
    Set f = Fenster()
    If f Is Nothing Then
        Set f = FensterAnlegen()
        If f Is Nothing Then Exit Sub
    ElseIf Not MakroErgebnis("AblageKlasseAktiv") Then
        ListeVerbinden f                    ' nach einem Programmabbruch (VBA-Projekt zurückgesetzt)
    End If
    If Not f.Visible Then
        On Error Resume Next
        f.StartUpPosition = 0               ' manuell
        On Error GoTo Fehler
        ' Vom Anwender verschoben/vergrößert (ab 1.60.0 / XL2E 1.52.0 / TXT2E 1.32.0):
        ' gemerkte Lage aus der Registry, sonst wie bisher neben den Schaltflächen
        If Not FensterGemerktSetzen(f, FENSTER_SCHLUESSEL) Then
            If Not NebenSchaltflaechen(f) Then
                If mLinks = 0 And mOben = 0 Then
                    f.Left = Application.Left + Application.Width - FENSTER_BREITE - 40
                    f.Top = Application.Top + 170
                Else
                    f.Left = mLinks
                    f.Top = mOben
                End If
            End If
            FensterStand f
        End If
        f.Show vbModeless
        FensterRahmen f                     ' Größe mit der Maus änderbar
        If Not FensterIstGemerkt(FENSTER_SCHLUESSEL) Then FensterStand f   ' Rand kann die Größe minimal ändern
        ' Nach dem Blattwechsel hat Excel Fenster und Bildlauf evtl. noch nicht fertig
        ' aufgebaut: Position eine Sekunde später noch einmal setzen
        On Error Resume Next
        Application.OnTime Now + TimeSerial(0, 0, 1), "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AblageAusrichten"
        On Error Resume Next
        AppActivate ActiveWindow.Caption    ' Fokus zurück an Excel (Tastatur im Blatt); Titel beginnt mit dem Mappennamen
    End If
    Exit Sub
Fehler:
    Meldung "Fenster nicht angezeigt (" & Err.Number & ": " & Err.Description & ")."
End Sub

' Aus AblageZeigen per OnTime: Position nachziehen, Grund bei Fehlschlag ins Protokoll
Public Sub AblageAusrichten()
    Dim f As Object
    On Error Resume Next
    Set f = Fenster()
    If f Is Nothing Then Exit Sub
    If Not f.Visible Then Exit Sub
    If FensterBeendet() Then Exit Sub
    If ActiveSheet.Name <> BLATT_RECHNUNG Then Exit Sub
    If FensterIstGemerkt(FENSTER_SCHLUESSEL) Then Exit Sub      ' Anwender hat es selbst platziert
    If Not NebenSchaltflaechen(f) Then
        If mPositionGrund <> mPositionGemeldet Then
            Meldung "Fenster nicht neben den Schaltflächen: " & mPositionGrund
            mPositionGemeldet = mPositionGrund
        End If
    End If
End Sub

' Fenster rechts neben die Schaltflächen im Blatt Rechnung setzen (gleiche Höhe
' wie der Block). False, wenn die Schaltflächen fehlen oder nicht sichtbar sind;
' dann gilt die bisherige Position.
Private Function NebenSchaltflaechen(ByVal f As Object) As Boolean
    Dim l As Double, o As Double, r As Double, u As Double
    If Not SchaltflaechenBereich(l, o, r, u, mPositionGrund) Then Exit Function
    On Error GoTo Fehler
    f.Left = r + ABSTAND_SCHALTFLAECHEN
    f.Top = o
    If u - o >= 80 Then f.Height = u - o
    f.Controls(LISTE_NAME).Height = f.InsideHeight
    FensterStand f                          ' vom Programm gesetzt, nicht vom Anwender (modFenster)
    NebenSchaltflaechen = True
    Exit Function
Fehler:
    mPositionGrund = "Fehler " & Err.Number & " beim Fenster setzen: " & Err.Description
End Function

' Bereich der Schaltflächen TOOL_NAME_... im aktiven Blatt in Bildschirm-Punkten
' (für Left/Top einer UserForm). False mit Grund, wenn sie fehlen oder nicht
' sichtbar sind. Auch für das Stapelfenster (TXT2E, modStapel).
Public Function SchaltflaechenBereich(ByRef links As Double, ByRef oben As Double, ByRef rechts As Double, _
                                      ByRef unten As Double, ByRef grund As String) As Boolean
    Dim ws As Worksheet, shp As Shape, pn As Object, gefunden As Boolean, i As Long, schritt As String
    Dim l As Double, r As Double, t As Double, u As Double
    Dim dpiX As Long, dpiY As Long, hdc As LongPtr
    On Error GoTo Fehler
    grund = vbNullString
    schritt = "Schaltflächen"
    Set ws = ActiveSheet
    For Each shp In ws.Shapes
        If Left$(shp.Name, Len(TOOL_NAME) + 1) = TOOL_NAME & "_" And shp.Visible Then
            If Not gefunden Then
                l = shp.Left: r = shp.Left + shp.Width: t = shp.Top: u = shp.Top + shp.Height
                gefunden = True
            Else
                If shp.Left < l Then l = shp.Left
                If shp.Left + shp.Width > r Then r = shp.Left + shp.Width
                If shp.Top < t Then t = shp.Top
                If shp.Top + shp.Height > u Then u = shp.Top + shp.Height
            End If
        End If
    Next shp
    If Not gefunden Then grund = "keine Schaltflächen " & TOOL_NAME & "_... im Blatt " & ws.Name & ".": Exit Function

    ' Bereich, in dem die Schaltflächen stehen (bei fixierten Fenstern)
    ' Panes nicht per For Each (Fehler 438 bei Frank), sondern über den Index
    schritt = "Fensterbereich"
    For i = 1 To ActiveWindow.Panes.Count
        If PunktSichtbar(ActiveWindow.Panes(i), l, t) Then Set pn = ActiveWindow.Panes(i): Exit For
    Next i
    If pn Is Nothing Then grund = "Schaltflächen nicht im sichtbaren Bereich (" & ActiveWindow.Panes.Count & " Bereich(e)).": Exit Function

    schritt = "DPI"
    hdc = GetDC(0)
    dpiX = GetDeviceCaps(hdc, LOGPIXELSX)
    dpiY = GetDeviceCaps(hdc, LOGPIXELSY)
    ReleaseDC 0, hdc
    If dpiX <= 0 Or dpiY <= 0 Then grund = "Bildschirm-DPI unbekannt.": Exit Function

    schritt = "Umrechnung"
    links = pn.PointsToScreenPixelsX(l) * 72 / dpiX
    rechts = pn.PointsToScreenPixelsX(r) * 72 / dpiX
    oben = pn.PointsToScreenPixelsY(t) * 72 / dpiY
    unten = pn.PointsToScreenPixelsY(u) * 72 / dpiY
    SchaltflaechenBereich = True
    Exit Function
Fehler:
    grund = "Fehler " & Err.Number & " bei " & schritt & ": " & Err.Description
End Function

Private Function PunktSichtbar(ByVal pn As Object, ByVal l As Double, ByVal t As Double) As Boolean
    Dim vr As Range
    On Error Resume Next
    Set vr = pn.VisibleRange
    If vr Is Nothing Then Exit Function
    PunktSichtbar = (l >= vr.Left And l < vr.Left + vr.Width And t >= vr.Top And t < vr.Top + vr.Height)
End Function

Public Sub AblageVerbergen()
    On Error Resume Next
    If AktionLaeuft() Then Exit Sub         ' Mappenwechsel während einer Aktion
    FensterVerbergen
End Sub

Private Sub FensterVerbergen()
    Dim f As Object
    On Error Resume Next
    Set f = Fenster()
    If f Is Nothing Then Exit Sub
    If f.Visible Then
        mLinks = f.Left
        mOben = f.Top
        FensterMerken f, FENSTER_SCHLUESSEL ' nur wenn verschoben/Größe geändert (Registry)
        f.Hide
    End If
End Sub

' Aus frmAblage.QueryClose (X): bis zum nächsten Öffnen der Mappe nicht mehr zeigen
Public Sub AblageGeschlossen()
    mGeschlossen = True
    FensterVerbergen
End Sub

' Beim Schließen der Mappe (Workbook_BeforeClose)
Public Sub AblageEntladen()
    Dim f As Object
    On Error Resume Next
    FensterBeenden                          ' ab jetzt kein Anzeigen/Größe ändern mehr (modFenster)
    Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AblageKlasseTrennen"
    Set f = Fenster()
    If Not f Is Nothing Then
        FensterMerken f, FENSTER_SCHLUESSEL
        Unload f
    End If
End Sub

' Fenster laden, ListView hinzufügen, einrichten und Ereignis verbinden
Private Function FensterAnlegen() As Object
    Dim f As Object, c As Object
    On Error GoTo Fehler
    FensterLog "Ablagefenster: laden"      ' Spur (Speichermeldung 28.12.2026)
    Set f = VBA.UserForms.Add(FENSTER_NAME)
    f.Caption = TOOL_NAME & " - " & ABLAGE_DATEIART & " ablegen"
    f.BackColor = vbWhite
    f.Width = FENSTER_BREITE
    f.Height = FENSTER_HOEHE
    FensterRahmen f                         ' ziehbarer Rand (modFenster), Inhalt passt frmAblage.Resize an

    On Error Resume Next
    Set c = f.Controls.Add(ABLAGE_PROGID, LISTE_NAME, True)
    If c Is Nothing Then
        ' Office 2024 / Microsoft 365 sperren ActiveX-Steuerelemente ab Werk ("Alle Steuerelemente
        ' ohne Benachrichtigung deaktivieren"), dann Fehler &H800B0004 (Saalfeld 21.12.2026, 64 Bit)
        If Err.Number = FEHLER_NICHT_VERTRAUENSWUERDIG Then
            mSperre = "Office sperrt ActiveX-Steuerelemente (ab Office 2024 / Microsoft 365 Standard). " & ACTIVEX_ABHILFE
        Else
            mSperre = "Steuerelement im Fenster nicht anlegbar (" & Err.Number & ": " & EinzeiligerText(Err.Description) & _
                      "). Möglich: ActiveX im Trust Center deaktiviert. " & ACTIVEX_ABHILFE
        End If
        Meldung mSperre
        Unload f
        Exit Function
    End If
    On Error GoTo Fehler
    c.Left = 0
    c.Top = 0
    c.Width = f.InsideWidth
    c.Height = f.InsideHeight

    If Not ListeVerbinden(f) Then
        Unload f
        Exit Function
    End If
    Set FensterAnlegen = f
    Exit Function
Fehler:
    Meldung "Fenster nicht angelegt (" & Err.Number & ": " & Err.Description & ")."
    On Error Resume Next
    If Not f Is Nothing Then Unload f
End Function

' ListView einrichten (spätgebunden) und an clsDateiAblage binden
Private Function ListeVerbinden(ByVal f As Object) As Boolean
    Dim c As Object, lv As Object
    On Error GoTo Fehler
    Set c = f.Controls(LISTE_NAME)
    On Error Resume Next
    Set lv = c.Object                       ' MSForms liefert das Steuerelement hinter .Object
    If lv Is Nothing Then Set lv = c
    On Error GoTo Fehler
    lv.OLEDropMode = 1                      ' ccOLEDropManual: Ereignis OLEDragDrop
    lv.View = 2                             ' lvwList
    lv.LabelEdit = 1                        ' lvwManual
    lv.HideSelection = True
    lv.BorderStyle = 0                      ' ccNone, Rahmen hat das Fenster
    lv.Font.Size = 10
    lv.ListItems.Clear
    lv.ListItems.Add , , ABLAGE_DATEIART & " hier"  ' kurze Zeilen: die Listenansicht kürzt längere
    lv.ListItems.Add , , "ablegen:"
    lv.ListItems.Add , , "wird eingelesen"
    lv.ListItems.Add , , "und geprüft"

    If KlasseVerbinden(c) Then ListeVerbinden = True     ' Hülle übergeben: die Klasse probiert sie und .Object
    Exit Function
Fehler:
    Meldung "Einrichten fehlgeschlagen (" & Err.Number & ": " & Err.Description & ")."
End Function

' clsDateiAblage über Application.Run erzeugen (siehe Kopf). Schlägt das fehl,
' fehlt meist der Verweis auf MSComctlLib: einmal versuchen, ihn zu setzen
' (geht nur mit "Zugriff auf das VBA-Projektobjektmodell vertrauen").
Private Function KlasseVerbinden(ByVal c As Object) As Boolean
    Dim grund As String
    If MakroAusfuehren("AblageKlasseVerbinden", c, grund) Then KlasseVerbinden = True: Exit Function
    If Not VerweisVorhanden() Then
        On Error Resume Next
        ThisWorkbook.VBProject.References.AddFromGuid ABLAGE_VERWEIS_GUID, 2, 0
        On Error GoTo 0
        If MakroAusfuehren("AblageKlasseVerbinden", c, grund) Then KlasseVerbinden = True: Exit Function
        grund = grund & " Verweis ""Microsoft Windows Common Controls 6.0 (SP6)"" fehlt (Extras > Verweise)."
    End If
    Meldung "Ereignis nicht verbunden, Fenster wird nicht angezeigt. " & grund
End Function

' AblageKlasseVerbinden gibt True oder einen Grund (Text) zurück
Private Function MakroAusfuehren(ByVal makro As String, ByVal arg As Object, ByRef grund As String) As Boolean
    Dim v As Variant
    On Error GoTo Fehler
    v = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & makro, arg)
    If VarType(v) = vbBoolean Then
        MakroAusfuehren = v
    ElseIf VarType(v) = vbString Then
        grund = v
    Else
        grund = makro & " nicht ausführbar."
    End If
    Exit Function
Fehler:
    grund = makro & ": " & Err.Number & " " & Err.Description
End Function

Private Function MakroErgebnis(ByVal makro As String) As Boolean
    Dim v As Variant
    On Error Resume Next
    v = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & makro)
    If VarType(v) = vbBoolean Then MakroErgebnis = v
End Function

Private Function Fenster() As Object
    Dim f As Object
    For Each f In VBA.UserForms
        If f.Name = FENSTER_NAME Then Set Fenster = f: Exit Function
    Next f
End Function

'------------------------------------------------------------------------------
' Speichern: altes Feld im Blatt (1.20/1.21) nie mitspeichern. Der Verweis auf
' MSComctlLib bleibt ab 1.23.0 in der Mappe (das Fenster setzt ihn nicht selbst).
'------------------------------------------------------------------------------
Public Sub AblageVorSpeichern()
    AltesFeldEntfernen
End Sub

Public Sub AblageNachSpeichern()
End Sub

' Feld im Blatt aus PDF2E 1.20/1.21 entfernen (auch ein kaputtes, mitgespeichertes)
Private Sub AltesFeldEntfernen()
    Dim ws As Worksheet, i As Long, gespeichert As Boolean, entfernt As Boolean, pid As String
    On Error Resume Next
    gespeichert = ThisWorkbook.Saved
    Set ws = ThisWorkbook.Worksheets(BLATT_RECHNUNG)
    For i = ws.OLEObjects.Count To 1 Step -1
        pid = vbNullString
        pid = ws.OLEObjects(i).progID
        If ws.OLEObjects(i).Name = ABLAGE_NAME Or LCase$(Left$(pid, 24)) = LCase$("MSComctlLib.ListViewCtrl") Then
            ws.OLEObjects(i).Delete
            entfernt = True
        End If
    Next i
    If entfernt And gespeichert Then ThisWorkbook.Saved = True
End Sub

Private Function VerweisVorhanden() As Boolean
    Dim r As Object
    On Error Resume Next
    For Each r In ThisWorkbook.VBProject.References
        If r.Name = ABLAGE_VERWEIS Then VerweisVorhanden = True: Exit Function
    Next r
End Function

'------------------------------------------------------------------------------
' Ablegen (aus clsDateiAblage): erst nach dem Ereignis verarbeiten, damit der
' Explorer nicht wartet und Meldungen im Vordergrund erscheinen
'------------------------------------------------------------------------------
Public Sub AblageDateienMerken(ByVal dateien As Collection)
    ' Während der Stapelprüfung nichts annehmen (ab PDF2E 1.64.16 / XL2E 1.56.15 / TXT2E 1.36.16)
    If StapelPruefungLaeuft() Then
        Beep
        AblageMeldung "Während der Stapelprüfung abgelegt, nicht übernommen."
        Exit Sub
    End If
    Set mDateien = dateien
    Application.OnTime Now, "AblageVerarbeiten"
End Sub

' Eine Datei: einlesen wie mit der Schaltfläche. Mehrere (PDF2E/XL2E, ab PDF2E
' 1.41.0 / XL2E 1.32.0): Stapel (modStapel), jede Rechnung wird weiterhin einzeln
' geprüft und erzeugt. TXT2E (Spool-Dateien) nimmt nur die erste Datei; mehrere
' Rechnungen kommen dort aus einer Spool-Datei.
Public Sub AblageVerarbeiten()
    Dim dat As New Collection, v As Variant, n As Long, i As Long, liste As String
    If mDateien Is Nothing Then Exit Sub
    For Each v In mDateien
        If IstQuellDatei(CStr(v)) Then dat.Add CStr(v) Else n = n + 1
    Next v
    Set mDateien = Nothing

    On Error Resume Next
    AppActivate Application.Caption         ' Excel nach vorn (abgelegt wurde aus dem Explorer)
    ThisWorkbook.Activate
    On Error GoTo 0

    If dat.Count = 0 Then
        MsgBox "Bitte eine " & ABLAGE_DATEIART & "-Rechnung (" & EndungenText() & ") ablegen." & _
            IIf(n > 0, vbLf & "Abgelegt wurde keine " & ABLAGE_DATEIART & "-Datei.", ""), _
            vbExclamation, TOOL_NAME
        Exit Sub
    End If
    If dat.Count > 1 And ABLAGE_ENDUNGEN <> "*" Then
        ' Stapel: QuelleAuswaehlen holt die Liste über AblageStapelHolen
        Set mStapel = dat
        mStapelHinweis = IIf(n > 0, n & " Datei(en) ohne " & EndungenText() & " übersprungen.", "")
        RechnungEinlesen
        Set mStapel = Nothing
        mStapelHinweis = vbNullString
        Exit Sub
    End If
    If dat.Count > 1 Then
        For i = 2 To dat.Count
            If i > 6 Then liste = liste & vbLf & "  ...": Exit For
            liste = liste & vbLf & "  " & Mid$(dat(i), InStrRev(dat(i), "\") + 1)
        Next i
        If MsgBox(dat.Count & " Dateien abgelegt. Mehrere Rechnungen liest " & TOOL_NAME & " aus EINER Spool-Datei " & _
                  "(Stapelfenster)." & vbLf & vbLf & _
                  "Jetzt eingelesen wird:" & vbLf & "  " & Mid$(dat(1), InStrRev(dat(1), "\") + 1) & vbLf & vbLf & _
                  "Danach bitte einzeln ablegen:" & liste, vbOKCancel + vbInformation, TOOL_NAME) <> vbOK Then Exit Sub
    End If

    ' XL2E: eine Excel-Datei mit mehreren Rechnungen (Sammeldatei) wird ein Stapel wie
    ' mehrere abgelegte Dateien (modSammel, ab XL2E 1.51.0); andere Produkte: False
    If ABLAGE_ENDUNGEN <> "*" Then
        If ProduktJa("IstSammelDatei", dat(1)) Then
            Protokoll "Info", "Abgelegt (Sammeldatei): " & dat(1)
            Set mStapel = dat
            mStapelHinweis = IIf(n > 0, n & " Datei(en) ohne " & EndungenText() & " übersprungen.", "")
            RechnungEinlesen
            Set mStapel = Nothing
            mStapelHinweis = vbNullString
            Exit Sub
        End If
    End If

    Protokoll "Info", "Abgelegt: " & dat(1)
    ' Stapel: Anhängen bzw. Rückfrage jetzt in modStapel.StapelEinzelDatei (aus
    ' QuelleAuswaehlen, auch für die Dateiauswahl; ab PDF2E 1.61.0 / XL2E 1.53.0)
    mVorgabe = dat(1)
    RechnungEinlesen                        ' derselbe Ablauf wie die Schaltfläche (QuelleAuswaehlen holt mVorgabe)
    mVorgabe = vbNullString
End Sub

' Funktion des Produkts mit einem Argument aufrufen, falls es sie gibt (z. B.
' modSammel.IstSammelDatei nur in XL2E). Fehlt sie oder schlägt sie fehl: False.
Private Function ProduktJa(ByVal makro As String, ByVal arg As String) As Boolean
    Dim v As Variant
    On Error Resume Next
    v = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & makro, arg)
    If Err.Number = 0 Then ProduktJa = (VarType(v) = vbBoolean And v = True)
    Err.Clear
End Function

' Für modProdukt.QuelleAuswaehlen (PDF2E/XL2E): mehrere abgelegte Dateien als
' Stapel, Nothing = keine (einmalig). hinweis = übersprungene Dateien.
Public Function AblageStapelHolen(ByRef hinweis As String) As Collection
    Set AblageStapelHolen = mStapel
    hinweis = mStapelHinweis
    Set mStapel = Nothing
    mStapelHinweis = vbNullString
End Function

' Für modProdukt.QuelleAuswaehlen: abgelegte Datei statt Dateiauswahl (einmalig)
Public Function AblageVorgabeHolen() As String
    AblageVorgabeHolen = mVorgabe
    mVorgabe = vbNullString
End Function

' Endung aus ABLAGE_ENDUNGEN (z. B. ".pdf" oder ".xlsx;.xlsm;.xls"), kein Ordner,
' keine Excel-Sperrdatei (~$Name.xlsx)
Public Function IstQuellDatei(ByVal pfad As String) As Boolean
    Dim datei As String, endung As String, e As Variant
    On Error Resume Next
    datei = Mid$(pfad, InStrRev(pfad, "\") + 1)
    If Left$(datei, 2) = "~$" Then Exit Function
    ' "*" (TXT2E): jede Datei, Spool-Dateien haben meist keine Endung
    If ABLAGE_ENDUNGEN = "*" Then IstQuellDatei = ((GetAttr(pfad) And vbDirectory) = 0): Exit Function
    If InStrRev(datei, ".") = 0 Then Exit Function
    endung = LCase$(Mid$(datei, InStrRev(datei, ".")))
    For Each e In Split(ABLAGE_ENDUNGEN, ";")
        If endung = LCase$(Trim$(CStr(e))) Then
            IstQuellDatei = ((GetAttr(pfad) And vbDirectory) = 0)
            Exit Function
        End If
    Next e
End Function

' "*.pdf" bzw. "*.xlsx, *.xlsm, *.xls" für Meldungen
Public Function EndungenText() As String
    If ABLAGE_ENDUNGEN = "*" Then EndungenText = "jede Datei": Exit Function
    EndungenText = "*" & Replace(ABLAGE_ENDUNGEN, ";", ", *")
End Function

'------------------------------------------------------------------------------
' Diagnose (Alt+F8 > PDF2E_AblageDiagnose bzw. XL2E_AblageDiagnose): warum fehlt das Fenster?
'------------------------------------------------------------------------------
Public Sub AblageDiagnose()
    Dim t As String, f As Object, vbaZugriff As String, wert As String, n As Long
    wert = EinstellungOderLeer(ABLAGE_EINSTELLUNG)
    t = TOOL_NAME & " " & TOOL_VERSION & ", " & SystemText() & vbLf & vbLf
    t = t & "Einstellung " & ABLAGE_EINSTELLUNG & ": " & IIf(Len(wert) = 0, "(keine Zeile = an)", wert) & _
        IIf(AblageGewuenscht(), "  -> an", "  -> AUS") & vbLf
    t = t & "Steuerelement: " & RegistrierungText() & vbLf
    t = t & "ActiveX (Trust Center): " & ActiveXText() & vbLf
    If Len(mSperre) > 0 Then t = t & "Zuletzt: " & mSperre & vbLf
    Set f = Fenster()
    If f Is Nothing Then
        t = t & "Fenster: nicht geladen" & vbLf
    Else
        t = t & "Fenster: geladen, " & IIf(f.Visible, "sichtbar", "verborgen") & vbLf
        t = t & "Position: " & IIf(Len(mPositionGrund) = 0, "neben den Schaltflächen (oder noch nicht berechnet)", mPositionGrund) & vbLf
    End If
    t = t & "Mit X geschlossen: " & IIf(mGeschlossen, "ja (erscheint erst nach neuem Öffnen)", "nein") & vbLf
    t = t & "Ereignis verbunden: " & IIf(MakroErgebnis("AblageKlasseAktiv"), "ja", "nein") & vbLf

    On Error Resume Next
    vbaZugriff = "erlaubt"
    n = ThisWorkbook.VBProject.References.Count
    If Err.Number <> 0 Then vbaZugriff = "nicht erlaubt"
    On Error GoTo 0
    If vbaZugriff = "erlaubt" Then
        t = t & "Verweis MSComctlLib: " & IIf(VerweisVorhanden(), "gesetzt", "nicht gesetzt") & vbLf
    Else
        t = t & "Verweis MSComctlLib: nicht prüfbar (Zugriff auf das VBA-Projektobjektmodell nicht erlaubt)" & vbLf
    End If
    t = t & vbLf & "Weitere Hinweise im Blatt Protokoll (Einträge ""Ablagefeld: "")."
    Protokoll "Info", "Ablagefeld-Diagnose: " & Replace(t, vbLf, " | ")

    If AblageGewuenscht() And AblageRegistriert() Then
        If MsgBox(t & vbLf & vbLf & "Fenster jetzt anzeigen? (Blatt Rechnung wird aktiviert.)", _
                  vbYesNo + vbQuestion, TOOL_NAME) = vbYes Then
            mGeschlossen = False
            mSperre = ""                    ' neuer Versuch (z. B. nach Änderung im Trust Center)
            ThisWorkbook.Worksheets(BLATT_RECHNUNG).Activate
            AblageZeigen
        End If
    Else
        MsgBox t, vbInformation, TOOL_NAME
    End If
End Sub

' Klartext zur Registrierung für Protokoll und Diagnose
Private Function RegistrierungText() As String
    Dim sh As Object, clsid As String, datei As String, bit As String
    #If Win64 Then
        bit = "64-Bit-Excel braucht ein 64-Bit-MSCOMCTL.OCX in C:\Windows\System32"
    #Else
        bit = "32-Bit-Excel braucht MSCOMCTL.OCX in C:\Windows\SysWOW64 (bei 32-Bit-Windows System32)"
    #End If
    On Error Resume Next
    Set sh = CreateObject("WScript.Shell")
    If sh Is Nothing Then RegistrierungText = "Registry nicht lesbar (WScript.Shell nicht verfügbar).": Exit Function
    clsid = sh.RegRead("HKCR\" & ABLAGE_PROGID & "\CLSID\")
    If Len(clsid) = 0 Then
        RegistrierungText = ABLAGE_PROGID & " ist nicht registriert. " & bit & ", registriert mit regsvr32 als Administrator."
        Exit Function
    End If
    datei = sh.RegRead("HKCR\CLSID\" & clsid & "\InprocServer32\")
    If Len(datei) = 0 Then
        RegistrierungText = ABLAGE_PROGID & " (" & clsid & ") hat in dieser Registry-Ansicht keine Datei. " & bit & "."
        Exit Function
    End If
    datei = sh.ExpandEnvironmentStrings(Replace(datei, """", ""))
    If Len(Dir$(datei)) > 0 Then
        RegistrierungText = ABLAGE_PROGID & " registriert, Datei " & datei & " vorhanden."
    Else
        RegistrierungText = ABLAGE_PROGID & " registriert, aber Datei " & datei & " FEHLT."
    End If
End Function

' Grund, warum Office das Steuerelement nicht zulässt (leer = kein Problem bekannt), für modEinrichtung
Public Function AblageSperrGrund() As String
    AblageSperrGrund = mSperre
End Function

' Trust-Center-Einstellung laut Registry (DisableAllActiveX). Fehlt der Wert, gilt
' bei Office 2024 / Microsoft 365 die Sperre trotzdem (Vorgabe von Microsoft).
Public Function ActiveXText() As String
    Dim sh As Object, v As Variant, quelle As String, k As Variant
    On Error Resume Next
    Set sh = CreateObject("WScript.Shell")
    If sh Is Nothing Then ActiveXText = "nicht lesbar": Exit Function
    For Each k In Array("HKCU\Software\Policies\Microsoft\Office\Common\Security\DisableAllActiveX", _
                        "HKCU\Software\Microsoft\Office\Common\Security\DisableAllActiveX")
        Err.Clear
        v = sh.RegRead(CStr(k))
        If Err.Number = 0 Then
            quelle = IIf(InStr(1, k, "Policies", vbTextCompare) > 0, "Gruppenrichtlinie", "Benutzer")
            ActiveXText = "DisableAllActiveX = " & v & " (" & quelle & ")" & IIf(CLng(v) = 1, ", alle gesperrt", "")
            Exit Function
        End If
    Next k
    ActiveXText = "kein Eintrag DisableAllActiveX (bei Office 2024 / Microsoft 365 heißt das: gesperrt)"
End Function

' Fehlertexte von Windows enden oft mit Zeilenumbruch
Private Function EinzeiligerText(ByVal t As String) As String
    EinzeiligerText = Trim$(Replace(Replace(t, vbCr, " "), vbLf, " "))
End Function

' Für clsDateiAblage (Eintrag beim Ablegen)
Public Sub AblageMeldung(ByVal text As String)
    Meldung text
End Sub

' Grund ins Blatt Protokoll (bleibt nach dem Zurücksetzen des VBA-Projekts erhalten)
Private Sub Meldung(ByVal text As String)
    On Error Resume Next
    Debug.Print TOOL_NAME & " Ablagefeld: " & text
    Protokoll "Info", "Ablagefeld: " & text
End Sub

'------------------------------------------------------------------------------
' Hilfen
'------------------------------------------------------------------------------
Private Function AblageGewuenscht() As Boolean
    Select Case UCase$(Trim$(EinstellungOderLeer(ABLAGE_EINSTELLUNG)))
        Case "NEIN", "N", "AUS", "0", "FALSCH": AblageGewuenscht = False
        Case Else: AblageGewuenscht = True
    End Select
End Function

' Ist das ListView-Steuerelement für diese Excel-Bitness registriert und die
' Datei vorhanden? (WScript.Shell läuft im Prozess von Excel und liest daher
' dieselbe Registry-Ansicht: 64-Bit-Excel findet kein 32-Bit-OCX.)
Public Function AblageRegistriert() As Boolean
    Dim sh As Object, clsid As String, datei As String
    On Error GoTo Ende
    Set sh = CreateObject("WScript.Shell")
    clsid = sh.RegRead("HKCR\" & ABLAGE_PROGID & "\CLSID\")
    datei = sh.RegRead("HKCR\CLSID\" & clsid & "\InprocServer32\")
    datei = sh.ExpandEnvironmentStrings(Replace(datei, """", ""))
    If Len(datei) = 0 Then GoTo Ende
    AblageRegistriert = (Len(Dir$(datei)) > 0)
Ende:
End Function
