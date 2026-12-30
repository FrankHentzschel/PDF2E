VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmStapel
   Caption         =   "Stapel"
   ClientHeight    =   2000
   ClientLeft      =   90
   ClientTop       =   370
   ClientWidth     =   2600
   OleObjectBlob   =   "frmStapel.frx":0000
   StartUpPosition =   0  'Manuell
End
Attribute VB_Name = "frmStapel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'==============================================================================
' Stapelfenster (nicht modal): alle Rechnungen einer Spool-Datei (TXT2E) oder mehrerer abgelegter Dateien (PDF2E/XL2E).
' Logik in modStapel. Alle Steuerelemente entstehen zur Laufzeit, auf der Form
' selbst liegt nichts: Die Liste ist ein ListView (MSCOMCTL.OCX, wie das
' Ablagefenster, späte Bindung, Farben je Zeile); fehlt es, eine ListBox ohne Farben.
' Klick = Rechnung laden, Doppelklick = Teildatei im Editor anzeigen (ListView:
' clsStapelListe über modStapelKlasse). Zwei Reihen Knöpfe: Auswahl, dann Bearbeitung.
' Nur Zeichen aus Windows-1252: das ListView zeigt andere Unicode-Zeichen als "?".
' Größe mit der Maus änderbar (ab PDF2E 1.60.0 / XL2E 1.52.0 / TXT2E 1.32.0,
' modFenster): Anordnen setzt Liste, Hinweiszeilen und Knöpfe nach der Fenstergröße;
' mindestens so breit wie die Knöpfe und so hoch, dass 5 Listenzeilen zu sehen sind.
' Breiter ziehen verbreitert nur die letzte Spalte (Hinweis).
' Klick auf eine Spaltenüberschrift sortiert (nur ListView, clsStapelListe ->
' modStapel.StapelSpalteKlick); ListeFuellen zeigt die Zeilen in der Reihenfolge von
' modStapel.StapelReihenfolge und markiert die Spalte mit ^ (aufsteigend) bzw. v
' (absteigend), ab PDF2E 1.64.8 / XL2E 1.56.7 / TXT2E 1.36.8.
' Mehrfachauswahl (ab PDF2E 1.65.0 / XL2E 1.57.0 / TXT2E 1.37.0): Strg+Klick und
' Umschalt+Klick markieren mehrere Zeilen (ListView MultiSelect). Ab zwei markierten
' heißen die Knöpfe "Prüfen (n)" und "E-Rechnung erzeugen (n)" und wirken auf diese
' (modStapel.StapelMarkiertePruefen/StapelMarkierteErzeugen). ListeFuellen stellt die
' Markierung aus modStapel wieder her. Die ListBox ohne MSCOMCTL bleibt Einzelauswahl.
'
' Ohne VbaSync: Einfügen > UserForm, (Name) = frmStapel, diesen Code einfügen.
'==============================================================================
Option Explicit

Private Const LV_PROGID As String = "MSComctlLib.ListViewCtrl.2"
Private Const BREITE As Single = 720
Private Const HOEHE As Single = 410
Private Const KNOPF_ABSTAND As Single = 139     ' fünf Knöpfe je Reihe; 'Ausgewählte laden' nur ohne Klick in der Liste (ab 1.61.2 / 1.53.2 / 1.33.2)
Private Const KNOPF_BREITE As Single = 132
Private Const SPALTEN As String = "Nr;RE-Nr;Kd-Nr;Name;Betrag;Geprüft;E-Rechnung;E-Mail;Hinweis"
Private Const SPALTEN_BREITE As String = "28;58;46;190;62;72;72;72;300"
Private Const RAND As Single = 8
Private Const LISTE_OBEN As Single = 26
Private Const MIN_LISTE_H As Single = 112           ' Kopfzeile + 5 Zeilen + Scrollbalken, solange nicht gemessen
Private Const MIN_ZEILEN As Long = 5
Private Const HINWEIS_MIN As Single = 300           ' letzte Spalte nie schmaler (sonst waagrechter Bildlauf)
Private Const BILDLAUF_RESERVE As Single = 22       ' senkrechter Scrollbalken der Liste

Private WithEvents btnNaechste As MSForms.CommandButton
Attribute btnNaechste.VB_VarHelpID = -1
Private WithEvents btnLaden As MSForms.CommandButton
Attribute btnLaden.VB_VarHelpID = -1
Private WithEvents btnPruefenEine As MSForms.CommandButton
Attribute btnPruefenEine.VB_VarHelpID = -1
Private WithEvents btnZurueck As MSForms.CommandButton
Attribute btnZurueck.VB_VarHelpID = -1
Private WithEvents btnPruefen As MSForms.CommandButton
Attribute btnPruefen.VB_VarHelpID = -1
Private WithEvents btnSchliessen As MSForms.CommandButton
Attribute btnSchliessen.VB_VarHelpID = -1
Private WithEvents btnLeeren As MSForms.CommandButton
Attribute btnLeeren.VB_VarHelpID = -1
Private WithEvents btnAnzeigen As MSForms.CommandButton
Attribute btnAnzeigen.VB_VarHelpID = -1
Private WithEvents btnErzeugen As MSForms.CommandButton
Attribute btnErzeugen.VB_VarHelpID = -1
Private WithEvents btnMail As MSForms.CommandButton
Attribute btnMail.VB_VarHelpID = -1
Private WithEvents btnERechnung As MSForms.CommandButton
Attribute btnERechnung.VB_VarHelpID = -1
Private WithEvents lstListe As MSForms.ListBox
Attribute lstListe.VB_VarHelpID = -1
Private mLv As Object                       ' ListView oder Nothing
Private mKopf As MSForms.Label
Private mGrund As MSForms.Label             ' warum Schaltflächen grau sind
Private mZeilen() As Long                   ' Listenposition -> Zeile im Blatt Stapel (Rückfall ListBox)
Private mFuellen As Boolean                 ' True während ListeFuellen (ListBox-Click nicht auswerten)
Private mL As Single, mT As Single, mW As Single, mH As Single  ' letzte Lage (Ziehen am linken/oberen Rand)
Private mAnpassen As Boolean                ' gegen Rekursion in Resize
Private mListeMin As Single                 ' gemessene Mindesthöhe der Liste (0 = noch nicht gemessen)

Private Sub UserForm_Initialize()
    Dim lbl As MSForms.Label, t() As String, b() As String, i As Long, c As Object, grund As String
    Me.Caption = TOOL_NAME & " - Stapel"
    Me.Width = BREITE
    Me.Height = HOEHE
    Me.Left = Application.Left + 40
    Me.Top = Application.Top + 120

    Set mKopf = Me.Controls.Add("Forms.Label.1", "lblKopf")
    With mKopf
        .Left = 8: .Top = 6: .Width = BREITE - 24: .Height = 16
        .Font.Size = 9
        .Font.Bold = True
    End With

    t = Split(SPALTEN, ";")
    b = Split(SPALTEN_BREITE, ";")
    On Error Resume Next
    FensterLog "Stapelfenster: Initialize, ListView anlegen"   ' Spur (Speichermeldung 28.12.2026)
    Set c = Me.Controls.Add(LV_PROGID, "lvStapel", True)
    FensterLog "Stapelfenster: ListView angelegt (" & Err.Number & ")"
    If Not c Is Nothing Then
        Set mLv = c.Object
        If mLv Is Nothing Then Set mLv = c
    End If
    Err.Clear
    If Not mLv Is Nothing Then
        c.Left = 8: c.Top = 26: c.Width = BREITE - 24: c.Height = HOEHE - 164
        mLv.View = 3                        ' lvwReport
        mLv.FullRowSelect = True
        mLv.MultiSelect = True              ' Strg/Umschalt+Klick (ab PDF2E 1.65.0 / XL2E 1.57.0 / TXT2E 1.37.0)
        mLv.GridLines = True
        mLv.HideSelection = False
        mLv.LabelEdit = 1                   ' lvwManual
        mLv.Font.Name = "Segoe UI Symbol"
        mLv.Font.Size = 9
        For i = 0 To UBound(t)
            mLv.ColumnHeaders.Add , , t(i), CSng(b(i))
        Next i
        If Err.Number <> 0 Then Set mLv = Nothing: Me.Controls.Remove "lvStapel"
        Err.Clear
        ' Liste nicht per Tab/Aktivieren fokussieren: bekommt die ListView den Fokus ohne
        ' markierte Zeile, markiert Windows die erste Zeile und meldet sie als Klick, dann
        ' wurde Rechnung 1 geladen (ab PDF2E 1.58.1 / XL2E 1.50.1 / TXT2E 1.30.1)
        If Not mLv Is Nothing Then c.TabStop = False
        Err.Clear
    End If
    On Error GoTo 0
    If mLv Is Nothing Then
        Set lstListe = Me.Controls.Add("Forms.ListBox.1", "lstStapel")
        With lstListe
            .Left = 8: .Top = 26: .Width = BREITE - 24: .Height = HOEHE - 164
            .ColumnCount = UBound(t) + 1
            .ColumnWidths = SPALTEN_BREITE
            .Font.Name = "Segoe UI Symbol"
            .Font.Size = 9
        End With
    End If

    Set mGrund = Me.Controls.Add("Forms.Label.1", "lblGrund")
    With mGrund
        .Left = 8: .Top = HOEHE - 134: .Width = BREITE - 24: .Height = 14
        .Font.Size = 9
        .Font.Bold = True
        .ForeColor = RGB(196, 110, 0)
    End With

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblLegende")
    With lbl
        .Left = 8: .Top = HOEHE - 118: .Width = BREITE - 24: .Height = 14
        .Font.Size = 8
        .ForeColor = RGB(90, 90, 90)
        ' Mit ListView: Sortierhinweis statt "Jede Rechnung einzeln ..." (sonst zu lang für eine Zeile)
        If mLv Is Nothing Then
            .Caption = "Klick lädt die Rechnung, Doppelklick zeigt die Datei. Jede Rechnung einzeln prüfen, erzeugen, mailen."
        Else
            .Caption = "Rot = Fehler, Orange = Warnung, Grün = erzeugt, Grau = zurückgestellt.  " & _
                       "Klick lädt, Doppelklick zeigt die Datei, Strg/Umschalt+Klick markiert mehrere, Überschrift sortiert."
        End If
    End With

    ' Reihe 1: Rechnung wählen; Reihe 2: Rechnung bearbeiten (wie die Schaltflächen im Blatt)
    Set btnNaechste = Knopf("btnNaechste", "Nächste Rechnung", 0, 0)
    Set btnAnzeigen = Knopf("btnAnzeigen", "Datei anzeigen", 1, 0)
    Set btnZurueck = Knopf("btnZurueck", "Zurückstellen", 2, 0)
    Set btnLeeren = Knopf("btnLeeren", "Stapel leeren", 3, 0)
    Set btnSchliessen = Knopf("btnSchliessen", "Schließen", 4, 0)
    ' Klick in der Liste lädt die Rechnung (Frank 16.12.2026: Schaltfläche entfällt). Nur wenn
    ' die Liste keine Klicks meldet (Verbindung fehlgeschlagen), erscheint sie als sechste
    Set btnLaden = Knopf("btnLaden", "Ausgewählte laden", 5, 0)
    btnLaden.Visible = False
    Set btnPruefen = Knopf("btnPruefen", "Alle neu prüfen", 0, 1)
    Set btnPruefenEine = Knopf("btnPruefenEine", "Prüfen", 1, 1)
    Set btnErzeugen = Knopf("btnErzeugen", "E-Rechnung erzeugen", 2, 1)
    Set btnERechnung = Knopf("btnERechnung", "E-Rechnung anzeigen", 3, 1)
    Set btnMail = Knopf("btnMail", "E-Mail erstellen", 4, 1)
    btnNaechste.Font.Bold = True

    If Not mLv Is Nothing Then              ' Doppelklick; ohne Verweis MSComctlLib bleibt es bei den Knöpfen
        FensterLog "Stapelfenster: Ereignisse verbinden"
        grund = DoppelklickVerbinden()
        FensterLog "Stapelfenster: Ereignisse verbunden (" & IIf(Len(grund) = 0, "ok", grund) & ")"
        StapelDoppelklickVerbunden grund
        If Len(grund) > 0 Then              ' ohne Ereignisse auch kein Sortieren per Überschrift
            btnLaden.Visible = True
            lbl.Caption = Replace(lbl.Caption, ", Überschrift sortiert.", ".")
        End If
    End If
    FensterRahmen Me                        ' ziehbarer Rand (modFenster)
    Anordnen
    FensterLog "Stapelfenster: Initialize fertig"
End Sub

' Rand gezogen: Mindestgröße einhalten, Inhalt neu anordnen
Private Sub UserForm_Resize()
    If mAnpassen Then Exit Sub
    If FensterBeendet() Then Exit Sub       ' Mappe wird geschlossen: nichts mehr ändern
    mAnpassen = True
    On Error Resume Next
    FensterMindestgroesse Me, MinInnenBreite(), MinInnenHoehe(), mL, mT, mW, mH
    Anordnen
    mAnpassen = False
End Sub

' Alle Knöpfe nebeneinander sichtbar
Private Function MinInnenBreite() As Single
    Dim n As Long
    n = 4                                   ' fünf Knöpfe je Reihe
    If Not btnLaden Is Nothing Then
        If btnLaden.Visible Then n = 5      ' Ersatzknopf 'Ausgewählte laden' sichtbar
    End If
    MinInnenBreite = 2 * RAND + n * KNOPF_ABSTAND + KNOPF_BREITE
End Function

' Liste mit 5 Zeilen, Hinweiszeilen, zwei Knopfreihen
Private Function MinInnenHoehe() As Single
    MinInnenHoehe = LISTE_OBEN + IIf(mListeMin > 0, mListeMin, MIN_LISTE_H) + UnterhalbListe()
End Function

' Höhe unter der Liste: Abstand 4, Grund 16, Legende 22, Knopfreihen 30 + 24, Rand
Private Function UnterhalbListe() As Single
    UnterhalbListe = 4 + 16 + 22 + 30 + 24 + RAND
End Function

' Liste, Hinweiszeilen und Knöpfe nach der Innengröße des Fensters setzen
Private Sub Anordnen()
    Dim b As Single, lh As Single, r1 As Single, c As Object
    On Error Resume Next
    b = Me.InsideWidth - 2 * RAND
    lh = Me.InsideHeight - LISTE_OBEN - UnterhalbListe()
    If b < 100 Then b = 100
    If lh < 30 Then lh = 30
    mKopf.Width = b
    If mLv Is Nothing Then
        lstListe.Width = b
        lstListe.Height = lh
    Else
        Set c = Me.Controls("lvStapel")
        c.Width = b
        c.Height = lh
    End If
    mGrund.Top = LISTE_OBEN + lh + 4
    mGrund.Width = b
    Me.Controls("lblLegende").Top = mGrund.Top + 16
    Me.Controls("lblLegende").Width = b
    r1 = mGrund.Top + 16 + 22
    For Each c In Me.Controls
        If Left$(c.Name, 3) = "btn" Then c.Top = r1 + Val(c.Tag) * 30
    Next c
    LetzteSpalte b
End Sub

' Letzte Spalte (Hinweis) füllt die Breite der Liste, mindestens HINWEIS_MIN
Private Sub LetzteSpalte(ByVal listenBreite As Single)
    Dim summe As Single, i As Long, n As Long, b() As String, w As Single
    On Error Resume Next
    If Not mLv Is Nothing Then
        n = mLv.ColumnHeaders.Count
        If n < 2 Then Exit Sub
        For i = 1 To n - 1
            summe = summe + mLv.ColumnHeaders(i).Width
        Next i
        w = listenBreite - summe - BILDLAUF_RESERVE
        If w < HINWEIS_MIN Then w = HINWEIS_MIN
        mLv.ColumnHeaders(n).Width = w
    ElseIf Not lstListe Is Nothing Then
        b = Split(SPALTEN_BREITE, ";")
        For i = 0 To UBound(b) - 1
            summe = summe + CSng(b(i))
        Next i
        w = listenBreite - summe - BILDLAUF_RESERVE
        If w < HINWEIS_MIN Then w = HINWEIS_MIN
        b(UBound(b)) = CStr(CLng(w))
        lstListe.ColumnWidths = Join(b, ";")
    End If
End Sub

' "" = verbunden, sonst Grund (fürs Protokoll)
Private Function DoppelklickVerbinden() As String
    Dim v As Variant
    On Error Resume Next
    v = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!StapelKlasseVerbinden", Me.Controls("lvStapel"))
    If Err.Number <> 0 Then
        DoppelklickVerbinden = "Fehler " & Err.Number & ": " & Err.Description & _
                               " (Verweis 'Microsoft Windows Common Controls 6.0 (SP6)' gesetzt?)"
    ElseIf VarType(v) = vbBoolean Then
        If Not v Then DoppelklickVerbinden = "nicht verbunden"
    Else
        DoppelklickVerbinden = CStr(v)
    End If
End Function

Private Sub UserForm_Terminate()
    On Error Resume Next
    Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!StapelKlasseTrennen"
End Sub

Private Function Knopf(ByVal name As String, ByVal text As String, ByVal nr As Long, ByVal reihe As Long) As MSForms.CommandButton
    Set Knopf = Me.Controls.Add("Forms.CommandButton.1", name)
    With Knopf
        .Caption = text
        .Left = 8 + nr * KNOPF_ABSTAND
        .Top = HOEHE - 96 + reihe * 30
        .Tag = CStr(reihe)                  ' Reihe für Anordnen
        .Width = KNOPF_BREITE
        .Height = 24
        .Font.Size = 9
    End With
End Function

' Liste aus dem Blatt Stapel aufbauen (modStapel)
Public Sub ListeFuellen()
    Dim n As Long, z As Long, w As Variant, zustand As Long, aktuell As Boolean
    Dim li As Object, k As Long, fb As Long, sel As Long, daten() As String, geladen As Object
    Dim r As Variant, i As Long, mehrere As Boolean, soll As Boolean, markeTag As String, marke As Object
    n = StapelAnzahl()
    mKopf.Caption = StapelKopf()
    r = StapelReihenfolge()                 ' angezeigte Reihenfolge (Sortierung per Spaltenüberschrift)
    If Not mLv Is Nothing Then
        UeberschriftenSetzen
        ' Ausgangspunkt für Umschalt+Klick merken: nach Clear steht er auf keiner Zeile,
        ' dann markierte Umschalt+Klick ab Zeile 1 (ab PDF2E 1.65.1 / XL2E 1.57.1 / TXT2E 1.37.1)
        On Error Resume Next
        i = ListViewMarke(mLv)
        If i >= 0 And i < mLv.ListItems.Count Then markeTag = CStr(mLv.ListItems(i + 1).Tag)
        On Error GoTo 0
        mLv.ListItems.Clear
        For i = 0 To n - 1
            z = r(i)
            w = StapelZeile(z, zustand, aktuell)
            If aktuell Then w(0) = "> " & w(0)
            Set li = mLv.ListItems.Add(, , w(0))
            li.Tag = CStr(z)
            For k = 1 To 8
                li.SubItems(k) = w(k)
            Next k
            fb = Farbe(zustand)
            li.ForeColor = fb
            For k = 1 To 8
                li.ListSubItems(k).ForeColor = fb
            Next k
            If aktuell Then
                li.Bold = True
                For k = 1 To 8
                    li.ListSubItems(k).Bold = True
                Next k
                li.EnsureVisible
                Set geladen = li
            End If
        Next i
        ' Markiert (grau hinterlegt) ist immer die geladene Rechnung, wie ">" und Fettschrift.
        ' "Keine Markierung" (1.56.6 bis 1.60.0) ging nicht: nach dem Neuaufbau markiert die
        ' ListView von sich aus die erste Zeile, und Set SelectedItem = Nothing wirkt nicht.
        ' Die Liste hat nach einem Klick keinen Fokus mehr (FokusAufKnopf), daher ist die
        ' Markierung hellgrau statt blau (ab PDF2E 1.60.1 / XL2E 1.52.1 / TXT2E 1.32.1).
        ' Mehrfachauswahl (ab PDF2E 1.65.0 / XL2E 1.57.0 / TXT2E 1.37.0): dann sind die mit
        ' Strg/Umschalt markierten Zeilen markiert. Jede Zeile wird ausdrücklich gesetzt,
        ' weil die ListView nach dem Neuaufbau von sich aus die erste Zeile markiert.
        On Error Resume Next
        mehrere = (StapelMarkiertAnzahl() >= 2)
        For Each li In mLv.ListItems
            If mehrere Then
                soll = StapelIstMarkiert(CLng(li.Tag))
            Else
                soll = (li Is geladen)
            End If
            If li.Selected <> soll Then li.Selected = soll
        Next li
        If Not mehrere And Not geladen Is Nothing Then Set mLv.SelectedItem = geladen
        ' Ausgangspunkt für Umschalt+Klick: die geladene Rechnung; bei Mehrfachauswahl
        ' (Neuaufbau nach Prüfen oder Sortieren) die Zeile, die es vorher war
        If mehrere Or geladen Is Nothing Then
            For Each li In mLv.ListItems
                If CStr(li.Tag) = markeTag And Len(markeTag) > 0 Then Set marke = li: Exit For
            Next li
        End If
        If marke Is Nothing And Not mehrere Then Set marke = geladen
        If marke Is Nothing And mehrere Then
            For Each li In mLv.ListItems
                If li.Selected Then Set marke = li: Exit For
            Next li
        End If
        If Not marke Is Nothing Then ListViewMarkeSetzen mLv, marke.Index - 1
        On Error GoTo 0
    Else
        lstListe.Clear
        If n = 0 Then KnoepfeSetzen: Exit Sub
        ReDim daten(0 To n - 1, 0 To 8)
        ReDim mZeilen(0 To n - 1)
        sel = -1
        For i = 0 To n - 1
            z = r(i)
            w = StapelZeile(z, zustand, aktuell)
            If aktuell Then w(0) = "> " & w(0): sel = i
            If zustand = 2 Then w(5) = "FEHLER"
            For k = 0 To 8
                daten(i, k) = w(k)
            Next k
            mZeilen(i) = z
        Next i
        mFuellen = True
        lstListe.List = daten
        If sel >= 0 Then lstListe.ListIndex = sel
        mFuellen = False
    End If
    KnoepfeSetzen
    MindesthoeheMessen
End Sub

' Spaltenüberschriften mit Sortiermarke: ^ aufsteigend, v absteigend. Ohne Marke
' (Standard) = Nr aufsteigend, also die Reihenfolge im Stapel. Nur Zeichen aus
' Windows-1252 (Pfeile zeigt das ListView als "?").
Private Sub UeberschriftenSetzen()
    Dim t() As String, i As Long, sp As Long, ab As Boolean, s As String
    On Error Resume Next
    t = Split(SPALTEN, ";")
    sp = StapelSortierung(ab)
    For i = 0 To UBound(t)
        s = t(i)
        If i = sp And (sp > 0 Or ab) Then s = s & IIf(ab, " v", " ^")
        If mLv.ColumnHeaders(i + 1).Text <> s Then mLv.ColumnHeaders(i + 1).Text = s
    Next i
End Sub

' Mindesthöhe der Liste aus der echten Zeilenhöhe (modFenster.ListViewHoehe); ist
' das Fenster niedriger, gleich vergrößern (ab PDF2E 1.60.3 / XL2E 1.52.3 / TXT2E 1.32.3)
Private Sub MindesthoeheMessen()
    Dim pt As Single
    On Error Resume Next
    If mLv Is Nothing Then Exit Sub
    If Not ListViewHoehe(mLv, MIN_ZEILEN, pt) Then Exit Sub
    If Abs(pt - mListeMin) < 0.5 Then Exit Sub
    mListeMin = pt
    If Not Me.Visible Then Exit Sub
    If Me.InsideHeight < MinInnenHoehe() - 0.5 Then UserForm_Resize
End Sub

' Schaltflächen ohne sinnvolle Funktion grau (ab PDF2E 1.54.0 / XL2E 1.46.0 /
' TXT2E 1.26.0, Regeln in modStapel.StapelKnoepfe)
Private Sub KnoepfeSetzen()
    Dim p As Boolean, e As Boolean, a As Boolean, m As Boolean, g As String, nm As Long
    On Error Resume Next
    ' Während der Stapelprüfung alle Knöpfe grau, nur Verschieben und Größe ändern
    ' (ab PDF2E 1.64.16 / XL2E 1.56.15 / TXT2E 1.36.16)
    If StapelPruefungLaeuft() Then
        KnoepfeAus
        mGrund.Caption = StapelLaufText()   ' Prüfung bzw. Erzeugen markierter Rechnungen
        mGrund.ForeColor = RGB(90, 90, 90)
        Exit Sub
    End If
    btnNaechste.Enabled = True
    btnLaden.Enabled = True
    btnAnzeigen.Enabled = True
    btnPruefen.Enabled = True
    btnSchliessen.Enabled = True
    StapelKnoepfe Auswahl(), p, e, a, m, g
    btnPruefenEine.Enabled = p
    btnErzeugen.Enabled = e
    btnERechnung.Enabled = a
    btnMail.Enabled = m
    btnLeeren.Enabled = (StapelAnzahl() > 0)
    btnZurueck.Enabled = StapelZurueckstellbar(Auswahl())   ' grau bei erledigten (ab 1.61.1 / 1.53.1 / 1.33.1)
    ' Mehrfachauswahl: Prüfen und Erzeugen gelten für die markierten Rechnungen
    nm = StapelMarkiertAnzahl()
    If nm >= 2 Then
        btnPruefenEine.Caption = "Prüfen (" & nm & ")"
        btnErzeugen.Caption = "E-Rechnung erzeugen (" & nm & ")"
        btnPruefenEine.Enabled = True
        btnErzeugen.Enabled = True
        mGrund.Caption = nm & " Rechnungen markiert: 'Prüfen' und 'E-Rechnung erzeugen' gelten für diese. Ein einfacher Klick hebt die Markierung auf."
        mGrund.ForeColor = RGB(0, 84, 147)
        Exit Sub
    End If
    btnPruefenEine.Caption = "Prüfen"
    btnErzeugen.Caption = "E-Rechnung erzeugen"
    mGrund.Caption = g
    ' Fehler rot, sonst Hinweis in Orange (ab PDF2E 1.56.6 / XL2E 1.48.6 / TXT2E 1.28.8)
    If InStr(1, g, "Fehler", vbTextCompare) > 0 Or InStr(1, g, "fehlt", vbTextCompare) > 0 Then
        mGrund.ForeColor = RGB(192, 0, 0)
    ElseIf Len(g) > 0 Then
        mGrund.ForeColor = RGB(196, 110, 0)
    End If
End Sub

' Alle Knöpfe grau (Stapelprüfung läuft)
Private Sub KnoepfeAus()
    Dim c As Object
    On Error Resume Next
    For Each c In Me.Controls
        If TypeName(c) = "CommandButton" Then c.Enabled = False
    Next c
End Sub

Private Function Farbe(ByVal zustand As Long) As Long
    Select Case zustand
        Case 1: Farbe = RGB(196, 110, 0)        ' Warnung
        Case 2: Farbe = RGB(192, 0, 0)          ' Fehler
        Case 3: Farbe = RGB(0, 128, 0)          ' erledigt
        Case 4: Farbe = RGB(130, 130, 130)      ' zurückgestellt
        Case Else: Farbe = RGB(0, 0, 0)
    End Select
End Function

' Zeile im Blatt Stapel der ausgewählten Rechnung (0 = keine Auswahl). Bei
' Mehrfachauswahl die zuletzt angeklickte, wenn sie markiert ist, sonst die erste markierte.
Private Function Auswahl() As Long
    Dim li As Object
    On Error Resume Next
    If Not mLv Is Nothing Then
        If Not mLv.SelectedItem Is Nothing Then
            If mLv.SelectedItem.Selected Then Auswahl = CLng(mLv.SelectedItem.Tag)
        End If
        If Auswahl = 0 Then
            For Each li In mLv.ListItems
                If li.Selected Then Auswahl = CLng(li.Tag): Exit For
            Next li
        End If
    ElseIf lstListe.ListIndex >= 0 Then
        Auswahl = mZeilen(lstListe.ListIndex)
    End If
End Function

' Markierte Zeilen (Blatt Stapel) als ";2;5;", n = Anzahl (modStapel nach einem Klick
' und vor Prüfen/Erzeugen). ListBox: die gewählte Zeile.
Public Function MarkierteListe(ByRef n As Long) As String
    Dim li As Object, s As String
    On Error Resume Next
    n = 0
    s = ";"
    If Not mLv Is Nothing Then
        For Each li In mLv.ListItems
            If li.Selected Then
                n = n + 1
                s = s & CLng(li.Tag) & ";"
            End If
        Next li
    ElseIf lstListe.ListIndex >= 0 Then
        n = 1
        s = s & mZeilen(lstListe.ListIndex) & ";"
    End If
    If n = 0 Then s = ""
    MarkierteListe = s
End Function

' Markierung geändert (Strg/Umschalt+Klick): nur Knöpfe und Hinweis nachführen
Public Sub AuswahlGeaendert()
    KnoepfeSetzen
End Sub

' Vor Prüfen/Erzeugen die Markierung so übernehmen, wie sie gerade zu sehen ist
' (auch per Tastatur markiert). Rückgabe: Anzahl markierter Zeilen
Private Function MarkierungUebernehmen() As Long
    Dim n As Long, s As String
    s = MarkierteListe(n)
    StapelMarkierungSetzen s, n
    MarkierungUebernehmen = n
End Function

Private Sub btnNaechste_Click()
    On Error GoTo Fehler
    StapelNaechste
    Exit Sub
Fehler:
    EreignisFehler "Nächste Rechnung"
End Sub

' Fokus von der Liste auf "Nächste Rechnung" (nach einem Klick in die Liste, modStapel).
' Sonst gibt Windows beim nächsten Aktivieren des Fensters der Liste den Fokus zurück,
' markiert ohne Auswahl die erste Zeile und meldet das als Klick (ab PDF2E 1.58.1 /
' XL2E 1.50.1 / TXT2E 1.30.1).
Public Sub FokusAufKnopf()
    On Error Resume Next
    If mLv Is Nothing Then Exit Sub
    If Not Me.Visible Then Exit Sub
    btnNaechste.SetFocus
End Sub

' Maustaste auf einer Schaltfläche: hat das Aktivieren des Fensters eben die erste
' Zeile "angeklickt", diesen Klick verwerfen und die Markierung zurücksetzen,
' damit Prüfen usw. für die geladene Rechnung gilt (ab PDF2E 1.58.1 / XL2E 1.50.1 /
' TXT2E 1.30.1)
Private Sub FokusKlickVerwerfen()
    On Error Resume Next
    If mLv Is Nothing Then Exit Sub
    If StapelKlickVerwerfen() Then ListeFuellen   ' Markierung wieder auf die geladene
End Sub

Private Sub btnLaden_Click()
    On Error GoTo Fehler
    StapelZeileLaden Auswahl()
    Exit Sub
Fehler:
    EreignisFehler "Ausgewählte laden"
End Sub

' Prüfen der Rechnung im Blatt Rechnung, wie die Schaltfläche dort
Private Sub btnPruefenEine_Click()
    On Error GoTo Fehler
    If MarkierungUebernehmen() >= 2 Then   ' mehrere markiert (ab PDF2E 1.65.0 / XL2E 1.57.0 / TXT2E 1.37.0)
        StapelMarkiertePruefen
        Exit Sub
    End If
    PruefenStarten
    Exit Sub
Fehler:
    EreignisFehler "Prüfen"
End Sub

Private Sub btnZurueck_Click()
    On Error GoTo Fehler
    StapelZurueckstellen Auswahl()
    Exit Sub
Fehler:
    EreignisFehler "Zurückstellen"
End Sub

Private Sub btnPruefen_Click()
    On Error GoTo Fehler
    StapelNeuPruefen
    Exit Sub
Fehler:
    EreignisFehler "Stapel prüfen"
End Sub

Private Sub btnLeeren_Click()
    On Error GoTo Fehler
    StapelLeerenKnopf
    Exit Sub
Fehler:
    EreignisFehler "Stapel leeren"
End Sub

Private Sub btnLeeren_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    FokusKlickVerwerfen
End Sub

Private Sub btnSchliessen_Click()
    On Error GoTo Fehler
    StapelGeschlossen
    Exit Sub
Fehler:
    EreignisFehler "Schließen"
End Sub

Private Sub lstListe_Click()
    On Error GoTo Fehler
    If Not mFuellen Then StapelKlick Auswahl()
    Exit Sub
Fehler:
    EreignisFehler "Auswahl in der Liste"
End Sub

Private Sub lstListe_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    On Error GoTo Fehler
    StapelDoppelklick Auswahl()
    Exit Sub
Fehler:
    EreignisFehler "Auswahl in der Liste"
End Sub

Private Sub btnAnzeigen_Click()
    On Error GoTo Fehler
    StapelDateiAnzeigen Auswahl()
    Exit Sub
Fehler:
    EreignisFehler "Datei anzeigen"
End Sub

Private Sub btnErzeugen_Click()
    On Error GoTo Fehler
    If MarkierungUebernehmen() >= 2 Then   ' mehrere markiert: Serie mit Rückfrage und Übersicht
        StapelMarkierteErzeugen
        Exit Sub
    End If
    ZugferdErzeugen
    Exit Sub
Fehler:
    EreignisFehler "E-Rechnung erzeugen"
End Sub

Private Sub btnERechnung_Click()
    On Error GoTo Fehler
    StapelERechnungAnzeigen Auswahl()
    Exit Sub
Fehler:
    EreignisFehler "E-Rechnung anzeigen"
End Sub

Private Sub btnMail_Click()
    On Error GoTo Fehler
    EMailErstellen
    Exit Sub
Fehler:
    EreignisFehler "E-Mail erstellen"
End Sub

' Schaltflächen: Maustaste gedrückt (siehe FokusKlickVerwerfen)
Private Sub btnNaechste_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    FokusKlickVerwerfen
End Sub

Private Sub btnLaden_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    FokusKlickVerwerfen
End Sub

Private Sub btnAnzeigen_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    FokusKlickVerwerfen
End Sub

Private Sub btnZurueck_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    FokusKlickVerwerfen
End Sub

Private Sub btnSchliessen_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    FokusKlickVerwerfen
End Sub

Private Sub btnPruefen_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    FokusKlickVerwerfen
End Sub

Private Sub btnPruefenEine_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    FokusKlickVerwerfen
End Sub

Private Sub btnErzeugen_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    FokusKlickVerwerfen
End Sub

Private Sub btnERechnung_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    FokusKlickVerwerfen
End Sub

Private Sub btnMail_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    FokusKlickVerwerfen
End Sub

' X: nur verbergen; "Stapel anzeigen" holt das Fenster zurück
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    On Error Resume Next
    If CloseMode = 0 Then                   ' vbFormControlMenu
        Cancel = True
        If StapelPruefungLaeuft() Then Beep: Exit Sub   ' während der Prüfung offen lassen
        StapelGeschlossen
    End If
End Sub
