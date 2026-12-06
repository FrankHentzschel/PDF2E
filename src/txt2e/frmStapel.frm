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
' TXT2E: Stapelfenster (nicht modal) mit allen Rechnungen einer Spool-Datei.
' Logik in modStapel. Alle Steuerelemente entstehen zur Laufzeit, auf der Form
' selbst liegt nichts: Die Liste ist ein ListView (MSCOMCTL.OCX, wie das
' Ablagefenster, späte Bindung, Farben je Zeile); fehlt es, eine ListBox ohne Farben.
' Doppelklick = Ausgewählte laden (ListView: clsStapelListe über modStapelKlasse).
' Nur Zeichen aus Windows-1252: das ListView zeigt andere Unicode-Zeichen als "?".
'
' Ohne VbaSync: Einfügen > UserForm, (Name) = frmStapel, diesen Code einfügen.
'==============================================================================
Option Explicit

Private Const LV_PROGID As String = "MSComctlLib.ListViewCtrl.2"
Private Const BREITE As Single = 720
Private Const HOEHE As Single = 380
Private Const SPALTEN As String = "Nr;RE-Nr;Kd-Nr;Name;Betrag;Geprüft;E-Rechnung;E-Mail;Hinweis"
Private Const SPALTEN_BREITE As String = "28;58;46;190;62;72;72;72;300"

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
Private WithEvents lstListe As MSForms.ListBox
Attribute lstListe.VB_VarHelpID = -1
Private mLv As Object                       ' ListView oder Nothing
Private mKopf As MSForms.Label
Private mZeilen() As Long                   ' Listenposition -> Zeile im Blatt Stapel (Rückfall ListBox)

Private Sub UserForm_Initialize()
    Dim lbl As MSForms.Label, t() As String, b() As String, i As Long, c As Object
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
    Set c = Me.Controls.Add(LV_PROGID, "lvStapel", True)
    If Not c Is Nothing Then
        Set mLv = c.Object
        If mLv Is Nothing Then Set mLv = c
    End If
    Err.Clear
    If Not mLv Is Nothing Then
        c.Left = 8: c.Top = 26: c.Width = BREITE - 24: c.Height = HOEHE - 118
        mLv.View = 3                        ' lvwReport
        mLv.FullRowSelect = True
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
    End If
    On Error GoTo 0
    If mLv Is Nothing Then
        Set lstListe = Me.Controls.Add("Forms.ListBox.1", "lstStapel")
        With lstListe
            .Left = 8: .Top = 26: .Width = BREITE - 24: .Height = HOEHE - 118
            .ColumnCount = UBound(t) + 1
            .ColumnWidths = SPALTEN_BREITE
            .Font.Name = "Segoe UI Symbol"
            .Font.Size = 9
        End With
    End If

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblLegende")
    With lbl
        .Left = 8: .Top = HOEHE - 88: .Width = BREITE - 24: .Height = 14
        .Font.Size = 8
        .ForeColor = RGB(90, 90, 90)
        .Caption = IIf(mLv Is Nothing, "", "Rot = Fehler, Orange = Warnung, Grün = E-Rechnung erzeugt, Grau = zurückgestellt.  ") & _
                   "Doppelklick lädt die Rechnung. Jede Rechnung einzeln prüfen, E-Rechnung erzeugen und E-Mail erstellen."
    End With

    Set btnNaechste = Knopf("btnNaechste", "Nächste Rechnung", 0)
    Set btnLaden = Knopf("btnLaden", "Ausgewählte laden", 1)
    Set btnPruefenEine = Knopf("btnPruefenEine", "Prüfen", 2)
    Set btnZurueck = Knopf("btnZurueck", "Zurückstellen", 3)
    Set btnPruefen = Knopf("btnPruefen", "Alle neu prüfen", 4)
    Set btnSchliessen = Knopf("btnSchliessen", "Schließen", 5)
    btnNaechste.Font.Bold = True

    If Not mLv Is Nothing Then              ' Doppelklick; ohne Verweis MSComctlLib bleibt es bei den Knöpfen
        StapelDoppelklickVerbunden DoppelklickVerbinden()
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

Private Function Knopf(ByVal name As String, ByVal text As String, ByVal nr As Long) As MSForms.CommandButton
    Set Knopf = Me.Controls.Add("Forms.CommandButton.1", name)
    With Knopf
        .Caption = text
        .Left = 8 + nr * 117
        .Top = HOEHE - 66
        .Width = 110
        .Height = 24
        .Font.Size = 9
    End With
End Function

' Liste aus dem Blatt Stapel aufbauen (modStapel)
Public Sub ListeFuellen()
    Dim n As Long, z As Long, w As Variant, zustand As Long, aktuell As Boolean
    Dim li As Object, k As Long, fb As Long, sel As Long, daten() As String
    n = StapelAnzahl()
    mKopf.Caption = StapelKopf()
    If Not mLv Is Nothing Then
        mLv.ListItems.Clear
        For z = 2 To n + 1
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
                li.Selected = True
                li.EnsureVisible
            End If
        Next z
    Else
        lstListe.Clear
        If n = 0 Then Exit Sub
        ReDim daten(0 To n - 1, 0 To 8)
        ReDim mZeilen(0 To n - 1)
        sel = -1
        For z = 2 To n + 1
            w = StapelZeile(z, zustand, aktuell)
            If aktuell Then w(0) = "> " & w(0): sel = z - 2
            If zustand = 2 Then w(5) = "FEHLER"
            For k = 0 To 8
                daten(z - 2, k) = w(k)
            Next k
            mZeilen(z - 2) = z
        Next z
        lstListe.List = daten
        If sel >= 0 Then lstListe.ListIndex = sel
    End If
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

' Zeile im Blatt Stapel der ausgewählten Rechnung (0 = keine Auswahl)
Private Function Auswahl() As Long
    On Error Resume Next
    If Not mLv Is Nothing Then
        If Not mLv.SelectedItem Is Nothing Then Auswahl = CLng(mLv.SelectedItem.Tag)
    ElseIf lstListe.ListIndex >= 0 Then
        Auswahl = mZeilen(lstListe.ListIndex)
    End If
End Function

Private Sub btnNaechste_Click()
    StapelNaechste
End Sub

Private Sub btnLaden_Click()
    StapelZeileLaden Auswahl()
End Sub

' Prüfen der Rechnung im Blatt Rechnung, wie die Schaltfläche dort
Private Sub btnPruefenEine_Click()
    PruefenStarten
End Sub

Private Sub btnZurueck_Click()
    StapelZurueckstellen Auswahl()
End Sub

Private Sub btnPruefen_Click()
    StapelNeuPruefen
End Sub

Private Sub btnSchliessen_Click()
    StapelGeschlossen
End Sub

Private Sub lstListe_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    StapelZeileLaden Auswahl()
End Sub

' X: nur verbergen; "Stapel anzeigen" holt das Fenster zurück
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then                   ' vbFormControlMenu
        Cancel = True
        StapelGeschlossen
    End If
End Sub
