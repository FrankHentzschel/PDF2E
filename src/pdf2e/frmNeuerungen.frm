VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmNeuerungen 
   Caption         =   "Neuerungen"
   ClientHeight    =   3040
   ClientLeft      =   90
   ClientTop       =   370
   ClientWidth     =   3810
   OleObjectBlob   =   "frmNeuerungen.frx":0000
   StartUpPosition =   1  'Fenstermitte
End
Attribute VB_Name = "frmNeuerungen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'==============================================================================
' Fenster "Neuerungen nach einem Update" (modNeuerungen.NeuerungenZeigen)
'
' Alle Bedienelemente werden zur Laufzeit erzeugt (wie frmInfo): Farbband,
' Überschrift, Einleitung, scrollbares Textfeld (nur lesen) und OK.
'
' Größe änderbar (ab PDF2E 1.64.9 / XL2E 1.56.8 / TXT2E 1.36.9, Frank 28.12.2026):
' An Rand oder Ecke ziehen macht das Fenster größer. Das Textfeld wächst mit,
' OK bleibt unten rechts, Band, Überschrift und Einleitung werden breiter.
' Die bisherige Größe ist Standard- und Mindestgröße. Rand per modFenster.
' FensterRandEin (nur Rand, kein Merken: das Fenster kommt immer in Standardgröße).
'==============================================================================
Option Explicit

Private Const BREITE As Single = 520
Private Const HOEHE As Single = 420
Private WithEvents mOk As MSForms.CommandButton
Attribute mOk.VB_VarHelpID = -1
Private mBand As MSForms.Label
Private mTitel As MSForms.Label
Private mEinleitung As MSForms.Label
Private mText As MSForms.TextBox
Private mRechts As Single               ' Abstand Textfeld/Überschrift zum rechten Innenrand
Private mUnten As Single                ' Abstand Textfeld zum unteren Innenrand
Private mOkRechts As Single             ' OK: Abstand linke Kante zum rechten Innenrand
Private mOkUnten As Single              ' OK: Abstand Oberkante zum unteren Innenrand
Private mMinB As Single, mMinH As Single    ' Mindestgröße innen (= Standardgröße)
Private mL As Single, mT As Single, mW As Single, mH As Single  ' letzte Lage (Ziehen links/oben)
Private mBereit As Boolean              ' Rand an und Mindestgröße bekannt
Private mAnpassen As Boolean            ' gegen Rekursion in Resize

Private Sub UserForm_Initialize()
    Dim farbe As Long
    farbe = RGB(122, 74, 18)        ' Braun der Tabellenköpfe (wie frmInfo)

    Me.Caption = TOOL_NAME & " - Neuerungen"
    Me.BackColor = vbWhite
    Me.Width = BREITE
    Me.Height = HOEHE

    Set mBand = Me.Controls.Add("Forms.Label.1", "lblBand")
    With mBand
        .Left = 0: .Top = 0: .Width = BREITE: .Height = 8
        .BackStyle = fmBackStyleOpaque
        .BackColor = farbe
        .Caption = ""
    End With

    Set mTitel = Me.Controls.Add("Forms.Label.1", "lblTitel")
    With mTitel
        .Left = 20: .Top = 18: .Width = BREITE - 50: .Height = 30
        .BackStyle = fmBackStyleTransparent
        .Font.name = "Segoe UI": .Font.Size = 16: .Font.Bold = True
        .ForeColor = farbe
    End With

    Set mEinleitung = Me.Controls.Add("Forms.Label.1", "lblEinleitung")
    With mEinleitung
        .Left = 20: .Top = 52: .Width = BREITE - 50: .Height = 18
        .BackStyle = fmBackStyleTransparent
        .Font.name = "Segoe UI": .Font.Size = 9
        .ForeColor = RGB(64, 64, 64)
        .WordWrap = True
    End With

    Set mText = Me.Controls.Add("Forms.TextBox.1", "txtNeuerungen")
    With mText
        .Left = 20: .Top = 76: .Width = BREITE - 50: .Height = HOEHE - 76 - 80
        .MultiLine = True
        .WordWrap = True
        .ScrollBars = fmScrollBarsVertical
        .Locked = True
        .Font.name = "Segoe UI": .Font.Size = 10
        .BackColor = RGB(250, 248, 244)
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(200, 190, 175)
    End With

    Set mOk = Me.Controls.Add("Forms.CommandButton.1", "cmdOk")
    With mOk
        .Caption = "OK"
        .Left = BREITE - 120: .Top = HOEHE - 66: .Width = 90: .Height = 26
        .Default = True: .Cancel = True
    End With

    ' Abstände zum Innenrand wie in der Standardgröße; beim Vergrößern bleiben sie gleich
    mRechts = Me.InsideWidth - (mText.Left + mText.Width)
    mUnten = Me.InsideHeight - (mText.Top + mText.Height)
    mOkRechts = Me.InsideWidth - mOk.Left
    mOkUnten = Me.InsideHeight - mOk.Top
    If mRechts < 4 Then mRechts = 4
    If mUnten < mOkUnten + 4 Then mUnten = mOkUnten + 4
End Sub

' Modal anzeigen; der Text steht oben (nicht am Ende gescrollt)
Public Sub Anzeigen(ByVal titel As String, ByVal einleitung As String, ByVal text As String)
    mTitel.Caption = titel
    mEinleitung.Caption = einleitung
    mText.text = text
    mText.SelStart = 0
    Me.Show vbModal
End Sub

Private Sub mOk_Click()
    Unload Me
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    If Not mBereit Then
        ' Rand zum Ziehen einschalten (Fenster muss dafür sichtbar sein). Der Rand
        ' nimmt innen etwas Platz weg: danach neu anordnen, Standardgröße = Mindestgröße
        If FensterRandEin(Me) Then
            Anordnen
            mMinB = Me.InsideWidth
            mMinH = Me.InsideHeight
            mL = Me.Left: mT = Me.Top: mW = Me.Width: mH = Me.Height
            mBereit = True
        End If
    End If
    mText.SelStart = 0
    mOk.SetFocus                    ' Enter/Esc schließt, Text bleibt oben
End Sub

' Rand oder Ecke gezogen: nicht kleiner als die Standardgröße, Inhalt anpassen
Private Sub UserForm_Resize()
    If Not mBereit Or mAnpassen Then Exit Sub
    If FensterBeendet() Then Exit Sub
    mAnpassen = True
    On Error Resume Next
    FensterMindestgroesse Me, mMinB, mMinH, mL, mT, mW, mH
    Anordnen
    mAnpassen = False
End Sub

' Textfeld füllt den Platz, OK bleibt unten rechts, Kopf wird breiter
Private Sub Anordnen()
    Dim b As Single, h As Single
    On Error Resume Next
    b = Me.InsideWidth
    h = Me.InsideHeight
    If b < 100 Or h < 100 Then Exit Sub     ' minimiert oder noch nicht aufgebaut
    mBand.Width = b
    mTitel.Width = b - mTitel.Left - mRechts
    mEinleitung.Width = b - mEinleitung.Left - mRechts
    mText.Width = b - mText.Left - mRechts
    mText.Height = h - mText.Top - mUnten
    mOk.Left = b - mOkRechts
    mOk.Top = h - mOkUnten
End Sub
