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
'==============================================================================
Option Explicit

Private Const BREITE As Single = 520
Private Const HOEHE As Single = 420
Private WithEvents mOk As MSForms.CommandButton
Attribute mOk.VB_VarHelpID = -1
Private mTitel As MSForms.Label
Private mEinleitung As MSForms.Label
Private mText As MSForms.TextBox

Private Sub UserForm_Initialize()
    Dim farbe As Long
    farbe = RGB(122, 74, 18)        ' Braun der Tabellenköpfe (wie frmInfo)

    Me.Caption = TOOL_NAME & " - Neuerungen"
    Me.BackColor = vbWhite
    Me.Width = BREITE
    Me.Height = HOEHE

    With Me.Controls.Add("Forms.Label.1", "lblBand")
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
    mText.SelStart = 0
    mOk.SetFocus                    ' Enter/Esc schließt, Text bleibt oben
End Sub
