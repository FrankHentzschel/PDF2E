VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAblage 
   Caption         =   "PDF ablegen"
   ClientHeight    =   2000
   ClientLeft      =   90
   ClientTop       =   370
   ClientWidth     =   2600
   OleObjectBlob   =   "frmAblage.frx":0000
   StartUpPosition =   0  'Manuell
End
Attribute VB_Name = "frmAblage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'==============================================================================
' PDF2E/XL2E: schwebendes Fenster für das Ablagefeld (modAblage). Das ListView-
' Steuerelement wird zur Laufzeit angelegt; auf der Form selbst liegt nichts,
' damit sie auch ohne MSCOMCTL.OCX geladen und kompiliert werden kann.
'
' Ohne VbaSync: Einfügen > UserForm, (Name) = frmAblage, diesen Code einfügen.
' Größe mit der Maus änderbar (ab PDF2E 1.60.0 / XL2E 1.52.0 / TXT2E 1.32.0,
' modFenster): Resize passt die Ablagefläche an und hält die Mindestgröße ein.
'==============================================================================
Option Explicit

Private Const MIN_INNEN_B As Single = 90            ' Mindestgröße der Ablagefläche (Punkte)
Private Const MIN_INNEN_H As Single = 50
Private mL As Single, mT As Single, mW As Single, mH As Single  ' letzte Lage (Ziehen am linken/oberen Rand)
Private mAnpassen As Boolean                        ' gegen Rekursion in Resize

' Rand gezogen: Mindestgröße, Ablagefläche füllt das Fenster
Private Sub UserForm_Resize()
    Dim c As Object
    If mAnpassen Then Exit Sub
    If FensterBeendet() Then Exit Sub       ' Mappe wird geschlossen: nichts mehr ändern
    mAnpassen = True
    On Error Resume Next
    FensterMindestgroesse Me, MIN_INNEN_B, MIN_INNEN_H, mL, mT, mW, mH
    Set c = Me.Controls("lvAblage")
    If Not c Is Nothing Then
        c.Left = 0
        c.Top = 0
        c.Width = Me.InsideWidth
        c.Height = Me.InsideHeight
    End If
    mAnpassen = False
End Sub

' X: nur verbergen, bis die Mappe neu geöffnet wird (modAblage.AblageGeschlossen)
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    On Error Resume Next
    If CloseMode = 0 Then                   ' vbFormControlMenu
        Cancel = True
        AblageGeschlossen
    End If
End Sub
