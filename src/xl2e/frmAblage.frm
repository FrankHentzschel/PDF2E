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
'==============================================================================
Option Explicit

' X: nur verbergen, bis die Mappe neu geöffnet wird (modAblage.AblageGeschlossen)
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then                   ' vbFormControlMenu
        Cancel = True
        AblageGeschlossen
    End If
End Sub
