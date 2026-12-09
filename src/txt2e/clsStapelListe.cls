VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsStapelListe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' TXT2E: Doppelklick in der Liste des Stapelfensters (ListView aus MSCOMCTL.OCX)
' = "Ausgewählte laden". Braucht den Verweis "Microsoft Windows Common Controls
' 6.0 (SP6)" wie clsDateiAblage. Wird nur über modStapelKlasse (Application.Run)
' erzeugt, damit frmStapel auch ohne Verweis kompiliert (Rückfall ListBox).
'==============================================================================
Option Explicit

Private WithEvents mListe As MSComctlLib.ListView
Attribute mListe.VB_VarHelpID = -1

' Wie clsDateiAblage: je nach Container liefert Excel das Steuerelement selbst
' oder seine Hülle; probiert werden .Object und das Objekt selbst.
Public Function Verbinden(ByVal c As Object) As Boolean
    Dim inner As Object
    On Error Resume Next
    Set mListe = Nothing
    Set inner = c.Object
    Err.Clear
    If Not inner Is Nothing Then Set mListe = inner
    If mListe Is Nothing Then Err.Clear: Set mListe = c
    Err.Clear
    Verbinden = Not (mListe Is Nothing)
End Function

' Klick = Rechnung laden, Doppelklick = Datei anzeigen (modStapel).
' Geladen wird erst nach dem Ereignis (OnTime, wie beim Ablagefenster): Einlesen
' und Prüfen direkt im Ereignis des Steuerelements laufen nicht zuverlässig.
Private Sub mListe_ItemClick(ByVal Item As MSComctlLib.ListItem)
    On Error Resume Next
    StapelKlick CLng(Val(Item.Tag))
End Sub

Private Sub mListe_DblClick()
    Dim z As Long
    On Error Resume Next
    If mListe.SelectedItem Is Nothing Then Exit Sub
    z = CLng(Val(mListe.SelectedItem.Tag))
    If z > 0 Then StapelDoppelklick z Else StapelDoppelklick 0
End Sub
