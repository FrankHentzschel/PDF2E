Attribute VB_Name = "modAblageKlasse"
'==============================================================================
' PDF2E: hält das Ereignisobjekt des Ablagefelds (clsDateiAblage).
' Wird nur über Application.Run aus modAblage aufgerufen, damit dieses Modul und
' clsDateiAblage (Verweis auf MSComctlLib) nie kompiliert werden müssen, wenn
' das Steuerelement auf dem PC fehlt.
'==============================================================================
Option Explicit

Private mAblage As clsDateiAblage

Public Sub AblageKlasseVerbinden(ByVal lv As Object)
    Set mAblage = New clsDateiAblage
    mAblage.Verbinden lv
End Sub

Public Sub AblageKlasseTrennen()
    Set mAblage = Nothing
End Sub

Public Function AblageKlasseAktiv() As Boolean
    AblageKlasseAktiv = Not (mAblage Is Nothing)
End Function
