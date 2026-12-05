Attribute VB_Name = "modAblageKlasse"
'==============================================================================
' PDF2E/XL2E: hält das Ereignisobjekt des Ablagefelds (clsDateiAblage).
' Wird nur über Application.Run aus modAblage aufgerufen, damit dieses Modul und
' clsDateiAblage (Verweis auf MSComctlLib) nie kompiliert werden müssen, wenn
' das Steuerelement auf dem PC fehlt.
'==============================================================================
Option Explicit

Private mAblage As clsDateiAblage

' Gibt True zurück, wenn das Ereignis verbunden ist; bei Fehlschlag ein Text mit
' den Typen für das Protokoll. Ohne Fehler nach außen (siehe clsDateiAblage).
Public Function AblageKlasseVerbinden(ByVal c As Object) As Variant
    Dim t As String
    On Error Resume Next
    Set mAblage = New clsDateiAblage
    If mAblage.Verbinden(c) Then AblageKlasseVerbinden = True: Exit Function
    Set mAblage = Nothing
    t = TypeName(c)
    t = t & "/" & TypeName(c.Object)
    AblageKlasseVerbinden = "Ereignis nicht verbindbar (Typ " & t & ")."
End Function

Public Sub AblageKlasseTrennen()
    Set mAblage = Nothing
End Sub

Public Function AblageKlasseAktiv() As Boolean
    If mAblage Is Nothing Then Exit Function
    AblageKlasseAktiv = mAblage.Verbunden()
End Function
