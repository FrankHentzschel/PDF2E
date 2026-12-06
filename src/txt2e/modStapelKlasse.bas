Attribute VB_Name = "modStapelKlasse"
'==============================================================================
' TXT2E: hält das Ereignisobjekt der Stapel-Liste (clsStapelListe, Doppelklick).
' Nur über Application.Run aus frmStapel aufgerufen, damit frmStapel und modStapel
' ohne Verweis auf MSComctlLib kompilieren (wie modAblageKlasse).
'==============================================================================
Option Explicit

Private mListe As clsStapelListe

' True, wenn der Doppelklick verbunden ist, sonst ein Text mit dem Grund;
' ohne Fehler nach außen
Public Function StapelKlasseVerbinden(ByVal lv As Object) As Variant
    On Error Resume Next
    Set mListe = New clsStapelListe
    If mListe.Verbinden(lv) Then StapelKlasseVerbinden = True: Exit Function
    Set mListe = Nothing
    StapelKlasseVerbinden = "Ereignis nicht verbindbar (Typ " & TypeName(lv) & ")."
End Function

Public Sub StapelKlasseTrennen()
    Set mListe = Nothing
End Sub
