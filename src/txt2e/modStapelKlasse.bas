Attribute VB_Name = "modStapelKlasse"
'==============================================================================
' Stapelfenster: hält das Ereignisobjekt der Stapel-Liste (clsStapelListe, Doppelklick).
' Nur über Application.Run aus frmStapel aufgerufen, damit frmStapel und modStapel
' ohne Verweis auf MSComctlLib kompilieren (wie modAblageKlasse).
'==============================================================================
Option Explicit

Private mListe As clsStapelListe

' True, wenn der Doppelklick verbunden ist, sonst ein Text mit dem Grund;
' ohne Fehler nach außen
Public Function StapelKlasseVerbinden(ByVal c As Object) As Variant
    Dim t As String
    On Error Resume Next
    Set mListe = New clsStapelListe
    If mListe.Verbinden(c) Then StapelKlasseVerbinden = True: Exit Function
    Set mListe = Nothing
    t = TypeName(c)
    t = t & "/" & TypeName(c.Object)
    StapelKlasseVerbinden = "Ereignis nicht verbindbar (Typ " & t & ")."
End Function

Public Sub StapelKlasseTrennen()
    Set mListe = Nothing
End Sub
