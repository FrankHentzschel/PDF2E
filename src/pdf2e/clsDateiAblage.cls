VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsDateiAblage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' PDF2E/XL2E: Ereignisse des Ablagefelds (ListView aus MSCOMCTL.OCX, siehe modAblage).
' Braucht den Verweis "Microsoft Windows Common Controls 6.0 (SP6)" (MSComctlLib);
' Excel setzt ihn beim Anlegen des Felds.
'==============================================================================
Option Explicit

Private Const CF_DATEIEN As Integer = 15        ' vbCFFiles
Private Const EFFEKT_KEIN As Long = 0           ' ccOLEDropEffectNone
Private Const EFFEKT_KOPIEREN As Long = 1       ' ccOLEDropEffectCopy (Quelldatei bleibt, wo sie ist)

Private WithEvents mListe As MSComctlLib.ListView
Attribute mListe.VB_VarHelpID = -1

' Gibt True zurück, wenn das Ereignis verbunden ist. Löst nie einen Fehler aus:
' Fehler hier landen sonst trotz Fehlerbehandlung im Debugger (Application.Run).
' Je nach Container liefert Excel das Steuerelement selbst oder seine Hülle
' (MSForms-Control, OLEObject); probiert werden das Objekt und dessen .Object.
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

Public Function Verbunden() As Boolean
    Verbunden = Not (mListe Is Nothing)
End Function

' Mauszeiger: nur Dateien annehmen, immer als Kopie (nie verschieben)
Private Sub mListe_OLEDragOver(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, _
                               Shift As Integer, x As Single, y As Single, State As Integer)
    On Error Resume Next
    If Data.GetFormat(CF_DATEIEN) Then Effect = EFFEKT_KOPIEREN Else Effect = EFFEKT_KEIN
    If StapelPruefungLaeuft() Then Effect = EFFEKT_KEIN   ' Stapelprüfung läuft: Verbotszeichen (ab 1.64.16)
End Sub

Private Sub mListe_OLEDragDrop(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, _
                               Shift As Integer, x As Single, y As Single)
    Dim dateien As New Collection, i As Long
    On Error GoTo Ende
    If Not Data.GetFormat(CF_DATEIEN) Then Effect = EFFEKT_KEIN: AblageMeldung "Abgelegt, aber keine Datei.": Exit Sub
    For i = 1 To Data.Files.Count
        dateien.Add CStr(Data.Files(i))
    Next i
    Effect = EFFEKT_KOPIEREN
    AblageMeldung "Abgelegt: " & dateien.Count & " Datei(en)."
    AblageDateienMerken dateien             ' Verarbeitung nach dem Ereignis (modAblage)
Ende:
End Sub
