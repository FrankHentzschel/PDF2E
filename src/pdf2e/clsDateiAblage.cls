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
' PDF2E: Ereignisse des Ablagefelds (ListView aus MSCOMCTL.OCX, siehe modAblage).
' Braucht den Verweis "Microsoft Windows Common Controls 6.0 (SP6)" (MSComctlLib);
' Excel setzt ihn beim Anlegen des Felds.
'==============================================================================
Option Explicit

Private Const CF_DATEIEN As Integer = 15        ' vbCFFiles
Private Const EFFEKT_KEIN As Long = 0           ' ccOLEDropEffectNone
Private Const EFFEKT_KOPIEREN As Long = 1       ' ccOLEDropEffectCopy (Quelldatei bleibt, wo sie ist)

Private WithEvents mListe As MSComctlLib.ListView
Attribute mListe.VB_VarHelpID = -1
Private mZiehenGemeldet As Boolean            ' Diagnose: OLEDragOver nur einmal protokollieren

Public Sub Verbinden(ByVal lv As Object)
    Set mListe = lv
End Sub

' Mauszeiger: nur Dateien annehmen, immer als Kopie (nie verschieben)
Private Sub mListe_OLEDragOver(Data As MSComctlLib.DataObject, Effect As Long, Button As Integer, _
                               Shift As Integer, x As Single, y As Single, State As Integer)
    On Error Resume Next
    If Data.GetFormat(CF_DATEIEN) Then Effect = EFFEKT_KOPIEREN Else Effect = EFFEKT_KEIN
    If Not mZiehenGemeldet Then
        mZiehenGemeldet = True
        AblageMeldung "Ziehen über dem Feld erkannt (Dateien: " & IIf(Data.GetFormat(CF_DATEIEN), "ja", "nein") & ")."
    End If
End Sub

' Diagnose: reagiert das Feld überhaupt auf Ereignisse?
Private Sub mListe_Click()
    AblageMeldung "Klick ins Feld erkannt (Ereignisse kommen an)."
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
