Attribute VB_Name = "modDiagnose"
'==============================================================================
' Diagnose exportieren (ab PDF2E 1.32.0 / XL2E 1.23.0), gemeinsam für PDF2E und XL2E
'
' Schreibt alles, was der Betreuer zur Fehlersuche braucht, in EINE Textdatei,
' die der Kunde per Mail schickt: Programm- und Excel-Version, Rechner, Benutzer,
' Ergebnis von "Einrichtung prüfen", Einstellungen, VBA-Verweise, die letzten
' Einträge des Protokolls und den Stand der zuletzt eingelesenen Rechnung.
' Nicht enthalten: Stammdaten (Bank, Kunden), Blatt Positionen.
'
' Aufruf: Schaltfläche "Diagnose exportieren" im Blatt Start, Makro
' <Produkt>_DiagnoseExportieren.
'==============================================================================
Option Explicit

Private Const DIAG_PROTOKOLL_ZEILEN As Long = 300

Private mDatei As Integer

Public Sub DiagnoseExportieren()
    If Not AktionBeginnen("Diagnose exportieren") Then Exit Sub
    On Error GoTo Fehler
    DiagnoseExportierenAblauf
    ExcelZuruecksetzen
    AktionBeenden
    Exit Sub
Fehler:
    On Error Resume Next
    If mDatei > 0 Then Close #mDatei
    mDatei = 0
    AktionFehler "Diagnose exportieren"
End Sub

Private Sub DiagnoseExportierenAblauf()
    Dim ordner As String, vorschlag As String, ziel As Variant, gespeichert As Boolean

    ' Ziel: Ausgabeordner, sonst "Dokumente"
    ordner = PfadEinstellung("Ausgabeordner")
    If Len(ordner) = 0 Or Not OrdnerVorhanden(ordner) Then
        On Error Resume Next
        ordner = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
        On Error GoTo 0
    End If
    vorschlag = DateinameBereinigt(TOOL_NAME & "_Diagnose_" & Environ$("COMPUTERNAME") & "_" & Format$(Now, "yyyy-mm-dd_hhnn") & ".txt")
    If Len(ordner) > 0 Then vorschlag = ordner & IIf(Right$(ordner, 1) = "\", "", "\") & vorschlag
    ziel = Application.GetSaveAsFilename(InitialFileName:=vorschlag, FileFilter:="Textdatei (*.txt), *.txt", _
                                         Title:=TOOL_NAME & ": Diagnose speichern")
    If VarType(ziel) = vbBoolean Then Exit Sub          ' Abbrechen
    If Not OrdnerBereit(OrdnerVonPfad(CStr(ziel)), "Zielordner der Diagnose") Then Exit Sub

    gespeichert = ThisWorkbook.Saved
    Application.StatusBar = TOOL_NAME & ": Diagnose wird erstellt ..."
    EinrichtungOhneMeldung                               ' Blatt Einrichtung aktuell

    mDatei = FreeFile
    Open CStr(ziel) For Output As #mDatei
    Abschnitt "Programm"
    Aus "Programm:       " & TOOL_NAME & " " & TOOL_VERSION
    Aus "Erstellt:       " & Format$(Now, "dd.mm.yyyy hh:nn:ss")
    Aus "Rechner:        " & Environ$("COMPUTERNAME")
    Aus "Benutzer:       " & Environ$("USERNAME")
    Aus "Excel:          " & Application.Version & " (Build " & Application.Build & "), " & Bitness() & ", " & Application.OperatingSystem
    Aus "Sprache:        " & Application.LanguageSettings.LanguageID(2) & ", Dezimaltrennzeichen '" & Application.International(xlDecimalSeparator) & "'"
    Aus "Mappe:          " & ThisWorkbook.FullName & IIf(ThisWorkbook.ReadOnly, " (schreibgeschützt)", "")
    Aus "Backend:        " & BackendPfadSicher()

    BlattAusgeben BLATT_EINRICHTUNG, "Einrichtung prüfen", 1, 5, 0
    EinstellungenAusgeben
    VerweiseAusgeben
    RechnungAusgeben
    BlattAusgeben BLATT_PROTOKOLL, "Protokoll (letzte " & DIAG_PROTOKOLL_ZEILEN & " Einträge)", 1, 3, DIAG_PROTOKOLL_ZEILEN
    Close #mDatei
    mDatei = 0

    ThisWorkbook.Saved = gespeichert
    Application.StatusBar = False
    Protokoll "Info", "Diagnose exportiert: " & ziel
    If MsgBox("Die Diagnose wurde gespeichert:" & vbLf & ziel & vbLf & vbLf & _
              "Bitte diese Datei per E-Mail an den Betreuer schicken." & vbLf & vbLf & _
              "Ordner jetzt öffnen?", vbYesNo + vbInformation, TOOL_NAME) = vbYes Then
        Shell "explorer.exe /select,""" & ziel & """", vbNormalFocus
    End If
End Sub

Private Sub Aus(ByVal txt As String)
    Print #mDatei, txt
End Sub

Private Sub Abschnitt(ByVal titel As String)
    Aus ""
    Aus "==== " & titel & " " & String$(70 - Len(titel), "=")
End Sub

Private Function Bitness() As String
    #If Win64 Then
        Bitness = "64-Bit"
    #Else
        Bitness = "32-Bit"
    #End If
End Function

Private Function BackendPfadSicher() As String
    On Error Resume Next
    BackendPfadSicher = BackendPfad()
    If Len(BackendPfadSicher) = 0 Then BackendPfadSicher = "(Einzelplatz)"
End Function

' Blatt zeilenweise, Spalten mit Tab getrennt; maxZeilen > 0: nur die letzten
Private Sub BlattAusgeben(ByVal blatt As String, ByVal titel As String, ByVal vonSp As Long, ByVal bisSp As Long, ByVal maxZeilen As Long)
    Dim ws As Worksheet, z As Long, s As Long, letzte As Long, erste As Long, txt As String
    Abschnitt titel
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(blatt)
    On Error GoTo 0
    If ws Is Nothing Then Aus "(Blatt '" & blatt & "' fehlt)": Exit Sub
    letzte = ws.Cells(ws.Rows.Count, vonSp).End(xlUp).Row
    erste = 1
    If maxZeilen > 0 And letzte - maxZeilen + 1 > erste Then erste = letzte - maxZeilen + 1
    For z = erste To letzte
        txt = ""
        For s = vonSp To bisSp
            txt = txt & IIf(s > vonSp, vbTab, "") & Einzeilig(ws.Cells(z, s).Text)
        Next s
        If Len(Replace(txt, vbTab, "")) > 0 Then Aus txt
    Next z
End Sub

' Einstellungen: Name, Wert, Arbeitsplatz (Spalten A, B, D)
Private Sub EinstellungenAusgeben()
    Dim ws As Worksheet, z As Long
    Abschnitt "Einstellungen"
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Einstellungen")
    On Error GoTo 0
    If ws Is Nothing Then Aus "(Blatt 'Einstellungen' fehlt)": Exit Sub
    For z = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If Len(Trim$(CStr(ws.Cells(z, 1).Value))) > 0 Then
            Aus Einzeilig(ws.Cells(z, 1).Text) & vbTab & Einzeilig(ws.Cells(z, 2).Text) & _
              IIf(Len(Trim$(CStr(ws.Cells(z, 4).Value))) > 0, vbTab & "[Platz " & Einzeilig(ws.Cells(z, 4).Text) & "]", "")
        End If
    Next z
End Sub

' VBA-Verweise (braucht "Zugriff auf das VBA-Projektobjektmodell vertrauen")
Private Sub VerweiseAusgeben()
    Dim r As Object
    Abschnitt "VBA-Verweise"
    On Error GoTo KeinZugriff
    For Each r In ThisWorkbook.VBProject.References
        Aus IIf(r.IsBroken, "FEHLT  ", "ok     ") & r.Description & "  (" & r.FullPath & ")"
    Next r
    Exit Sub
KeinZugriff:
    Aus "(nicht lesbar: 'Zugriff auf das VBA-Projektobjektmodell vertrauen' ist aus)"
End Sub

' Kopfdaten der zuletzt eingelesenen Rechnung, ohne Bankverbindung
Private Sub RechnungAusgeben()
    Dim felder As Variant, i As Long, txt As String
    Abschnitt "Zuletzt eingelesene Rechnung"
    felder = Array("f_Quelldatei", "f_RechNr", "f_RechDatum", "f_KundenNr", "f_KName", "f_KPLZ", "f_KOrt", _
                   "f_Kondition", "f_PDF_Warenwert", "f_PDF_Pfand", "f_PDF_Netto", "f_PDF_MwSt", "f_PDF_Brutto", _
                   "f_Netto", "f_MwSt", "f_Status", "f_Ausgabedatei")
    For i = LBound(felder) To UBound(felder)
        txt = ""
        On Error Resume Next
        txt = Einzeilig(Feld(CStr(felder(i))).Text)
        If Err.Number <> 0 Then txt = "(Feld fehlt)"
        Err.Clear
        On Error GoTo 0
        Aus felder(i) & ": " & txt
    Next i
End Sub

Private Function Einzeilig(ByVal s As String) As String
    Einzeilig = Replace(Replace(Replace(s, vbCrLf, " | "), vbLf, " | "), vbCr, " | ")
End Function
