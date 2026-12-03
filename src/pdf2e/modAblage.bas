Attribute VB_Name = "modAblage"
'==============================================================================
' PDF2E: Ablagefeld im Blatt "Rechnung" - PDF aus dem Explorer hineinziehen,
' dann läuft derselbe Ablauf wie mit der Schaltfläche "PDF einlesen"
' (einlesen, Vorgaben, prüfen).
'
' Excel liefert beim Ablegen einer Datei auf Zellen keinen Pfad. Deshalb ein
' ListView-Steuerelement (MSCOMCTL.OCX, "Microsoft Windows Common Controls 6.0")
' mit OLEDropMode = manuell; dessen Ereignis OLEDragDrop liefert die Dateien.
'
' Robustheit:
' - Das Feld wird nur angelegt, wenn das Steuerelement auf diesem PC für diese
'   Excel-Bitness registriert ist und Excel ActiveX zulässt. Sonst bleibt alles
'   wie bisher (nur Schaltfläche).
' - Es wird beim Start angelegt und nie mit der Mappe gespeichert (vor dem
'   Speichern entfernt, danach neu angelegt). So enthält die ausgelieferte
'   Mappe kein ActiveX-Objekt, das auf einem anderen PC fehlen könnte.
' - Das Anlegen eines ActiveX-Steuerelements zur Laufzeit setzt den Zustand des
'   VBA-Projekts zurück (modulweite Variablen). Darum läuft das Verbinden in
'   einem eigenen, per OnTime geplanten Schritt.
' - Der Ereigniscode (clsDateiAblage mit WithEvents ... As MSComctlLib.ListView)
'   braucht den Verweis auf MSComctlLib. Dieses Modul ruft ihn nur über
'   Application.Run auf (modAblageKlasse); fehlt das Steuerelement, wird er nie
'   kompiliert und das übrige Programm läuft unverändert.
' - Abschalten je Platz oder für alle: Einstellung "PDF-Ablagefeld" = Nein.
' - Warum das Feld fehlt: Blatt "Protokoll" (Einträge "Ablagefeld: ...") oder
'   Makro PDF2E_AblageDiagnose (Alt+F8).
'==============================================================================
Option Explicit

Private Const ABLAGE_NAME As String = "PDF2E_Ablage"
Private Const ABLAGE_PROGID As String = "MSComctlLib.ListViewCtrl.2"
Private Const ABLAGE_VERWEIS As String = "MSComctlLib"
Private Const ABLAGE_VERWEIS_GUID As String = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}"
Private Const ABLAGE_BREITE As Double = 170
Private Const ABLAGE_HOEHE As Double = 154      ' fünf Schaltflächen à 32 pt minus Abstand
Private Const ABLAGE_ABSTAND As Double = 12
Private Const SCHALTFLAECHE_EINLESEN As String = "PDF2E_RechnungEinlesen"   ' modAnwendung.SchaltflaechenAnlegen

Private mDateien As Collection      ' abgelegte Dateien bis zur Verarbeitung (OnTime)
Private mVorgabe As String          ' Datei für den nächsten Aufruf von QuelleAuswaehlen

'------------------------------------------------------------------------------
' Start (modAnwendung.ProduktNachStart, nach dem Splash) und nach dem Speichern
'------------------------------------------------------------------------------
Public Sub AblageStart()
    Dim ws As Worksheet, ole As OLEObject, gespeichert As Boolean
    On Error GoTo Ende
    Set ws = ThisWorkbook.Worksheets(BLATT_RECHNUNG)
    gespeichert = ThisWorkbook.Saved

    If Not AblageGewuenscht() Then
        AblageEntfernen
        Meldung "nicht angelegt, Einstellung PDF-Ablagefeld = " & EinstellungOderLeer("PDF-Ablagefeld") & "."
        GoTo Fertig
    End If
    If Not AblageRegistriert() Then
        AblageEntfernen
        Meldung "nicht angelegt. " & RegistrierungText()
        GoTo Fertig
    End If

    Set ole = AblageObjekt(ws)
    If Not ole Is Nothing Then
        AblageVerbinden gespeichert         ' schon da (z. B. zweiter Aufruf): nur verbinden
        Exit Sub
    End If
    If ws.ProtectContents Then Meldung "nicht angelegt, Blatt Rechnung ist geschützt.": GoTo Fertig

    ' Das Anlegen setzt das VBA-Projekt zurück; das Verbinden läuft deshalb
    ' getrennt danach, der Speicherstatus wird über den Makronamen mitgegeben.
    If gespeichert Then
        Application.OnTime Now, "AblageVerbindenGespeichert"
    Else
        Application.OnTime Now, "AblageVerbindenUngespeichert"
    End If
    ws.OLEObjects.Add ClassType:=ABLAGE_PROGID, Link:=False, DisplayAsIcon:=False, _
        Left:=AblageLinks(ws), Top:=AblageOben(ws), Width:=ABLAGE_BREITE, Height:=ABLAGE_HOEHE
Fertig:
    If gespeichert Then ThisWorkbook.Saved = True
    Exit Sub
Ende:
    Meldung "nicht angelegt, Excel lehnt das Steuerelement ab (" & Err.Number & ": " & Err.Description & _
            "). Möglich: ActiveX im Trust Center deaktiviert oder Steuerelement gesperrt."
    Resume Fertig
End Sub

Public Sub AblageVerbindenGespeichert()
    AblageVerbinden True
End Sub

Public Sub AblageVerbindenUngespeichert()
    AblageVerbinden False
End Sub

' Feld einrichten und das Ereignis OLEDragDrop an clsDateiAblage binden
Private Sub AblageVerbinden(ByVal gespeichert As Boolean)
    Dim ws As Worksheet, ole As OLEObject, lv As Object
    On Error GoTo Fehler
    Set ws = ThisWorkbook.Worksheets(BLATT_RECHNUNG)
    Set ole = AblageObjekt(ws)
    If ole Is Nothing Then GoTo Ende

    If ole.Name <> ABLAGE_NAME Then ole.Name = ABLAGE_NAME
    ole.Placement = xlFreeFloating
    ole.PrintObject = False
    Set lv = ole.Object
    lv.OLEDropMode = 1                      ' ccOLEDropManual: Ereignis OLEDragDrop
    lv.View = 2                             ' lvwList
    lv.LabelEdit = 1                        ' lvwManual: Text nicht per Klick änderbar
    lv.HideSelection = True
    lv.Appearance = 1                       ' cc3D
    lv.BorderStyle = 1                      ' ccFixedSingle
    lv.Font.Size = 10
    lv.ListItems.Clear
    lv.ListItems.Add , , "PDF hier"                  ' kurze Zeilen: die Listenansicht kürzt längere
    lv.ListItems.Add , , "ablegen:"
    lv.ListItems.Add , , "wird eingelesen"
    lv.ListItems.Add , , "und geprüft"

    If Not KlasseVerbinden(lv) Then
        ' Ereigniscode nicht lauffähig (Verweis fehlt): Feld wäre ohne Funktion
        Meldung "wieder entfernt, Ereigniscode nicht lauffähig. Verweis ""Microsoft Windows Common Controls 6.0 (SP6)"" fehlt (Extras > Verweise)."
        ole.Delete
    Else
        FeldAktivieren ole
    End If
Ende:
    If gespeichert Then ThisWorkbook.Saved = True
    Exit Sub
Fehler:
    Meldung "Einrichten fehlgeschlagen (" & Err.Number & ": " & Err.Description & ")."
    Resume Ende
End Sub

' clsDateiAblage über Application.Run erzeugen (siehe Kopf). Schlägt das fehl,
' fehlt meist der Verweis auf MSComctlLib: einmal versuchen, ihn zu setzen
' (geht nur mit "Zugriff auf das VBA-Projektobjektmodell vertrauen").
Private Function KlasseVerbinden(ByVal lv As Object) As Boolean
    If MakroAusfuehren("AblageKlasseVerbinden", lv) Then KlasseVerbinden = True: Exit Function
    If Not VerweisVorhanden() Then
        On Error Resume Next
        ThisWorkbook.VBProject.References.AddFromGuid ABLAGE_VERWEIS_GUID, 2, 0
        On Error GoTo 0
        If MakroAusfuehren("AblageKlasseVerbinden", lv) Then KlasseVerbinden = True
    End If
End Function

Private Function MakroAusfuehren(ByVal makro As String, ByVal arg As Object) As Boolean
    On Error GoTo Fehler
    Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & makro, arg
    MakroAusfuehren = True
    Exit Function
Fehler:
    Meldung makro & ": " & Err.Number & " " & Err.Description
End Function

' Beim Aktivieren des Blatts "Rechnung" oder der Mappe: Ereignis nach einem
' Programmabbruch (Zustand des VBA-Projekts zurückgesetzt) neu verbinden
Public Sub AblageAuffrischen()
    Dim ole As OLEObject, aktiv As Boolean
    On Error Resume Next
    If Not AblageGewuenscht() Then Exit Sub
    Set ole = AblageObjekt(ThisWorkbook.Worksheets(BLATT_RECHNUNG))
    If ole Is Nothing Then Exit Sub         ' nicht neu anlegen: jedes Anlegen setzt das VBA-Projekt zurück
    aktiv = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AblageKlasseAktiv")
    If Not aktiv Then AblageVerbinden ThisWorkbook.Saved Else FeldAktivieren ole
End Sub

' Excel zeigt ActiveX-Felder im Blatt teils nur als Bild, bis sie aktiviert werden;
' erst dann meldet sich das Feld bei Windows als Ablageziel an (Vermutung, 1.20.2).
' Nur wenn das Blatt "Rechnung" gerade angezeigt wird; danach Fokus zurück auf die Zelle.
' Innerhalb von Ereignissen (Blattwechsel) aktiviert Excel das Feld nicht zuverlässig,
' darum per OnTime unmittelbar danach (1.21.2).
Private Sub FeldAktivieren(ByVal ole As OLEObject)
    On Error Resume Next
    Application.OnTime Now, "AblageAktivieren"
End Sub

Public Sub AblageAktivieren()
    Dim ws As Worksheet, ole As OLEObject, zelle As Range, gespeichert As Boolean
    On Error GoTo Fehler
    Set ws = ThisWorkbook.Worksheets(BLATT_RECHNUNG)
    If Not ws Is ActiveSheet Then Exit Sub
    Set ole = AblageObjekt(ws)
    If ole Is Nothing Then Exit Sub
    gespeichert = ThisWorkbook.Saved
    Set zelle = ActiveCell
    ole.Activate
    If Not zelle Is Nothing Then zelle.Activate
    If gespeichert Then ThisWorkbook.Saved = True
    Exit Sub
Fehler:
    Meldung "Aktivieren fehlgeschlagen (" & Err.Number & ": " & Err.Description & ")."
End Sub

'------------------------------------------------------------------------------
' Speichern: Feld nie mitspeichern
'------------------------------------------------------------------------------
Public Sub AblageVorSpeichern()
    On Error Resume Next
    Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AblageKlasseTrennen"
    AblageEntfernen
    VerweisEntfernen
End Sub

Public Sub AblageNachSpeichern()
    On Error Resume Next
    Application.OnTime Now, "AblageStart"
End Sub

' Feld entfernen (auch ein kaputtes, mit der Mappe gespeichertes)
Private Sub AblageEntfernen()
    Dim ws As Worksheet, i As Long, gespeichert As Boolean, entfernt As Boolean
    On Error Resume Next
    gespeichert = ThisWorkbook.Saved
    Set ws = ThisWorkbook.Worksheets(BLATT_RECHNUNG)
    For i = ws.OLEObjects.Count To 1 Step -1
        If IstAblage(ws.OLEObjects(i)) Then ws.OLEObjects(i).Delete: entfernt = True
    Next i
    If entfernt And gespeichert Then ThisWorkbook.Saved = True
End Sub

' Den Verweis setzt Excel beim Anlegen des Felds. Fehlt das Steuerelement auf einem
' anderen PC, wäre er dort "NICHT VORHANDEN". Darum vor dem Speichern entfernen
' (nur mit Zugriff auf das VBA-Projektobjektmodell möglich, sonst bleibt er).
Private Sub VerweisEntfernen()
    Dim r As Object
    On Error Resume Next
    For Each r In ThisWorkbook.VBProject.References
        If r.Name = ABLAGE_VERWEIS Then ThisWorkbook.VBProject.References.Remove r: Exit For
    Next r
End Sub

Private Function VerweisVorhanden() As Boolean
    Dim r As Object
    On Error Resume Next
    For Each r In ThisWorkbook.VBProject.References
        If r.Name = ABLAGE_VERWEIS Then VerweisVorhanden = True: Exit Function
    Next r
End Function

'------------------------------------------------------------------------------
' Ablegen (aus clsDateiAblage): erst nach dem Ereignis verarbeiten, damit der
' Explorer nicht wartet und Meldungen im Vordergrund erscheinen
'------------------------------------------------------------------------------
Public Sub AblageDateienMerken(ByVal dateien As Collection)
    Set mDateien = dateien
    Application.OnTime Now, "AblageVerarbeiten"
End Sub

' Genau eine Rechnung je Durchgang: Jedes Einlesen überschreibt die Blätter
' "Rechnung" und "Positionen", und jede Rechnung wird einzeln geprüft und erzeugt.
' Mehrere PDFs nacheinander einzulesen hieße, dass nur die letzte sichtbar bliebe.
Public Sub AblageVerarbeiten()
    Dim pdfs As New Collection, v As Variant, n As Long, i As Long, liste As String
    If mDateien Is Nothing Then Exit Sub
    For Each v In mDateien
        If IstPdfDatei(CStr(v)) Then pdfs.Add CStr(v) Else n = n + 1
    Next v
    Set mDateien = Nothing

    On Error Resume Next
    AppActivate Application.Caption         ' Excel nach vorn (abgelegt wurde aus dem Explorer)
    ThisWorkbook.Activate
    On Error GoTo 0

    If pdfs.Count = 0 Then
        MsgBox "Bitte eine PDF-Rechnung (*.pdf) ablegen." & IIf(n > 0, vbLf & "Abgelegt wurde keine PDF-Datei.", ""), _
            vbExclamation, TOOL_NAME
        Exit Sub
    End If
    If pdfs.Count > 1 Then
        For i = 2 To pdfs.Count
            If i > 6 Then liste = liste & vbLf & "  ...": Exit For
            liste = liste & vbLf & "  " & Mid$(pdfs(i), InStrRev(pdfs(i), "\") + 1)
        Next i
        If MsgBox(pdfs.Count & " PDF-Dateien abgelegt. " & TOOL_NAME & " liest eine Rechnung auf einmal ein, " & _
                  "denn jede wird einzeln geprüft und erzeugt." & vbLf & vbLf & _
                  "Jetzt eingelesen wird:" & vbLf & "  " & Mid$(pdfs(1), InStrRev(pdfs(1), "\") + 1) & vbLf & vbLf & _
                  "Danach bitte einzeln ablegen:" & liste, vbOKCancel + vbInformation, TOOL_NAME) <> vbOK Then Exit Sub
    End If

    mVorgabe = pdfs(1)
    RechnungEinlesen                        ' derselbe Ablauf wie die Schaltfläche (QuelleAuswaehlen holt mVorgabe)
    mVorgabe = vbNullString
    Application.OnTime Now, "AblageAktivieren"   ' bereit für die nächste PDF
End Sub

' Für modProdukt.QuelleAuswaehlen: abgelegte Datei statt Dateiauswahl (einmalig)
Public Function AblageVorgabeHolen() As String
    AblageVorgabeHolen = mVorgabe
    mVorgabe = vbNullString
End Function

Private Function IstPdfDatei(ByVal pfad As String) As Boolean
    On Error Resume Next
    If LCase$(Right$(pfad, 4)) <> ".pdf" Then Exit Function
    IstPdfDatei = ((GetAttr(pfad) And vbDirectory) = 0)
End Function

'------------------------------------------------------------------------------
' Diagnose (Alt+F8 > PDF2E_AblageDiagnose): warum fehlt das Feld?
'------------------------------------------------------------------------------
Public Sub AblageDiagnose()
    Dim t As String, ws As Worksheet, ole As OLEObject, aktiv As Variant, vbaZugriff As String, wert As String
    Set ws = ThisWorkbook.Worksheets(BLATT_RECHNUNG)
    wert = EinstellungOderLeer("PDF-Ablagefeld")
    t = TOOL_NAME & " " & TOOL_VERSION & ", " & SystemText() & vbLf & vbLf
    t = t & "Einstellung PDF-Ablagefeld: " & IIf(Len(wert) = 0, "(keine Zeile = an)", wert) & _
        IIf(AblageGewuenscht(), "  -> an", "  -> AUS") & vbLf
    t = t & "Steuerelement: " & RegistrierungText() & vbLf
    t = t & "Blatt Rechnung geschützt: " & IIf(ws.ProtectContents, "JA (Feld kann nicht angelegt werden)", "nein") & vbLf
    Set ole = AblageObjekt(ws)
    If ole Is Nothing Then t = t & "Feld im Blatt: nein" & vbLf Else t = t & "Feld im Blatt: ja (" & ole.Name & ")" & vbLf

    On Error Resume Next
    aktiv = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!AblageKlasseAktiv")
    If Err.Number <> 0 Then aktiv = "nein (" & Err.Number & ": " & Err.Description & ")"
    Err.Clear
    vbaZugriff = "erlaubt"
    If ThisWorkbook.VBProject.References.Count = 0 Then vbaZugriff = "erlaubt"
    If Err.Number <> 0 Then vbaZugriff = "nicht erlaubt"
    On Error GoTo 0
    t = t & "Ereignis verbunden: " & CStr(aktiv) & vbLf
    If vbaZugriff = "erlaubt" Then
        t = t & "Verweis MSComctlLib: " & IIf(VerweisVorhanden(), "gesetzt", "nicht gesetzt") & vbLf
    Else
        t = t & "Verweis MSComctlLib: nicht prüfbar (Zugriff auf das VBA-Projektobjektmodell nicht erlaubt)" & vbLf
    End If
    t = t & vbLf & "Weitere Hinweise im Blatt Protokoll (Einträge ""Ablagefeld: ...""). Steht dort nach dem Öffnen " & _
        "gar nichts dazu, lief der Start nicht (Code von DieseArbeitsmappe importiert? Mappe neu geöffnet?)."
    Protokoll "Info", "Ablagefeld-Diagnose: " & Replace(t, vbLf, " | ")

    If ole Is Nothing And AblageGewuenscht() And AblageRegistriert() And Not ws.ProtectContents Then
        If MsgBox(t & vbLf & vbLf & "Feld jetzt anlegen? Das Ergebnis steht danach im Blatt Protokoll.", _
                  vbYesNo + vbQuestion, TOOL_NAME) = vbYes Then Application.OnTime Now, "AblageStart"
    Else
        MsgBox t, vbInformation, TOOL_NAME
    End If
End Sub

' Klartext zur Registrierung für Protokoll und Diagnose
Private Function RegistrierungText() As String
    Dim sh As Object, clsid As String, datei As String, bit As String
    #If Win64 Then
        bit = "64-Bit-Excel braucht ein 64-Bit-MSCOMCTL.OCX in C:\Windows\System32"
    #Else
        bit = "32-Bit-Excel braucht MSCOMCTL.OCX in C:\Windows\SysWOW64 (bei 32-Bit-Windows System32)"
    #End If
    On Error Resume Next
    Set sh = CreateObject("WScript.Shell")
    If sh Is Nothing Then RegistrierungText = "Registry nicht lesbar (WScript.Shell nicht verfügbar).": Exit Function
    clsid = sh.RegRead("HKCR\" & ABLAGE_PROGID & "\CLSID\")
    If Len(clsid) = 0 Then
        RegistrierungText = ABLAGE_PROGID & " ist nicht registriert. " & bit & ", registriert mit regsvr32 als Administrator."
        Exit Function
    End If
    datei = sh.RegRead("HKCR\CLSID\" & clsid & "\InprocServer32\")
    If Len(datei) = 0 Then
        RegistrierungText = ABLAGE_PROGID & " (" & clsid & ") hat in dieser Registry-Ansicht keine Datei. " & bit & "."
        Exit Function
    End If
    datei = sh.ExpandEnvironmentStrings(Replace(datei, """", ""))
    If Len(Dir$(datei)) > 0 Then
        RegistrierungText = ABLAGE_PROGID & " registriert, Datei " & datei & " vorhanden."
    Else
        RegistrierungText = ABLAGE_PROGID & " registriert, aber Datei " & datei & " FEHLT."
    End If
End Function

' Grund ins Blatt Protokoll (bleibt nach dem Zurücksetzen des VBA-Projekts erhalten)
' Für clsDateiAblage (Diagnose-Einträge beim Ziehen und Ablegen)
Public Sub AblageMeldung(ByVal text As String)
    Meldung text
End Sub

Private Sub Meldung(ByVal text As String)
    On Error Resume Next
    Debug.Print TOOL_NAME & " Ablagefeld: " & text
    Protokoll "Info", "Ablagefeld: " & text
End Sub

'------------------------------------------------------------------------------
' Hilfen
'------------------------------------------------------------------------------
Private Function AblageGewuenscht() As Boolean
    Select Case UCase$(Trim$(EinstellungOderLeer("PDF-Ablagefeld")))
        Case "NEIN", "N", "AUS", "0", "FALSCH": AblageGewuenscht = False
        Case Else: AblageGewuenscht = True
    End Select
End Function

' Ist das ListView-Steuerelement für diese Excel-Bitness registriert und die
' Datei vorhanden? (WScript.Shell läuft im Prozess von Excel und liest daher
' dieselbe Registry-Ansicht: 64-Bit-Excel findet kein 32-Bit-OCX.)
Public Function AblageRegistriert() As Boolean
    Dim sh As Object, clsid As String, datei As String
    On Error GoTo Ende
    Set sh = CreateObject("WScript.Shell")
    clsid = sh.RegRead("HKCR\" & ABLAGE_PROGID & "\CLSID\")
    datei = sh.RegRead("HKCR\CLSID\" & clsid & "\InprocServer32\")
    datei = sh.ExpandEnvironmentStrings(Replace(datei, """", ""))
    If Len(datei) = 0 Then GoTo Ende
    AblageRegistriert = (Len(Dir$(datei)) > 0)
Ende:
End Function

Private Function AblageObjekt(ByVal ws As Worksheet) As OLEObject
    Dim i As Long
    For i = 1 To ws.OLEObjects.Count
        If IstAblage(ws.OLEObjects(i)) Then Set AblageObjekt = ws.OLEObjects(i): Exit Function
    Next i
End Function

Private Function IstAblage(ByVal ole As OLEObject) As Boolean
    Dim pid As String
    On Error Resume Next
    If ole.Name = ABLAGE_NAME Then IstAblage = True: Exit Function
    pid = ole.progID
    IstAblage = (LCase$(Left$(pid, 24)) = LCase$("MSComctlLib.ListViewCtrl"))
End Function

' Rechts neben den Schaltflächen (angelegt mit PDF2E_Einrichten), sonst ab F2
Private Function AblageLinks(ByVal ws As Worksheet) As Double
    Dim shp As Shape
    On Error Resume Next
    Set shp = ws.Shapes(SCHALTFLAECHE_EINLESEN)
    If shp Is Nothing Then AblageLinks = ws.Range("F2").Left Else AblageLinks = shp.Left + shp.Width + ABLAGE_ABSTAND
End Function

Private Function AblageOben(ByVal ws As Worksheet) As Double
    Dim shp As Shape
    On Error Resume Next
    Set shp = ws.Shapes(SCHALTFLAECHE_EINLESEN)
    If shp Is Nothing Then AblageOben = ws.Range("F2").Top Else AblageOben = shp.Top
End Function
