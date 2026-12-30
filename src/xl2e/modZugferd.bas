Attribute VB_Name = "modZugferd"
'==============================================================================
' ZUGFeRD erzeugen: PDF bereitstellen (modProdukt.QuellPdfErstellen),
' XML per Smart Tools einbetten und validieren
'
' Die eigentliche Erzeugung übernimmt ein Adapter (Blatt Einstellungen,
' "E-Rechnung-Adapter"):
'   STUB        modAdapterStub: lässt die PDF unverändert und schreibt die Daten als XML
'               daneben. KEINE gültige E-Rechnung, nur zum Testen des Ablaufs.
'   SMARTTOOLS  modAdapterSmartTools: Smart-Tools-Bibliothek, Profil EN16931
'
' Serienlauf (ab PDF2E 1.65.0 / XL2E 1.57.0 / TXT2E 1.37.0, Frank 30.12.2026): Das
' Stapelfenster erzeugt für mehrere markierte Rechnungen nacheinander die E-Rechnung
' (modStapel.StapelMarkierteErzeugen). Dann ruft es ZugferdErzeugenSerie auf: derselbe
' Ablauf, aber ohne Meldungen und Rückfragen je Rechnung. Was sonst eine Meldung wäre,
' wird als Grund zurückgegeben und erscheint am Ende in der Übersicht. Eine Frage
' (EDIFACT-Empfänger, Datei überschreiben mit Rückfrage) gilt im Serienlauf als Nein.
'==============================================================================
Option Explicit

Public Const SERIE_ERZEUGT As Long = 0
Public Const SERIE_UEBERSPRUNGEN As Long = 1
Public Const SERIE_FEHLGESCHLAGEN As Long = 2

Private mSerie As Boolean           ' Serienlauf: keine Meldungen, Grund merken
Private mSerieArt As Long           ' SERIE_ERZEUGT, SERIE_UEBERSPRUNGEN, SERIE_FEHLGESCHLAGEN
Private mSerieGrund As String
Private mSerieErsetzen As Boolean   ' Serienlauf: vorhandene E-Rechnung ersetzen (Anwender hat "erneut erzeugen" bestätigt)

Public Sub ZugferdErzeugen()
    If Not AktionBeginnen("E-Rechnung erzeugen") Then Exit Sub
    On Error GoTo Fehler
    ZugferdErzeugenAblauf
    ExcelZuruecksetzen
    AktionBeenden
    Exit Sub
Fehler:
    AktionFehler "E-Rechnung erzeugen"
End Sub

' Serienlauf aus dem Stapelfenster für die Rechnung im Blatt Rechnung: Rückgabe
' SERIE_ERZEUGT, SERIE_UEBERSPRUNGEN oder SERIE_FEHLGESCHLAGEN, grund = Text für
' die Übersicht (leer bei Erfolg, "Testlauf (STUB)" beim Testadapter)
Public Function ZugferdErzeugenSerie(ByRef grund As String, Optional ByVal ersetzen As Boolean = False) As Long
    mSerie = True
    mSerieErsetzen = ersetzen
    mSerieArt = SERIE_UEBERSPRUNGEN
    mSerieGrund = ""
    On Error GoTo Fehler
    ZugferdErzeugenAblauf
    mSerie = False
    grund = mSerieGrund
    ZugferdErzeugenSerie = mSerieArt
    Exit Function
Fehler:
    mSerie = False
    grund = FehlerMitHinweis(Err.Number, Err.Description)
    ZugferdErzeugenSerie = SERIE_FEHLGESCHLAGEN
    On Error Resume Next
    Protokoll "Fehler", "E-Rechnung erzeugen: " & grund
End Function

' Meldung zeigen bzw. im Serienlauf nur den kurzen Grund merken
Private Sub Melden(ByVal text As String, ByVal stil As VbMsgBoxStyle, ByVal kurz As String, _
                   Optional ByVal art As Long = SERIE_UEBERSPRUNGEN)
    If mSerie Then
        mSerieArt = art
        mSerieGrund = kurz
    Else
        MsgBox text, stil, TOOL_NAME
    End If
End Sub

Private Sub ZugferdErzeugenAblauf()
    Dim quelle As String, ziel As String, adapter As String, info As String, ordner As String, datei As String
    Dim fremd As Boolean
    Dim nr As Long, txt As String, arbeit As String

    If Not RechnungPruefen() Then
        Melden "Die Prüfung meldet Fehler. Bitte das Blatt 'Protokoll' ansehen.", vbExclamation, "Prüfung meldet Fehler"
        If Not mSerie Then ThisWorkbook.Worksheets(BLATT_PROTOKOLL).Activate
        Exit Sub
    End If
    If OhneERechnung() Then
        Melden "Interner Beleg (Kundennummer " & Feld("f_KundenNr").Value & " in der Einstellung 'Kundennummern ohne E-Rechnung'): " & _
               "keine E-Rechnung nötig.", vbInformation, "interner Beleg, keine E-Rechnung nötig"
        Exit Sub
    End If
    If BelegOhneBetrag() Then
        Melden "Beleg ohne berechnete Positionen mit Rechnungsbetrag 0,00 (z. B. nur Rücknahme von Leihgeräten): " & _
               "keine E-Rechnung nötig.", vbInformation, "Beleg ohne Betrag, keine E-Rechnung nötig"
        Exit Sub
    End If
    If KleinbetragOhneKaeufer() Then
        Melden "Bei dieser Barrechnung fehlen die Angaben zum Käufer. Wenn diese ergänzt werden " & _
               "(Name, Straße, PLZ, Ort im Blatt Rechnung), kann eine E-Rechnung erzeugt werden." & vbLf & vbLf & _
               "Nötig ist sie nicht: Kleinbetragsrechnung bis " & KLEINBETRAG_GRENZE & " EUR.", _
               vbInformation, "Barrechnung ohne Käufer, keine E-Rechnung nötig"
        Exit Sub
    End If

    If PerEDI() Then
        If mSerie Then
            Melden "", vbInformation, "Empfänger bekommt EDIFACT aus BSI (Vorgabe EDI), keine ZUGFeRD-Datei nötig"
            Exit Sub
        End If
        If MsgBox("Dieser Empfänger bekommt die Rechnung per EDIFACT aus BSI (Vorgabe EDI im Blatt 'Empfaenger'). " & _
                  "Eine ZUGFeRD-Datei ist nicht nötig." & vbLf & vbLf & "Trotzdem erzeugen?", _
                  vbYesNo + vbQuestion + vbDefaultButton2, TOOL_NAME) <> vbYes Then Exit Sub
    End If

    adapter = UCase$(Trim$(EinstellungOderLeer("E-Rechnung-Adapter")))
    If adapter <> "STUB" And adapter <> "SMARTTOOLS" Then        ' vorab, nicht erst nach dem PDF (ab 1.61.6)
        Melden "Im Blatt 'Einstellungen' steht in der Zeile 'E-Rechnung-Adapter' " & _
               IIf(Len(adapter) = 0, "kein Wert", "'" & adapter & "'") & "." & vbLf & vbLf & _
               "Erlaubt sind SMARTTOOLS (echte E-Rechnung) oder STUB (Testlauf ohne Smart Tools).", vbExclamation, _
               "Einstellung 'E-Rechnung-Adapter' fehlt oder ist ungültig", SERIE_FEHLGESCHLAGEN
        Exit Sub
    End If
    quelle = PfadBereinigt(CStr(Feld("f_Quelldatei").Value))
    If Not DateiVorhanden(quelle) Then
        Melden "Die eingelesene Rechnung ist nicht mehr vorhanden:" & vbLf & IIf(Len(quelle) > 0, quelle, "(kein Pfad im Feld Quelldatei)") & vbLf & vbLf & _
               "Wurde sie verschoben, umbenannt oder ist das Laufwerk nicht erreichbar? Bitte die Rechnung neu einlesen.", _
               vbExclamation, "Datei der Rechnung nicht gefunden", SERIE_FEHLGESCHLAGEN
        Exit Sub
    End If
    ' Ausgabeordner vorab prüfen (fehlt, nicht erreichbar, keine Schreibrechte): XL2E meldete
    ' sonst nur "Das Dokument wurde nicht gespeichert" (Excel-PDF-Export)
    ordner = PfadEinstellung("Ausgabeordner")
    If mSerie Then                  ' Serienlauf: Ordner prüft modStapel einmal vorab, hier nur ohne Meldung
        If Not OrdnerVorhanden(ordner) Then
            Melden "", vbExclamation, "Ausgabeordner nicht erreichbar: " & ordner, SERIE_FEHLGESCHLAGEN
            Exit Sub
        End If
    ElseIf Not OrdnerBereit(ordner, "Ausgabeordner") Then
        Exit Sub
    End If
    datei = DateinameBereinigt(CStr(Feld("f_RechNr").Value) & Einstellung("Dateinamenszusatz"))
    If Len(DateinameBereinigt(CStr(Feld("f_RechNr").Value))) = 0 Then
        Melden "Die Rechnung hat keine Rechnungsnummer (Blatt Rechnung). Ohne sie kann kein Dateiname gebildet werden.", vbExclamation, _
               "keine Rechnungsnummer"
        Exit Sub
    End If
    If datei <> Trim$(CStr(Feld("f_RechNr").Value) & Einstellung("Dateinamenszusatz")) Then
        Protokoll "Info", "Dateiname ohne unzulässige Zeichen: " & datei
    End If
    ' REWE (e-documents@rewe-group.com): Name der Rechnungs-PDF muss mit "Dokument" beginnen
    If EmpfaengerVorgabe() = "REWE" And LCase$(Left$(datei, 8)) <> "dokument" Then
        datei = "Dokument_" & datei
        Protokoll "Info", "REWE: Dateiname beginnt mit 'Dokument' (Vorgabe von REWE): " & datei
    End If
    ziel = ordner & IIf(Right$(ordner, 1) = "\", "", "\") & datei
    If adapter = "STUB" Then ziel = ziel & "_STUB"
    ziel = ziel & ".pdf"
    On Error GoTo Fehler
    If DateiVorhanden(ziel) Then
        info = VerarbeitungInfo(CStr(Feld("f_RechNr").Value), fremd)    ' Mehrplatz: wer hat sie erzeugt?
        If Len(info) = 0 And DatenAktiv() Then info = "Herkunft der Datei unbekannt.": fremd = True
        If ErzeugtRueckfrage(fremd) And mSerie And Not mSerieErsetzen Then   ' Serienlauf: nicht still überschreiben
            Melden "", vbInformation, "E-Rechnung gibt es schon (" & Mid$(ziel, InStrRev(ziel, "\") + 1) & "), zum Überschreiben einzeln erzeugen"
            Exit Sub
        ElseIf ErzeugtRueckfrage(fremd) And Not mSerie Then    ' Einstellung "Rückfrage bei erzeugter Rechnung"
            If MsgBox("Die Datei existiert bereits:" & vbLf & ziel & vbLf & vbLf & IIf(Len(info) > 0, info & vbLf & vbLf, "") & _
                      "Überschreiben?", vbYesNo + vbQuestion + vbDefaultButton2, TOOL_NAME) <> vbYes Then Exit Sub
        Else
            Protokoll "Info", "Vorhandene Datei wird ersetzt: " & ziel & IIf(Len(info) > 0, " (" & info & ")", "")
        End If
        DateiLoeschen ziel          ' wartet, falls die Datei auf dem Netzlaufwerk noch gesperrt ist
    End If

    ' Ab 1.30.0 / 1.19.0: erst unter einem Arbeitsnamen ("~<Name>_in_Arbeit.pdf")
    ' erzeugen und erst nach erfolgreicher Prüfung umbenennen. Bricht etwas ab
    ' (Fehler, Excel-Absturz), liegt nie eine halbfertige E-Rechnung unter dem
    ' richtigen Namen im Ausgabeordner, die versehentlich verschickt werden könnte.
    arbeit = OrdnerVonPfad(ziel) & IIf(Right$(OrdnerVonPfad(ziel), 1) = "\", "", "\") & "~" & _
             Left$(Mid$(ziel, InStrRev(ziel, "\") + 1), Len(Mid$(ziel, InStrRev(ziel, "\") + 1)) - 4) & "_in_Arbeit.pdf"
    If DateiVorhanden(arbeit) Then DateiLoeschen arbeit            ' Rest eines abgebrochenen Laufs
    QuellPdfErstellen quelle, arbeit ' PDF2E: Kopie der Original-PDF, XL2E: PDF aus der Excel-Rechnung
    Select Case adapter
        Case "STUB": StubEinbetten arbeit
        Case "SMARTTOOLS": SmartToolsEinbetten arbeit
        Case Else: Err.Raise vbObjectError + 30, , "Unbekannter E-Rechnung-Adapter '" & adapter & "' (Blatt Einstellungen)."
    End Select
    ' Kontrolle: Datei muss danach noch da sein (Netzlaufwerk, Virenscanner)
    If Not DateiVorhanden(arbeit) Then Err.Raise vbObjectError + 31, , "Die E-Rechnung ist nach dem Speichern nicht mehr im Zielordner. " & _
        "Vermutlich hat ein anderes Programm (Virenscanner, Synchronisation) sie entfernt oder gesperrt."
    DateiUmbenennen arbeit, ziel
    If adapter = "STUB" Then
        If DateiVorhanden(arbeit & ".daten.xml") Then DateiUmbenennen arbeit & ".daten.xml", ziel & ".daten.xml"
    End If
    arbeit = ""                     ' fertig: im Fehlerfall nichts mehr löschen
    If Not DateiVorhanden(ziel) Then Err.Raise vbObjectError + 31, , "Die E-Rechnung ist nach dem Umbenennen nicht mehr im Zielordner. " & _
        "Vermutlich hat ein anderes Programm (Virenscanner, Synchronisation) sie entfernt oder gesperrt."
    Protokoll "Info", "Gespeichert: " & ziel & " (" & Format$(FileLen(ziel), "#,##0") & " Byte)"
    Feld("f_Ausgabedatei").Value = ziel
    Protokoll "Info", "ZUGFeRD erzeugt: " & ziel
    VerarbeitungErzeugt CStr(Feld("f_RechNr").Value), quelle, ziel, CStr(Feld("f_KName").Value), _
                        Zahlbetrag(), IIf(adapter = "STUB", "Test (STUB)", "erzeugt")
    ProduktAufruf "StapelErzeugt"           ' TXT2E: Stapelfenster nachführen (modStapel)
    ' Erfolgsmeldung nur mit Einstellung "Meldung nach E-Rechnung erzeugen" = Ja
    ' (ab PDF2E 1.44.0 / XL2E 1.35.0 / TXT2E 1.17.0), sonst nur Statusleiste und
    ' Protokoll. Ein Testlauf (STUB) meldet sich immer.
    Application.StatusBar = TOOL_NAME & ": E-Rechnung erzeugt: " & Mid$(ziel, InStrRev(ziel, "\") + 1)
    If mSerie Then
        mSerieArt = SERIE_ERZEUGT
        mSerieGrund = IIf(adapter = "STUB", "Testlauf (STUB), keine gültige E-Rechnung", "")
    ElseIf adapter = "STUB" Then
        MsgBox "TESTLAUF (Stub) - keine gültige E-Rechnung:" & vbLf & ziel, vbInformation, TOOL_NAME
    ElseIf LCase$(Trim$(EinstellungOderLeer("Meldung nach E-Rechnung erzeugen"))) = "ja" Then
        MsgBox "ZUGFeRD-Rechnung erzeugt:" & vbLf & ziel, vbInformation, TOOL_NAME
    End If
    Exit Sub

Fehler:
    nr = Err.Number: txt = Err.Description
    Resume Aufraeumen               ' Fehlerbehandlung beenden, damit Aufräumen keinen zweiten Laufzeitfehler auslöst
Aufraeumen:
    If nr = 70 Or nr = 75 Then
        txt = txt & " (Fehler " & nr & "). Die Datei ist vermutlich noch geöffnet oder wird gerade gelöscht " & _
            "(PDF-Anzeige, Explorer-Vorschau, Virenscanner, Excel selbst). Bitte einige Sekunden warten und erneut versuchen; " & _
            "hilft das nicht, Excel ganz schließen und neu starten."
    Else
        txt = FehlerMitHinweis(nr, txt)
    End If
    If Len(ziel) > 0 And InStr(txt, ziel) = 0 Then txt = txt & vbLf & "Datei: " & ziel
    Protokoll "Fehler", txt
    On Error Resume Next
    ' Nur die unfertige Arbeitsdatei löschen. Ist die E-Rechnung schon fertig
    ' umbenannt (arbeit leer), bleibt sie erhalten.
    If Len(arbeit) > 0 Then
        DateiLoeschen arbeit
        DateiLoeschen arbeit & ".daten.xml"
    End If
    On Error GoTo 0
    Melden "Erzeugen fehlgeschlagen:" & vbLf & txt, vbExclamation, txt, SERIE_FEHLGESCHLAGEN
End Sub
