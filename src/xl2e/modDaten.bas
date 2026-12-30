Attribute VB_Name = "modDaten"
'==============================================================================
' Datenschicht: Stammdaten und Verarbeitungsprotokoll im Access-Backend (.accdb)
'
' Grundsatz: Die Blätter (Einstellungen, Mailvorlage, Brauerei, Bankkonten,
' Zahlungskonditionen, Empfaenger, Pfandartikel) bleiben die Oberfläche, das
' Backend ist der Speicher. Die Programmmappe kann daher bei einem Update
' einfach ersetzt werden. Platzbezogene Werte (Backend-Pfad, pdftotext-Pfad)
' stehen im Blatt "Arbeitsplatz"; die Starter-Mappe schreibt sie bei jedem
' Start. Ist "Backend-Pfad" leer, arbeitet das Programm wie bis 1.6.0 nur mit
' den Blättern (Rückfall).
'
'   Laden     beim Aktivieren eines Stammdatenblatts und vor jedem Einlesen
'   Ändern    sofort pro Zeile (Workbook_SheetChange), Konfliktprüfung über
'             den Änderungszähler Rev: UPDATE ... WHERE ID = x AND Rev = y
'   Löschen   nur über "Datensatz löschen" (Kontextmenü der Zelle)
'
' Rechts neben den Datenspalten stehen je Blatt vier Verwaltungsspalten:
' "Geändert am", "Geändert von", ID und Rev (ID und Rev ausgeblendet).
'
' Das Backend wird beim ersten Start angelegt (mit dem Inhalt der Blätter
' vorbelegt) und bei einer neuen Schema-Version automatisch migriert. Die
' Schema-Version steht in der Tabelle Systeminfo und ist unabhängig von der
' Programmversion.
'
' Zugriff per DAO mit später Bindung (kein Verweis nötig). Voraussetzung ist
' die Access-Datenbank-Engine (ACE) in der Bitness von Office.
'==============================================================================
Option Explicit

Public Const SCHEMA_VERSION As Long = 9                ' 2 = Empfaenger.ZRNummer (1.10.0), 3 = Tabelle Lieferorte (1.12.0),
                                                       ' 4 = Empfaenger.WEGLN (1.13.0), 5 = Empfaenger.KGLN (1.16.0),
                                                       ' 6 = Empfaenger.KIBAN (XL2E 1.44.0 / PDF2E 1.52.0),
                                                       ' 7 = Lieferorte.Strasse/PLZ/Ort/Land (XL2E 1.45.0 / PDF2E 1.53.0),
                                                       ' 8 = Empfaenger.StNr (PDF2E 1.55.0 / XL2E 1.47.0 / TXT2E 1.27.0),
                                                       ' 9 = Empfaenger.GSMail (PDF2E 1.58.0 / XL2E 1.50.0 / TXT2E 1.30.0)
' Kleinste Schema-Version eines Programms, das ein so umgestelltes Backend noch
' nutzen darf. Bleibt gleich, solange Umstellungen nur Tabellen/Felder ergänzen
' (ältere Programme ignorieren neue Felder). Erst eine nicht abwärtsverträgliche
' Umstellung erhöht den Wert; dann sperrt das Backend ältere Programme.
Public Const SCHEMA_MIN_LESEN As Long = 1
Private Const DB_SPRACHE As String = ";LANGID=0x0409;CP=1252;COUNTRY=0"   ' dbLangGeneral
Private Const DB_VERSION120 As Long = 128                                ' dbVersion120 (.accdb)
Private Const DB_OPEN_DYNASET As Long = 2
Private Const DB_FAIL_ON_ERROR As Long = 128
Private Const DATENSATZ_MENUE As String = "Datensatz löschen (Datenbank)"
' Sortierung der Blätter Empfaenger, Pfandartikel und Zahlungskonditionen beim Laden (ab PDF2E 1.56.0 / XL2E 1.48.0 / TXT2E 1.28.0)
Private Const EINST_SORT_EMPF As String = "Empfänger sortieren nach"
Private Const EINST_SORT_PFAND As String = "Pfandartikel sortieren nach"
Private Const EINST_SORT_KOND As String = "Zahlungskonditionen sortieren nach"
Private Const ZEILE_PASST_NICHT As String = "Die Zeile passt nicht zum gespeicherten Datensatz (Inhalt und Verwaltungsspalten sind verschoben). " & _
    "Die Änderung wurde NICHT gespeichert." & vbLf & vbLf & "Das Blatt zeigt jetzt den gespeicherten Stand. Bitte die Änderung bei Bedarf erneut eingeben."
Private Const EINST_SORT_EINST As String = "Einstellungen sortieren nach"   ' ab PDF2E 1.57.0 / XL2E 1.49.0 / TXT2E 1.29.0

Private mEngine As Object
Private mIntern As Boolean              ' True = Blatt wird vom Programm geschrieben
Private mSammeln As Boolean             ' True = Hinweise beim Speichern nur zählen (Stapel-Vorprüfung, ab 1.61.10)
Private mGesammelt As Long              ' Anzahl gesammelter Hinweise
Private mGesammeltErster As String      ' erster gesammelter Hinweis (für die Sammelmeldung)
Private mBackendRoh As String           ' Backend-Pfad wie eingetragen (Zwischenspeicher BackendPfad)
Private mBackendPfad As String          ' daraus ermittelter Dateipfad

'------------------------------------------------------------------------------
' Tabellenbeschreibung: Blatt, Tabelle, Felder (Name:Typ, erste = Schlüssel)
' Typen: T = Text (255), M = Langtext, N = Zahl,
'        A = Arbeitsplatz (Computername; leer im Blatt = "*" im Backend = alle Plätze)
'------------------------------------------------------------------------------
Private Function Tabellen() As Variant
    Tabellen = Array("Einstellungen", "Mailvorlage", "Brauerei", "Bankkonten", "Zahlungskonditionen", "Empfaenger", "Pfandartikel", _
                     BLATT_LIEFERORTE)
End Function

Private Function Felder(ByVal tabelle As String) As Variant
    Select Case tabelle
        Case "Einstellungen":       Felder = Array("Einstellung:T", "Wert:T", "Hinweis:M", "Arbeitsplatz:A")
        Case "Mailvorlage":         Felder = Array("Feld:T", "Inhalt:M", "Hinweis:M")
        Case "Brauerei":            Felder = Array("Angabe:T", "Wert:T", "Hinweis:M")
        Case "Bankkonten":          Felder = Array("Bezeichnung:T", "Kontoinhaber:T", "IBAN:T", "BIC:T", "Standard:T")
        Case "Zahlungskonditionen": Felder = Array("Bezeichnung:T", "Zahlungstext:M", "ZielTage:N", "Standard:T")
        Case "Empfaenger":          Felder = Array("Schluessel:T", "Kundenname:T", "EMail:T", "UStId:T", "Konto:T", _
                                                   "Kondition:T", "Bemerkung:M", "Vorgaben:T", "ZRNummer:T", "WEGLN:T", "KGLN:T", "KIBAN:T", "StNr:T", "GSMail:T")
        Case "Pfandartikel":        Felder = Array("LeergutNr:T", "Bezeichnung:T", "GTIN:T", "Bemerkung:M")
        Case BLATT_LIEFERORTE:      Felder = Array("Lieferort:T", "Name:T", "GLN:T", "Bemerkung:M", "Strasse:T", "PLZ:T", "Ort:T", "Land:T")
        Case Else:                  Felder = Empty
    End Select
End Function

' Erste Verwaltungsspalte (Geändert am). Mailvorlage: Spalte E ist die
' Absender-Auswahlliste aus Outlook, daher dort erst ab Spalte H.
Private Function MetaSpalte(ByVal tabelle As String) As Long
    If tabelle = "Mailvorlage" Then MetaSpalte = 8 Else MetaSpalte = UBound(Felder(tabelle)) + 2
End Function

' Felder des eindeutigen Index: Schlüssel, bei Einstellungen zusätzlich der Arbeitsplatz
Private Function IndexFelder(ByVal tabelle As String) As String
    IndexFelder = "[" & FeldName(Felder(tabelle)(0)) & "]"
    If tabelle = "Einstellungen" Then IndexFelder = IndexFelder & ", [Arbeitsplatz]"
End Function

' Überschrift einer Spalte im Blatt, wenn sie vom Feldnamen im Backend abweicht
' (ab PDF2E 1.64.4 / XL2E 1.56.4 / TXT2E 1.36.4): BlattLaden setzt bei leerer
' Überschrift oder Überschrift = Feldname (ältere Versionen) diesen Text, damit
' der Anwender keine internen Namen wie KIBAN oder StNr sieht.
Private Function SpaltenTitel(ByVal blatt As String, ByVal feld As String) As String
    SpaltenTitel = feld
    Select Case blatt & "|" & feld
        Case "Empfaenger|Schluessel":  SpaltenTitel = "Kundennr."
        Case "Empfaenger|Kundenname":  SpaltenTitel = "Name"
        Case "Empfaenger|EMail":       SpaltenTitel = "E-Mail Rechnung"
        Case "Empfaenger|UStId":       SpaltenTitel = "USt-IdNr."
        Case "Empfaenger|Konto":       SpaltenTitel = "Vorgabe Bankkonto"
        Case "Empfaenger|Kondition":   SpaltenTitel = "Vorgabe Zahlungskondition"
        Case "Empfaenger|ZRNummer":    SpaltenTitel = "ZR-Nummer"
        Case "Empfaenger|WEGLN":       SpaltenTitel = "Warenempfänger-GLN"
        Case "Empfaenger|KGLN":        SpaltenTitel = "Käufer-GLN"
        Case "Empfaenger|KIBAN":       SpaltenTitel = "Kunden-IBAN"
        Case "Empfaenger|StNr":        SpaltenTitel = "Steuernummer"
        Case "Empfaenger|GSMail":      SpaltenTitel = "E-Mail Gutschrift"
        Case BLATT_LIEFERORTE & "|Strasse": SpaltenTitel = "Straße"
    End Select
End Function

' Überschrift in BlattLaden setzen? Nur wenn sie leer ist oder noch den internen
' Feldnamen trägt und der Titel davon abweicht (sonst änderte sich nichts).
Private Function UeberschriftNachziehen(ByVal alt As String, ByVal feld As String, ByVal titel As String) As Boolean
    If Len(alt) = 0 Then UeberschriftNachziehen = True: Exit Function
    UeberschriftNachziehen = (alt = feld And alt <> titel)
End Function

Private Function FeldName(ByVal f As Variant) As String
    FeldName = Split(CStr(f), ":")(0)
End Function

Private Function FeldTyp(ByVal f As Variant) As String
    FeldTyp = Split(CStr(f), ":")(1)
End Function

Private Function IstDatenblatt(ByVal blatt As String) As Boolean
    Dim t As Variant
    For Each t In Tabellen()
        If t = blatt Then IstDatenblatt = True: Exit Function
    Next t
End Function

'------------------------------------------------------------------------------
' Öffentliche Abfragen
'------------------------------------------------------------------------------
Public Function DatenAktiv() As Boolean
    DatenAktiv = Len(BackendPfad()) > 0
End Function

' Dateipfad des Backends. Steht in "Backend-Pfad" nur ein Ordner, gilt
' <Ordner>\<TOOL_NAME>_Daten.accdb; fehlt die Endung, wird .accdb angehängt
' (so legt DAO die Datei ohnehin an; sonst danach Fehler 3051 beim Öffnen).
Public Function BackendPfad() As String
    Dim roh As String, datei As String
    roh = PfadBereinigt(EinstellungOderLeer("Backend-Pfad"))
    If roh <> mBackendRoh Or Len(mBackendPfad) = 0 Then
        mBackendRoh = roh
        mBackendPfad = roh
        If Len(roh) > 0 Then
            If OrdnerVorhanden(roh) Then
                mBackendPfad = roh & IIf(Right$(roh, 1) = "\", "", "\") & TOOL_NAME & "_Daten.accdb"
            Else
                datei = Mid$(roh, InStrRev(roh, "\") + 1)
                If InStr(datei, ".") = 0 Then mBackendPfad = roh & ".accdb"
            End If
        End If
    End If
    BackendPfad = mBackendPfad
End Function

Public Function Benutzer() As String
    Benutzer = Environ$("USERNAME")
End Function

Public Function Rechner() As String
    Rechner = Environ$("COMPUTERNAME")
End Function

'------------------------------------------------------------------------------
' Verbindung
'------------------------------------------------------------------------------
Private Function Engine() As Object
    If mEngine Is Nothing Then
        On Error Resume Next
        Set mEngine = CreateObject("DAO.DBEngine.120")
        On Error GoTo 0
        If mEngine Is Nothing Then
            Err.Raise vbObjectError + 60, , "Die Access-Datenbank-Engine (DAO.DBEngine.120) ist auf diesem Rechner " & _
                      "nicht verfügbar. Ohne sie kann das Backend nicht genutzt werden " & _
                      "(Einstellung 'Backend-Pfad' leeren = Betrieb nur mit den Blättern)."
        End If
    End If
    Set Engine = mEngine
End Function

Private Function DbOeffnen(Optional ByVal exklusiv As Boolean = False) As Object
    Set DbOeffnen = Engine().OpenDatabase(BackendPfad(), exklusiv, False)
End Function

'------------------------------------------------------------------------------
' Programmstart: Backend prüfen, anlegen, migrieren, sichern
' Aufruf aus AnwendungStart. Fehler werden gemeldet, der Start geht weiter.
'------------------------------------------------------------------------------
Public Sub DatenStart()
    Dim pfad As String, schritt As String, txt As String
    CodeEinstellungenBlatt              ' neue Einstellungszeilen (z. B. Sortierung) auch ohne neue Mappe
    If Not DatenAktiv() Then Exit Sub
    pfad = BackendPfad()
    On Error GoTo Fehler
    If pfad <> PfadBereinigt(EinstellungOderLeer("Backend-Pfad")) Then
        Protokoll "Info", "Backend-Pfad '" & PfadBereinigt(EinstellungOderLeer("Backend-Pfad")) & _
                  "' ist ein Ordner bzw. ohne Endung. Verwendet wird: " & pfad & _
                  " (vollständigen Dateinamen eintragen, dann entfällt dieser Hinweis)."
    End If

    schritt = "Backend-Ordner prüfen"
    If Not PfadGueltig(pfad) Then
        Err.Raise vbObjectError + 61, , "Der Backend-Pfad ist kein gültiger Pfad (erwartet z. B. F:\PDF2E\Daten\PDF2E_Daten.accdb): " & pfad
    End If
    If Not OrdnerExistiert(OrdnerVon(pfad)) Then
        If Not LaufwerkErreichbar(pfad) Then
            Err.Raise vbObjectError + 61, , "Das Laufwerk bzw. die Netzwerkfreigabe des Backends ist nicht erreichbar " & _
                      "(Netzlaufwerk verbunden?): " & OrdnerVon(pfad)
        End If
        Err.Raise vbObjectError + 61, , "Der Ordner des Backends fehlt: " & OrdnerVon(pfad) & vbLf & _
                  "Bitte den Ordner anlegen oder den Backend-Pfad (Starter-Mappe bzw. Blatt Arbeitsplatz) korrigieren."
    End If

    If Not DateiVorhanden(pfad) Then
        schritt = "Backend anlegen"
        BackendAnlegen
    Else
        schritt = "Schema-Version prüfen und Backend umstellen"
        SchemaSicherstellen
    End If

    schritt = "Neue Einstellungen der Programmversion übernehmen"
    CodeEinstellungenBackend            ' zuerst: bekannte Einstellungen mit Vorgabewert, nicht mit Werten der Mappe
    NachUpdateErgaenzen
    VeralteteEinstellungenEntfernen
    schritt = "Einstellungen und Brauerei laden"
    BlattLaden "Einstellungen"              ' gemeinsame Einstellungen aus dem Backend
    BlattLaden "Brauerei"                   ' Lizenznehmer im Splash
    TagessicherungPruefen
    Exit Sub

Fehler:
    txt = FehlerMitHinweis(Err.Number, Err.Description)
    Protokoll "Fehler", "Backend (" & schritt & "): " & txt
    MsgBox "Problem mit dem Backend:" & vbLf & txt & vbLf & vbLf & _
           "Schritt: " & schritt & vbLf & _
           "Backend: " & pfad, vbExclamation, TOOL_NAME
End Sub

' Schema-Version des Backends prüfen und bei Bedarf migrieren. Läuft beim Start
' und vor jedem Laden der Stammdaten: Wurden neue Module importiert, ohne die
' Mappe neu zu öffnen, fehlt sonst z. B. die Spalte ZRNummer (DAO-Fehler 3265
' "Element in dieser Auflistung nicht gefunden").
Private Sub SchemaSicherstellen()
    Dim db As Object, ver As Long, vollstaendig As Boolean, minLesen As Long
    Set db = DbOeffnen()
    ver = CLng(Val(SysWert(db, "SchemaVersion")))
    minLesen = CLng(Val(SysWert(db, "SchemaMinLesen")))     ' fehlt = 0: Backend einer älteren Version, verträglich
    If ver = SCHEMA_VERSION Then vollstaendig = StrukturVollstaendig(db)
    db.Close
    Set db = Nothing
    If ver = SCHEMA_VERSION And Not vollstaendig Then
        BackendMigrieren ver                ' nur Abgleich: fehlende Tabellen/Felder ergänzen
    ElseIf ver > SCHEMA_VERSION Then
        ' Neueres Backend (z. B. nach Rückkehr zu einer Vorversion): weiterarbeiten,
        ' solange die neuere Version es als abwärtsverträglich gekennzeichnet hat
        If minLesen > SCHEMA_VERSION Then
            Err.Raise vbObjectError + 62, , "Das Backend wurde von einer neueren " & TOOL_NAME & "-Version umgestellt (Schema-Version " & ver & _
                      ") und kann mit dieser Version (Schema-Version " & SCHEMA_VERSION & ") nicht mehr genutzt werden. " & _
                      "Bitte " & TOOL_NAME & " über die Starter-Mappe neu starten, damit die aktuelle Version geladen wird."
        End If
    ElseIf ver < SCHEMA_VERSION Then
        BackendMigrieren ver
    End If
End Sub

Private Sub BackendAnlegen()
    Dim db As Object
    On Error GoTo Fehler
    Set db = Engine().CreateDatabase(BackendPfad(), DB_SPRACHE, DB_VERSION120)
    db.Execute "CREATE TABLE Systeminfo ([Schluessel] TEXT(50) CONSTRAINT pk_Systeminfo PRIMARY KEY, [Wert] TEXT(255))", DB_FAIL_ON_ERROR
    SchemaSchritt db, 1
    SysSetzen db, "SchemaVersion", CStr(SCHEMA_VERSION)
    SysSetzen db, "SchemaMinLesen", CStr(SCHEMA_MIN_LESEN)
    SysSetzen db, "Stand", Format$(Now, "yyyy-mm-dd hh:nn:ss")
    SysSetzen db, "Programmversion", TOOL_NAME & " " & TOOL_VERSION
    SysSetzen db, "Angelegt", Format$(Now, "yyyy-mm-dd hh:nn:ss") & " von " & Benutzer() & " (" & Rechner() & ")"
    db.Close
    Set db = Nothing
    ImportAusMappe ThisWorkbook, True, Tabellen()
    Protokoll "Info", "Backend angelegt und mit den Daten der Arbeitsmappe vorbelegt: " & BackendPfad()
    MsgBox "Das Backend wurde neu angelegt und mit den Stammdaten dieser Arbeitsmappe vorbelegt:" & vbLf & _
           BackendPfad(), vbInformation, TOOL_NAME
    Exit Sub
Fehler:
    Dim nr As Long, txt As String
    nr = Err.Number: txt = Err.Description
    If Not db Is Nothing Then db.Close
    ' Zwei Plätze starten gleichzeitig: der zweite findet die Datei schon vor
    If DateiVorhanden(BackendPfad()) And nr = 3204 Then Exit Sub
    Err.Raise nr, , "Backend konnte nicht angelegt werden: " & txt
End Sub

' Nach einem Programmupdate: Einstellungen und Mailvorlage-Einträge, die die
' neue Programmmappe mitbringt und die im Backend noch fehlen, übernehmen.
' Vorhandene Werte bleiben unverändert (die Werte des Kunden gelten).
Private Sub NachUpdateErgaenzen()
    Dim db As Object, v As String
    Set db = DbOeffnen()
    v = SysWert(db, "Programmversion")
    db.Close
    If v = TOOL_NAME & " " & TOOL_VERSION Then Exit Sub
    ImportAusMappe ThisWorkbook, False, Array("Einstellungen", "Mailvorlage")
    Set db = DbOeffnen()
    SysSetzen db, "Programmversion", TOOL_NAME & " " & TOOL_VERSION
    db.Close
End Sub

' Einstellungen, die das Programm nicht mehr nutzt (ab 1.7.0 fest im Code)
Private Sub VeralteteEinstellungenEntfernen()
    Dim db As Object
    On Error Resume Next
    Set db = DbOeffnen()
    db.Execute "DELETE FROM Einstellungen WHERE [Einstellung] IN ('Entwickler', 'Firma', 'Kontakt')"
    db.Close
End Sub

' Migration von Schema-Version "von" auf SCHEMA_VERSION, vorher Sicherung
Private Sub BackendMigrieren(ByVal von As Long)
    Dim db As Object, v As Long
    BackendSichern "vor_Migration"
    On Error Resume Next
    Set db = DbOeffnen(True)
    On Error GoTo 0
    If db Is Nothing Then
        Err.Raise vbObjectError + 63, , "Das Backend muss auf Schema-Version " & SCHEMA_VERSION & " aktualisiert werden. " & _
                  "Dazu dürfen keine anderen Plätze PDF2E geöffnet haben. Bitte dort schließen und erneut starten."
    End If
    On Error GoTo Fehler
    For v = von + 1 To SCHEMA_VERSION
        SchemaSchritt db, v
        SysSetzen db, "SchemaVersion", CStr(v)
    Next v
    StrukturAbgleichen db                   ' Sicherheitsnetz: jede Tabelle, jedes Feld
    SysSetzen db, "SchemaMinLesen", CStr(SCHEMA_MIN_LESEN)
    SysSetzen db, "Stand", Format$(Now, "yyyy-mm-dd hh:nn:ss")
    ' "Programmversion" setzt erst NachUpdateErgaenzen, sonst würden neue Einstellungen nicht übernommen
    db.Close
    On Error GoTo 0
    If von = SCHEMA_VERSION Then
        Protokoll "Info", "Backend: fehlende Tabellen/Felder ergänzt (Schema-Version " & SCHEMA_VERSION & ")."
    Else
        Protokoll "Info", "Backend von Schema-Version " & von & " auf " & SCHEMA_VERSION & " aktualisiert."
    End If
    Exit Sub
Fehler:
    Dim nr As Long, txt As String
    nr = Err.Number: txt = Err.Description
    On Error Resume Next
    db.Close                                ' exklusive Sperre sofort freigeben
    On Error GoTo 0
    Err.Raise nr, , "Umstellung des Backends auf Schema-Version " & SCHEMA_VERSION & ": " & txt
End Sub

' Ein Schritt des Datenmodells. Neue Schritte nur anhängen, nie ändern.
Private Sub SchemaSchritt(ByVal db As Object, ByVal v As Long)
    Dim t As Variant
    Select Case v
        Case 1
            For Each t In Tabellen()
                TabelleSicherstellen db, CStr(t)
            Next t
            If TabelleVorhanden(db, "Verarbeitung") Then Exit Sub
            db.Execute "CREATE TABLE Verarbeitung (ID COUNTER CONSTRAINT pk_Verarbeitung PRIMARY KEY, " & _
                       "RechNr TEXT(50) NOT NULL, Quelldatei TEXT(255), Ausgabedatei TEXT(255), Empfaenger TEXT(255), " & _
                       "Brutto CURRENCY, Status TEXT(30), ErzeugtAm DATETIME, ErzeugtVon TEXT(100), Rechner TEXT(100), " & _
                       "MailAm DATETIME, MailVon TEXT(100))", DB_FAIL_ON_ERROR
            db.Execute "CREATE UNIQUE INDEX ux_Verarbeitung ON Verarbeitung (RechNr)", DB_FAIL_ON_ERROR
        Case 2                                  ' ZR-Nummer des Händlers (G5-Zentralregulierung, BT-10)
            FeldSicherstellen db, "Empfaenger", "ZRNummer:T"
        Case 3                                  ' GLN je Lieferort (Warenempfänger-GLN, BT-71)
            TabelleSicherstellen db, BLATT_LIEFERORTE
        Case 4                                  ' Standard-Warenempfänger-GLN je Empfänger (BT-71)
            FeldSicherstellen db, "Empfaenger", "WEGLN:T"
        Case 5                                  ' Käufer-GLN je Empfänger (BT-46, z. B. Getränke Hoffmann)
            FeldSicherstellen db, "Empfaenger", "KGLN:T"
        Case 6                                  ' IBAN des Kunden für die Lastschrift (BT-91)
            FeldSicherstellen db, "Empfaenger", "KIBAN:T"
        Case 7                                  ' Anschrift je Lieferort (BT-75/77/78/80), pflegbar
            FeldSicherstellen db, BLATT_LIEFERORTE, "Strasse:T"
            FeldSicherstellen db, BLATT_LIEFERORTE, "PLZ:T"
            FeldSicherstellen db, BLATT_LIEFERORTE, "Ort:T"
            FeldSicherstellen db, BLATT_LIEFERORTE, "Land:T"
        Case 8                                  ' Steuernummer des Empfängers (Gutschrift Typ 389, BT-32)
            FeldSicherstellen db, "Empfaenger", "StNr:T"
        Case 9                                  ' eigene Mailadresse für Gutschriften (Typ 389/381)
            FeldSicherstellen db, "Empfaenger", "GSMail:T"
        ' Case 10: künftige Änderungen nur anhängen (idempotent: vorhandene Tabellen/Felder überspringen)
    End Select
End Sub

' Schritte dürfen mehrfach laufen: Ist eine Umstellung früher teilweise gelaufen
' (Tabelle oder Feld schon da, Schema-Version aber nicht hochgesetzt), wird das
' Vorhandene übersprungen statt mit "ist bereits vorhanden" abzubrechen.
Private Sub TabelleSicherstellen(ByVal db As Object, ByVal tabelle As String)
    Dim f As Variant
    If TabelleVorhanden(db, tabelle) Then
        For Each f In Felder(tabelle)
            FeldSicherstellen db, tabelle, CStr(f)
        Next f
        Exit Sub
    End If
    db.Execute TabelleDDL(tabelle), DB_FAIL_ON_ERROR
    db.Execute "CREATE UNIQUE INDEX ux_" & tabelle & " ON [" & tabelle & "] (" & IndexFelder(tabelle) & ")", DB_FAIL_ON_ERROR
    db.TableDefs.Refresh
End Sub

Private Sub FeldSicherstellen(ByVal db As Object, ByVal tabelle As String, ByVal feld As String)
    Dim typ As String
    db.TableDefs.Refresh
    If FeldVorhandenDb(db, tabelle, FeldName(feld)) Then Exit Sub
    Select Case FeldTyp(feld)
        Case "A": typ = "TEXT(100)"
        Case "M": typ = "LONGTEXT"
        Case "N": typ = "DOUBLE"
        Case Else: typ = "TEXT(255)"
    End Select
    db.Execute "ALTER TABLE [" & tabelle & "] ADD COLUMN [" & FeldName(feld) & "] " & typ, DB_FAIL_ON_ERROR
End Sub

' Alle Tabellen und Felder laut Tabellen()/Felder() vorhanden? (nur lesen)
Private Function StrukturVollstaendig(ByVal db As Object) As Boolean
    Dim t As Variant, f As Variant
    For Each t In Tabellen()
        If Not TabelleVorhanden(db, CStr(t)) Then Exit Function
        For Each f In Felder(CStr(t))
            If Not FeldVorhandenDb(db, CStr(t), FeldName(f)) Then Exit Function
        Next f
    Next t
    StrukturVollstaendig = True
End Function

' Fehlende Tabellen und Felder ergänzen. Vorhandenes bleibt unverändert
' (keine Typänderung, kein Löschen oder Umbenennen von Feldern).
Private Sub StrukturAbgleichen(ByVal db As Object)
    Dim t As Variant
    For Each t In Tabellen()
        TabelleSicherstellen db, CStr(t)
    Next t
End Sub

Private Function FeldVorhandenDb(ByVal db As Object, ByVal tabelle As String, ByVal feld As String) As Boolean
    Dim fld As Object
    For Each fld In db.TableDefs(tabelle).Fields
        If StrComp(fld.Name, feld, vbTextCompare) = 0 Then FeldVorhandenDb = True: Exit Function
    Next fld
End Function

Private Function TabelleVorhanden(ByVal db As Object, ByVal tabelle As String) As Boolean
    Dim td As Object
    db.TableDefs.Refresh
    For Each td In db.TableDefs
        If StrComp(td.Name, tabelle, vbTextCompare) = 0 Then TabelleVorhanden = True: Exit Function
    Next td
End Function

Private Function TabelleDDL(ByVal tabelle As String) As String
    Dim s As String, f As Variant
    s = "CREATE TABLE [" & tabelle & "] ([ID] COUNTER CONSTRAINT pk_" & tabelle & " PRIMARY KEY"
    For Each f In Felder(tabelle)
        s = s & ", [" & FeldName(f) & "]"
        Select Case FeldTyp(f)
            Case "T": s = s & " TEXT(255)"
            Case "A": s = s & " TEXT(100) NOT NULL"
            Case "M": s = s & " LONGTEXT"
            Case "N": s = s & " DOUBLE"
        End Select
    Next f
    TabelleDDL = s & ", [Rev] LONG, [GeaendertAm] DATETIME, [GeaendertVon] TEXT(100))"
End Function

Private Function SysWert(ByVal db As Object, ByVal name As String) As String
    Dim rs As Object
    Set rs = db.OpenRecordset("SELECT [Wert] FROM Systeminfo WHERE [Schluessel] = '" & Replace(name, "'", "''") & "'")
    If Not rs.EOF Then SysWert = Nz0(rs.Fields("Wert").Value)
    rs.Close
End Function

Private Sub SysSetzen(ByVal db As Object, ByVal name As String, ByVal wert As String)
    Dim qd As Object
    Set qd = db.CreateQueryDef("", "UPDATE Systeminfo SET [Wert] = [pW] WHERE [Schluessel] = [pN]")
    qd.Parameters("pW").Value = wert
    qd.Parameters("pN").Value = name
    qd.Execute DB_FAIL_ON_ERROR
    If qd.RecordsAffected = 0 Then
        Set qd = db.CreateQueryDef("", "INSERT INTO Systeminfo ([Schluessel], [Wert]) VALUES ([pN], [pW])")
        qd.Parameters("pW").Value = wert
        qd.Parameters("pN").Value = name
        qd.Execute DB_FAIL_ON_ERROR
    End If
End Sub

'------------------------------------------------------------------------------
' Sicherung
'------------------------------------------------------------------------------
' Einmal am Tag (erster Start) eine Kopie in den Backup-Ordner, die ältesten
' über "Backup behalten" (Standard 30) werden gelöscht.
Private Sub TagessicherungPruefen()
    Dim db As Object, letzte As String
    If Len(SicherungsEinstellung("Backup-Ordner")) = 0 Then Exit Sub
    On Error GoTo Fehler
    Set db = DbOeffnen()
    letzte = SysWert(db, "LetzteSicherung")
    db.Close
    Set db = Nothing
    If Left$(letzte, 10) = Format$(Date, "yyyy-mm-dd") Then Exit Sub
    BackendSichern ""
    Exit Sub
Fehler:
    Dim txt As String
    txt = Err.Description
    On Error Resume Next
    If Not db Is Nothing Then db.Close
    Protokoll "Warnung", "Tagessicherung des Backends fehlgeschlagen: " & txt
    MsgBox "Die Tagessicherung des Backends ist fehlgeschlagen:" & vbLf & txt & vbLf & vbLf & _
           "Bitte die Einstellung 'Backup-Ordner' prüfen. Das Arbeiten mit PDF2E ist trotzdem möglich.", _
           vbExclamation, TOOL_NAME
End Sub

' Kopie des Backends in den Backup-Ordner (leer = neben dem Backend, Unterordner Sicherung)
' Ist der Backup-Ordner nicht erreichbar, wird bei einer Sicherung vor der
' Migration (zusatz nicht leer) in den Unterordner Sicherung neben dem Backend
' ausgewichen, damit die Umstellung nicht an der Sicherung scheitert.
Public Sub BackendSichern(ByVal zusatz As String)
    Dim ordner As String, ziel As String, db As Object, fehlerText As String, rueckfall As String
    If Not DatenAktiv() Then Exit Sub
    If Not DateiVorhanden(BackendPfad()) Then Exit Sub
    rueckfall = OrdnerVon(BackendPfad()) & "\Sicherung"
    ordner = PfadBereinigt(SicherungsEinstellung("Backup-Ordner"))
    If Len(ordner) = 0 Then ordner = rueckfall

    ziel = SicherungKopieren(ordner, zusatz, fehlerText)
    If Len(ziel) = 0 And Len(zusatz) > 0 And StrComp(ordner, rueckfall, vbTextCompare) <> 0 Then
        Protokoll "Warnung", "Backup-Ordner nicht nutzbar (" & fehlerText & "), Sicherung vor der Umstellung in " & rueckfall
        ziel = SicherungKopieren(rueckfall, zusatz, fehlerText)
        If Len(ziel) > 0 Then ordner = rueckfall
    End If
    If Len(ziel) = 0 Then Err.Raise vbObjectError + 64, , fehlerText

    Set db = DbOeffnen()
    SysSetzen db, "LetzteSicherung", Format$(Now, "yyyy-mm-dd hh:nn:ss") & " " & ziel
    db.Close
    Protokoll "Info", "Backend gesichert: " & ziel
    AlteSicherungenLoeschen ordner, DateiStamm(BackendPfad())
End Sub

' Einstellung für die Sicherung direkt aus dem Backend lesen (Zeile dieses
' Arbeitsplatzes vor gemeinsamer Zeile), sonst aus dem Blatt. Grund: Beim Start
' wird vor dem Laden des Blatts "Einstellungen" migriert und gesichert. Das Blatt
' enthält dann noch die Werte der ausgelieferten Programmmappe (z. B. einen
' Backup-Ordner aus der Entwicklungsumgebung), nicht die des Kunden.
Private Function SicherungsEinstellung(ByVal schluessel As String) As String
    Dim db As Object, rs As Object, v As String, gefunden As Boolean
    On Error GoTo Fehler
    Set db = DbOeffnen()
    Set rs = db.OpenRecordset("SELECT [Wert], [Arbeitsplatz] FROM Einstellungen WHERE [Einstellung] = '" & _
                              Replace(schluessel, "'", "''") & "' AND ([Arbeitsplatz] = '*' OR [Arbeitsplatz] = '" & _
                              Replace(Rechner(), "'", "''") & "')")
    Do While Not rs.EOF
        If Not gefunden Or StrComp(CStr(rs.Fields("Arbeitsplatz").Value), "*") <> 0 Then
            v = Trim$(CStr(Nz0(rs.Fields("Wert").Value)))
            gefunden = True
        End If
        rs.MoveNext
    Loop
    rs.Close
    db.Close
    Set db = Nothing
    If gefunden Then SicherungsEinstellung = v: Exit Function
Blatt:
    SicherungsEinstellung = Trim$(EinstellungOderLeer(schluessel))
    Exit Function
Fehler:
    Resume Weiter
Weiter:
    On Error Resume Next
    If Not db Is Nothing Then db.Close
    GoTo Blatt
End Function

' Kopie des Backends in "ordner" anlegen. Rückgabe: Zieldatei, leer bei Fehler (Text in fehlerText)
Private Function SicherungKopieren(ByVal ordner As String, ByVal zusatz As String, ByRef fehlerText As String) As String
    Dim ziel As String
    If Not OrdnerAnlegen(ordner) Then
        If LaufwerkErreichbar(ordner) Then
            fehlerText = "Der Sicherungsordner kann nicht angelegt werden (Schreibrechte?): " & ordner
        Else
            fehlerText = "Das Laufwerk bzw. die Netzwerkfreigabe des Sicherungsordners ist nicht erreichbar: " & ordner
        End If
        Exit Function
    End If
    ziel = ordner & "\" & DateiStamm(BackendPfad()) & "_" & Format$(Now, "yyyy-mm-dd_hhnnss") & _
           IIf(Len(zusatz) > 0, "_" & zusatz, "") & ".accdb"
    ' FileSystemObject statt FileCopy: kopiert auch, wenn andere Plätze die Datei geöffnet haben
    On Error Resume Next
    CreateObject("Scripting.FileSystemObject").CopyFile BackendPfad(), ziel, True
    If Err.Number <> 0 Then
        fehlerText = "Die Sicherungskopie konnte nicht geschrieben werden (" & Err.Description & "): " & ziel
        Exit Function
    End If
    SicherungKopieren = ziel
End Function

' Ordner samt fehlender übergeordneter Ordner anlegen (MkDir legt nur eine Ebene an).
' False, wenn das Laufwerk bzw. die Freigabe nicht erreichbar ist oder Rechte fehlen.
Public Function OrdnerAnlegen(ByVal ordner As String) As Boolean
    Dim fso As Object, eltern As String
    ordner = PfadBereinigt(ordner)
    If Len(ordner) = 0 Then Exit Function
    On Error GoTo Ende                  ' z. B. ungültiger Pfad: False statt Laufzeitfehler
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(ordner) Then OrdnerAnlegen = True: Exit Function
    eltern = fso.GetParentFolderName(ordner)
    If Len(eltern) = 0 Or StrComp(eltern, ordner, vbTextCompare) = 0 Then Exit Function
    If Not OrdnerAnlegen(eltern) Then Exit Function
    On Error Resume Next
    fso.CreateFolder ordner
    OrdnerAnlegen = fso.FolderExists(ordner)
Ende:
End Function

Private Sub AlteSicherungenLoeschen(ByVal ordner As String, ByVal stamm As String)
    Dim behalten As Long, namen() As String, n As Long, f As String, i As Long, j As Long, t As String
    behalten = CLng(Val(SicherungsEinstellung("Backup behalten")))
    If behalten <= 0 Then behalten = 30
    ReDim namen(0 To 0)
    f = Dir$(ordner & "\" & stamm & "_????-??-??_??????.accdb")      ' nur Tagessicherungen
    Do While Len(f) > 0
        ReDim Preserve namen(0 To n)
        namen(n) = f
        n = n + 1
        f = Dir$()
    Loop
    If n <= behalten Then Exit Sub
    For i = 0 To n - 2                       ' Namen enthalten Datum/Zeit: alphabetisch = zeitlich
        For j = i + 1 To n - 1
            If namen(j) < namen(i) Then t = namen(i): namen(i) = namen(j): namen(j) = t
        Next j
    Next i
    On Error Resume Next
    For i = 0 To n - behalten - 1
        Kill ordner & "\" & namen(i)
    Next i
End Sub

'------------------------------------------------------------------------------
' Blätter laden
'------------------------------------------------------------------------------
' Alle Stammdatenblätter aus dem Backend laden (vor dem Einlesen einer Rechnung)
Public Sub StammdatenLaden()
    Dim t As Variant
    If Not DatenAktiv() Then Exit Sub
    SchemaSicherstellen                 ' z. B. nach Modulimport ohne Neustart
    CodeEinstellungenBackend            ' zuerst: bekannte Einstellungen mit Vorgabewert, nicht mit Werten der Mappe
    NachUpdateErgaenzen                 ' neue Einstellungen der Programmversion ins Backend
    For Each t In Tabellen()
        BlattLaden CStr(t)
    Next t
End Sub

Public Sub BlattLaden(ByVal blatt As String)
    Dim ws As Worksheet, db As Object, rs As Object, f As Variant, n As Long
    Dim daten() As Variant, meta() As Variant, z As Long, s As Long, alt As Long, letzte As Long, ereignisse As Boolean, m As Long
    Dim filterZustand As Variant, fehlerNr As Long, fehlerText As String
    If Not DatenAktiv() Then Exit Sub
    Set ws = DatenBlatt(blatt)
    If ws Is Nothing Then Exit Sub
    f = Felder(blatt)
    n = UBound(f) + 1
    m = MetaSpalte(blatt) - 1               ' Verwaltungsspalten m+1 .. m+4

    Set db = DbOeffnen()
    Set rs = db.OpenRecordset("SELECT * FROM [" & blatt & "] ORDER BY [ID]", DB_OPEN_DYNASET)
    For s = 1 To n                          ' fehlt ein Feld, ist die Schema-Umstellung nicht gelaufen
        If Not FeldVorhanden(rs, FeldName(f(s - 1))) Then
            rs.Close
            db.Close
            Err.Raise vbObjectError + 65, , "Im Backend fehlt das Feld '" & FeldName(f(s - 1)) & "' in der Tabelle " & blatt & _
                      ". Die Umstellung des Backends auf Schema-Version " & SCHEMA_VERSION & " ist noch nicht gelaufen. " & _
                      "Bitte alle PDF2E-Plätze schließen und PDF2E neu starten; die Meldung beim Start nennt die Ursache."
        End If
    Next s
    Dim zeilen As Collection, zeile As Variant
    Set zeilen = New Collection
    Do While Not rs.EOF
        zeile = Empty
        ReDim zeile(1 To n + 4)
        For s = 1 To n
            zeile(s) = ZellWert(rs.Fields(FeldName(f(s - 1))).Value, FeldTyp(f(s - 1)))
        Next s
        zeile(n + 1) = Nz0(rs.Fields("GeaendertAm").Value)
        zeile(n + 2) = Nz0(rs.Fields("GeaendertVon").Value)
        zeile(n + 3) = rs.Fields("ID").Value
        zeile(n + 4) = Nz0(rs.Fields("Rev").Value)
        zeilen.Add zeile
        rs.MoveNext
    Loop
    rs.Close
    db.Close
    Set zeilen = ZeilenSortiert(blatt, zeilen)  ' Empfaenger/Pfandartikel/Zahlungskonditionen nach Einstellung, sonst Reihenfolge der Erfassung

    ereignisse = Application.EnableEvents
    Application.EnableEvents = False
    mIntern = True
    On Error GoTo Ende
    ' Filter des Anwenders vor dem Schreiben aufheben und danach wiederherstellen (ab PDF2E 1.64.7 /
    ' XL2E 1.56.6 / TXT2E 1.36.7): Bei gesetztem Filter schreibt Excel die Arrays nicht zeilengleich
    ' (Franks Test 28.12.2026: in der sichtbaren Zeile standen Kundennummern anderer Datensätze
    ' nebeneinander, in den Verwaltungsspalten Datumswerte statt ID und Rev).
    filterZustand = FilterAufheben(ws)
    ' Ältere Mappen: neue Datenspalten vor den Verwaltungsspalten einfügen (z. B. ZR-Nummer ab Schema 2,
    ' Warenempfänger-GLN ab Schema 4, Käufer-GLN ab Schema 5); auch mehrere auf einmal, wenn Versionen übersprungen wurden
    For s = 2 To n
        If CStr(ws.Cells(1, s).Value) = "Geändert am" Then
            ws.Range(ws.Cells(1, s), ws.Cells(1, n)).EntireColumn.Insert
            Exit For
        End If
    Next s
    VerwaltungsspaltenSicherstellen ws, m
    If blatt = "Empfaenger" Then                ' Überschriften mit Hinweis wie beim Einlesen (ab PDF2E 1.64.4)
        On Error Resume Next
        EmpfaengerSpaltenSicherstellen
        On Error GoTo Ende
    End If
    ' Ältere Mappen: fehlende Spaltenüberschrift ergänzen bzw. internen Feldnamen durch den
    ' Titel ersetzen. Ab PDF2E 1.64.18 / XL2E 1.56.17 / TXT2E 1.36.18 nur, wenn die Überschrift
    ' leer ist oder sich wirklich ändert: Vorher war die Bedingung bei Spalten, deren Titel
    ' gleich dem Feldnamen ist (z. B. Bemerkung, Vorgaben, Wert, Hinweis, IBAN), immer wahr,
    ' und jeder Blattwechsel setzte die Breite auf 16 zurück (Frank 28.12.2026).
    ' Die Breite 16 bekommt nur eine bisher leere, also neue Spalte.
    For s = 2 To n
        If UeberschriftNachziehen(CStr(ws.Cells(1, s).Value), FeldName(f(s - 1)), SpaltenTitel(blatt, FeldName(f(s - 1)))) Then
            If Len(CStr(ws.Cells(1, s).Value)) = 0 Then ws.Columns(s).ColumnWidth = 16
            ws.Cells(1, s).Value = SpaltenTitel(blatt, FeldName(f(s - 1)))
            ws.Cells(1, s).Font.Bold = True
            ws.Cells(1, s).Font.Color = ws.Cells(1, 1).Font.Color
            ws.Cells(1, s).Interior.Color = ws.Cells(1, 1).Interior.Color
        End If
    Next s
    ' Ab PDF2E 1.64.5 / XL2E 1.56.5 / TXT2E 1.36.5: letzte Zeile unabhängig vom Filter
    ' (LetzteZeile statt End(xlUp)) und alte Zeilen nicht mit ClearContents leeren,
    ' sondern mit leeren Werten im selben Schreibvorgang überschreiben wie die Daten.
    ' So bleiben auch bei gesetztem AutoFilter keine alten Zeilen (mit alter ID) stehen.
    alt = LetzteZeile(ws, 1)
    letzte = LetzteZeile(ws, m + 3)
    If letzte > alt Then alt = letzte
    If alt < zeilen.Count + 1 Then alt = zeilen.Count + 1
    If alt >= 2 Then
        ReDim daten(1 To alt - 1, 1 To n)
        ReDim meta(1 To alt - 1, 1 To 4)
        For z = 1 To zeilen.Count
            zeile = zeilen(z)
            For s = 1 To n
                daten(z, s) = zeile(s)
            Next s
            For s = 1 To 4
                meta(z, s) = zeile(n + s)
            Next s
        Next z
        ' Textspalten als Text formatieren (Kundennr., IBAN, GTIN, PLZ ...)
        If zeilen.Count > 0 Then
            For s = 1 To n
                If FeldTyp(f(s - 1)) = "T" Then ws.Range(ws.Cells(2, s), ws.Cells(zeilen.Count + 1, s)).NumberFormat = "@"
            Next s
        End If
        ws.Range(ws.Cells(2, 1), ws.Cells(alt, n)).Value = daten
        ws.Range(ws.Cells(2, m + 1), ws.Cells(alt, m + 4)).Value = meta
        ' Einstellungen sortiert: ausgeblendete Zeilen zeigen sonst andere Einstellungen als vorher, daher einblenden
        If blatt = "Einstellungen" And zeilen.Count > 0 Then
            ZeilenEinblenden ws, zeilen.Count + 1
            HinweiseFormatieren ws, zeilen.Count + 1
        End If
    End If
Ende:
    fehlerNr = Err.Number: fehlerText = Err.Description
    If alt < LetzteZeile(ws, 1) Then alt = LetzteZeile(ws, 1)
    FilterWiederherstellen ws, filterZustand, alt
    mIntern = False
    Application.EnableEvents = ereignisse
    If fehlerNr <> 0 Then Err.Raise fehlerNr, , fehlerText
End Sub
' Alle Einstellungen, die das Programm kennt, mit Vorgabewert und Hinweis.
' Fehlende Zeilen legt DatenStart im Blatt Einstellungen und im Backend an
' (vor NachUpdateErgaenzen, damit keine Werte aus der ausgelieferten Mappe ins
' Backend gelangen). Muss zur Vorlage passen (vorlage/build_xlsx.py, Test).
' Pfade (Eingangs-/Ausgabeordner, pdftotext) bleiben leer: sie sind je Kunde.
Private Function CodeEinstellungen() As Collection
    Dim c As New Collection, t As String
    t = LCase$(TOOL_NAME)
    If t = "pdf2e" Then EinstellungMerken c, "pdftotext-Pfad", "", "Xpdf command line tools, 64-Bit-Version"
    If t = "pdf2e" Then EinstellungMerken c, "Eingangsordner", "", "Ordner mit den BSI-PDFs"
    EinstellungMerken c, "Ausgabeordner", "", "Hier werden die ZUGFeRD-PDFs abgelegt"
    EinstellungMerken c, "Dateinamenszusatz", "_ZUGFeRD", "Dateiname = Rechnungsnummer + Zusatz + .pdf"
    If t = "pdf2e" Then EinstellungMerken c, "Layout", "BSI", "Einlese-Vorlage: BSI = Rechnungen aus der BSI-Software"
    If t = "pdf2e" Then EinstellungMerken c, "Layout-Variante", "STANDARD", "Abweichungen je Kunde innerhalb des BSI-Layouts; STANDARD passt für die bisher bekannten BSI-Layouts"
    EinstellungMerken c, "Einheit Ware", "C62", "UN/ECE-Code; C62 = Stück (Kasten/Fass)"
    EinstellungMerken c, "Einheit Pfand", "C62", "UN/ECE-Code der Pfandpositionen; C62 = Stück (Kasten/Fass)"
    EinstellungMerken c, "Pfand aufteilen", "Ja", "Ja = Leergut-Lieferung und -Rücknahme als getrennte Positionen (REWE-Pflicht), Nein = nur die Differenz"
    EinstellungMerken c, "Pfandart", "RETURNABLE", "Kennzeichnung der Pfandpositionen: RETURNABLE (Mehrweg) oder DISPOSABLE (Einweg)"
    EinstellungMerken c, "Profil", "EN16931", "ZUGFeRD-Profil (derzeit nur EN16931)"
    EinstellungMerken c, "Prüfbericht anzeigen", "Ja", "Ja = bei Regelverletzungen den Prüfbericht von Smart Tools anzeigen"
    EinstellungMerken c, "PDF/A-Korrektur", "Ja", "Ja = nach dem Speichern CMYK-Farben und Überdrucken aus dem Quell-PDF PDF/A-konform machen (modPdfA), Nein = aus"
    EinstellungMerken c, "G5 Lieferantennummer", "", "Eigene Lieferantennummer der Brauerei bei der G5 (7 Ziffern, beginnt mit 27, endet auf 0). Pflicht für Empfänger mit Vorgaben = G5 (BT-29)"
    EinstellungMerken c, "G5 E-Mail", "g5.e-invoice@documents.sgh-net.de", "Zentrale Adresse der G5-Zentralregulierung (SGH Service) für alle Empfänger mit Vorgaben = G5"
    EinstellungMerken c, "G5 Skonto", "", "Skonto für Empfänger mit Vorgaben = G5, z. B. 14 Tage, 2 % (kein = ohne). Geht als #SKONTO#TAGE=..#PROZENT=..# in die Zahlungsbedingung (BT-20), Basis ohne Pfand"
    EinstellungMerken c, "REWE Kreditorennummer", "", "Kreditorennummer (Lieferantennummer) der Brauerei bei REWE, von der REWE-Zentralfinanz mitgeteilt. Steht im Betreff der Mails an REWE (ZR-Buchungsbelege;<Nummer>;), wird auf 10 Stellen mit Nullen aufgefüllt"
    EinstellungMerken c, "Pfand-Artikelnummer Basis", "", "Nur wenn ein Empfänger (z. B. REWE) Pfand über die lange BSI-Artikelnummer zuordnet: Basis, die zur Leergut-Nr. aus dem Leergut-Konto addiert wird (z. B. 99000: 22 -> 99022). Leer = Leergut-Nr. unverändert"
    EinstellungMerken c, "REWE Hinweis AAK", "Bezüglich der Entgeltminderungen verweisen wir auf die aktuellen Zahlungs- und Konditionsvereinbarungen", "Pflichttext für Empfänger mit Vorgaben = REWE (BT-22, Code AAK)"
    EinstellungMerken c, "Quellcode-Ordner", "", "Nur Entwicklung: Zielordner für {P}_Exportieren (leer = Unterordner src neben der Mappe)"
    If t = "pdf2e" Then EinstellungMerken c, "Textdatei behalten", "Nein", "Ja = pdftotext-Ausgabe im TEMP-Ordner behalten (Fehlersuche), Pfad steht im Protokoll"
    EinstellungMerken c, "Anwendungslogo", "", "Logo von {P} oben im Info-Fenster (BMP, JPG oder GIF, kein PNG), z. B. C:\{P}\{p}_logo.jpg"
    EinstellungMerken c, "Firmenlogo", "", "Logo des Entwicklers unten im Info-Fenster (BMP, JPG oder GIF, kein PNG)"
    EinstellungMerken c, "Firmenlogo-Position", "LINKS", "LINKS (Standard) oder RECHTS neben den Entwicklerangaben"
    EinstellungMerken c, "E-Rechnung-Adapter", "STUB", "STUB = Testlauf ohne Smart Tools (keine gültige E-Rechnung), SMARTTOOLS = echte Erzeugung"
    EinstellungMerken c, "Kundennummern ohne E-Rechnung", "", "Interne Belege ohne Käufer (Abfüllung, Haustrunk, Vernichtung, Barverkauf-Tagesbeleg): Kundennummern oder Bereiche, z. B. 1-5; 10000. Keine E-Rechnung, keine E-Mail, im Stapel erledigt"
    EinstellungMerken c, "Sammelkundennummern", "", "Kundennummern, unter denen viele Kunden abgerechnet werden (z. B. Festlichkeiten), durch Komma getrennt. Empfänger = Kundennr. / Name / PLZ"
    EinstellungMerken c, "Backup-Ordner", "", "Tägliche Kopie des Backends (beim ersten Start des Tages) mit Datum und Uhrzeit, darf auf einem anderen Rechner liegen. Leer = keine Tagessicherung"
    EinstellungMerken c, "Backup behalten", "30", "Anzahl Tagessicherungen, ältere werden gelöscht"
    EinstellungMerken c, "MwSt-Satz Nullbeleg", "", "Steuersatz für Belege ohne Betrag und ohne MwSt-Zeile (Gratisware, Umtausch mit Summe 0,00). Leer = 19"
    EinstellungMerken c, "Rückfrage bei erzeugter Rechnung", "", "Leer oder Nein = keine Rückfrage, wenn eine Rechnung schon erzeugt wurde (nur Info im Protokoll, vorhandene E-Rechnung wird ersetzt); Ja = immer fragen; Andere Plätze = nur fragen, wenn sie an einem anderen Rechner erzeugt wurde"
    EinstellungMerken c, "Einrichtung beim Start prüfen", "Ja", "Ja = beim Start still prüfen (Ordner, Backend, Verweise, Lizenz, Stammdaten), Meldung nur bei Fehlern; Nein = nur über die Schaltfläche Einrichtung prüfen"
    EinstellungMerken c, "Musterrechnungen-Ordner", "", "Nur Betreuung: Ordner mit Musterrechnungen für den Selbsttest (Makro <Produkt>_Selbsttest), Ergebnis im Blatt Selbsttest, Erwartung.csv im selben Ordner"
    EinstellungMerken c, "Mandatsreferenz aus Kundennummer", "", "Ja = bei Lastschrift-Kondition ohne Mandat auf der Rechnung ist die Kundennummer die Mandatsreferenz (BT-89), Einzugsdatum wird berechnet. Leer/Nein = aus"
    EinstellungMerken c, "Lastschrift Einzug nach (Tagen)", "", "Einzugsdatum = Rechnungsdatum + Tage (nur mit Mandatsreferenz aus Kundennummer). Leer = 5; ein längeres Zahlungsziel der Kondition hat Vorrang"
    EinstellungMerken c, "Kunden-IBAN bei Lastschrift", "", "Meldung, wenn bei einem Lastschrift-Kunden die Kunden-IBAN (Blatt Empfaenger) fehlt: leer oder Info = nur Info im Protokoll (E-Rechnung bleibt gültig), Warnung = Warnung"
    EinstellungMerken c, "Empfänger sortieren nach", "Kundennummer", "Reihenfolge im Blatt Empfaenger beim Laden aus der Datenbank. Kundennummer (Standard) = nach Kundennummer, reine Ziffern als Zahl (9999 vor 12031); Name = nach Name, bei gleichem Namen nach Kundennummer; Eingabe = Reihenfolge der Erfassung"
    EinstellungMerken c, "Pfandartikel sortieren nach", "Leergutnummer", "Reihenfolge im Blatt Pfandartikel beim Laden aus der Datenbank. Leergutnummer (Standard) = nach Leergut-Nr., reine Ziffern als Zahl; Bezeichnung = nach Bezeichnung, bei gleicher Bezeichnung nach Leergut-Nr.; Eingabe = Reihenfolge der Erfassung"
    EinstellungMerken c, "Zahlungskonditionen sortieren nach", "Zahlungsziel", "Reihenfolge im Blatt Zahlungskonditionen beim Laden aus der Datenbank. Zahlungsziel (Standard) = nach Zahlungsziel in Tagen, bei gleichem Ziel nach Bezeichnung; Bezeichnung = nach Bezeichnung; Eingabe = Reihenfolge der Erfassung"
    EinstellungMerken c, "Einstellungen sortieren nach", "Einstellung", "Reihenfolge im Blatt Einstellungen beim Laden aus der Datenbank. Einstellung (Standard) = alphabetisch nach Einstellung, bei gleichem Namen zuerst die Zeile für alle Plätze, dann nach Arbeitsplatz; Eingabe = Reihenfolge der Erfassung"
    EinstellungMerken c, "Meldung nach E-Rechnung erzeugen", "", "Ja = nach jeder erzeugten E-Rechnung eine Meldung (OK klicken). Leer/Nein = keine Meldung, nur Statusleiste und Protokoll"
    EinstellungMerken c, "Stapel max. Rechnungen", "", "Höchstzahl Rechnungen (Zeilen im Stapelfenster) ohne Rückfrage, egal ob aus mehreren abgelegten Dateien, einer Sammeldatei (XL2E) oder einer Spool-Datei (TXT2E). Bei mehr fragt das Programm, ob alle übernommen werden (nie abgeschnitten). Leer = Wert der alten Zeile 'Stapel max. Dateien', sonst 50"
    EinstellungMerken c, "Stapel anhängen bis", "5", "Bei offenem Stapelfenster wird eine einzelne Datei angehängt; eine Datei mit mehreren Rechnungen (Spool-Datei TXT2E, Sammeldatei XL2E) nur, wenn sie höchstens so viele Rechnungen enthält, sonst neuer Stapel. 0 = nur Dateien mit einer Rechnung anhängen. Leer = 5"
    If t = "xl2e" Then EinstellungMerken c, "Eingangsordner", "", "Ordner mit den BSI-Excel-Rechnungen"
    If t = "xl2e" Then EinstellungMerken c, "Quellblatt", "PA400_00", "Blatt der Excel-Rechnung; fehlt es, gilt das erste Blatt"
    If t = "xl2e" Then EinstellungMerken c, "Rechnungshinweise", "", "Text unter der Rechnung im PDF, z. B. Eigentumsvorbehalt. | trennt Zeilen, **Wort** = fett. Leer = keiner"
    If t = "xl2e" Or t = "txt2e" Then EinstellungMerken c, "Briefkopf", "Ja", "Ja = Absender, Logo, Register und Bank aus den Stammdaten in Kopf- und Fußzeile des PDF"
    If t = "xl2e" Then EinstellungMerken c, "Briefkopf-Logo", "", "Logo für die Kopfzeile, z. B. C:\{P}\logo_hoch.png (PNG oder JPG)"
    If t = "xl2e" Then EinstellungMerken c, "Briefpapier-Vorlage", "", "Excel-Vorlage (.xltx) mit dem Briefpapier als Kopfzeilen-Grafik (Seite 1 / Folgeseiten), z. B. \\server\{P}\Briefpapier_Brauerei.xltx. Gesetzt = PDF nach dieser Vorlage, Briefkopf und Briefkopf-Logo werden dann nicht genutzt"
    If t = "xl2e" Then EinstellungMerken c, "Briefpapier-Ränder (mm)", "", "links;rechts;oben;unten in mm für die Rechnung auf dem Briefpapier, leer = 25;20;30;29"
    If t = "xl2e" Then EinstellungMerken c, "Briefpapier-Anschrift ab (mm)", "", "Oberkante der ersten Anschriftzeile auf Seite 1 in mm, leer = 57"
    If t = "xl2e" Or t = "txt2e" Then EinstellungMerken c, "Briefpapier Seite 1 (PDF)", "", "Briefpapier als PDF (A4, RGB) für die erste Seite, z. B. \\server\{P}\Programm\Briefpapier_Seite1.pdf. Gesetzt = Excel erzeugt die Rechnung ohne Briefpapier, qpdf legt das Briefpapier darunter (Vorrang vor Briefpapier-Vorlage)"
    If t = "xl2e" Or t = "txt2e" Then EinstellungMerken c, "Briefpapier Folgeseiten (PDF)", "", "Briefpapier als PDF für Seite 2 und folgende; leer = Folgeseiten ohne Briefpapier"
    If t = "xl2e" Or t = "txt2e" Then EinstellungMerken c, "qpdf-Pfad", "", "Pfad zu qpdf.exe; leer = Ordner qpdf\bin neben der Programmmappe"
    If t = "txt2e" Then EinstellungMerken c, "Eingangsordner", "", "Ordner mit den BSI-Druckdateien (Spool, z. B. L400_...)"
    If t = "txt2e" Then EinstellungMerken c, "Briefkopf-Logo", "", "Logo für die Kopfzeile, z. B. C:\{P}\logo_hoch.png (PNG oder JPG)"
    If t = "txt2e" Then EinstellungMerken c, "Briefpapier-Vorlage", "", "Excel-Vorlage (.xltx) mit dem Briefpapier als Kopfzeilen-Grafik (Seite 1 / Folgeseiten), z. B. \\server\XL2E\Briefpapier_Brauerei.xltx. Gesetzt = PDF nach dieser Vorlage, Briefkopf und Briefkopf-Logo werden dann nicht genutzt"
    If t = "txt2e" Then EinstellungMerken c, "Briefpapier-Ränder (mm)", "", "links;rechts;oben;unten in mm für die Rechnung auf dem Briefpapier, leer = 14;20;30;45"
    If t = "txt2e" Then EinstellungMerken c, "Briefpapier-Anschrift ab (mm)", "", "Oberkante der ersten Anschriftzeile auf Seite 1 in mm, leer = 55"
    If t = "txt2e" Then EinstellungMerken c, "Vermerk PDF per Mail ausblenden", "", "Leer oder Ja = BSI-Vermerk ""!!! PDF-Format per mail !!!"" erscheint nicht im PDF, Nein = Vermerk bleibt sichtbar"
    Set CodeEinstellungen = c
End Function

Private Sub EinstellungMerken(ByVal c As Collection, ByVal einst As String, ByVal wert As String, ByVal hinweis As String)
    c.Add Array(einst, wert, Replace(Replace(hinweis, "{P}", TOOL_NAME), "{p}", LCase$(TOOL_NAME)))
End Sub

' Fehlende Zeilen unten im Blatt Einstellungen anfügen (Betrieb ohne Backend;
' mit Backend lädt BlattLaden das Blatt danach ohnehin neu)
Private Sub CodeEinstellungenBlatt()
    Dim ws As Worksheet, e As Variant, z As Long, ereignisse As Boolean
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Einstellungen")
    If ws Is Nothing Then Exit Sub
    ereignisse = Application.EnableEvents
    Application.EnableEvents = False
    mIntern = True
    For Each e In CodeEinstellungen()
        z = ZeileMitSchluessel(ws, CStr(e(0)))       ' auch bei gesetztem Filter (ab 1.64.5)
        If z = 0 Then
            z = LetzteZeile(ws, 1) + 1
            ws.Cells(z, 1).Value = e(0)
            ws.Cells(z, 2).Value = e(1)
            ws.Cells(z, 3).Value = e(2)
            Protokoll "Info", "Blatt Einstellungen: Zeile '" & e(0) & "' ergänzt (Wert " & IIf(Len(e(1)) > 0, e(1), "leer") & ")."
        Else
            If Len(Trim$(CStr(ws.Cells(z, 3).Value))) = 0 Then ws.Cells(z, 3).Value = e(2)   ' leeren Hinweis nachtragen
        End If
    Next e
    mIntern = False
    Application.EnableEvents = ereignisse
End Sub

' Fehlende Einstellungen im Backend anlegen (gilt für alle Plätze)
Private Sub CodeEinstellungenBackend()
    Dim db As Object, rs As Object, e As Variant
    Set db = DbOeffnen()
    For Each e In CodeEinstellungen()
        Set rs = db.OpenRecordset("SELECT * FROM Einstellungen WHERE [Einstellung] = '" & Replace(CStr(e(0)), "'", "''") & "'", DB_OPEN_DYNASET)
        If rs.EOF Then
            rs.AddNew
            rs.Fields("Einstellung").Value = e(0)
            rs.Fields("Wert").Value = e(1)
            rs.Fields("Hinweis").Value = e(2)
            rs.Fields("Arbeitsplatz").Value = "*"
            rs.Fields("Rev").Value = 1
            rs.Fields("GeaendertAm").Value = Now
            rs.Fields("GeaendertVon").Value = Benutzer()
            rs.Update
            Protokoll "Info", "Backend: Einstellung '" & e(0) & "' angelegt (Wert " & IIf(Len(e(1)) > 0, e(1), "leer") & ")."
        ElseIf Len(e(2)) > 0 Then
            Do While Not rs.EOF             ' leerer Hinweis (ältere Version): Hinweistext des Programms nachtragen, Wert bleibt
                If Len(Trim$(Nz0(rs.Fields("Hinweis").Value))) = 0 Then
                    rs.Edit
                    rs.Fields("Hinweis").Value = e(2)
                    rs.Fields("Rev").Value = Val(Nz0(rs.Fields("Rev").Value)) + 1
                    rs.Fields("GeaendertAm").Value = Now
                    rs.Fields("GeaendertVon").Value = Benutzer()
                    rs.Update
                End If
                rs.MoveNext
            Loop
        End If
        rs.Close
    Next e
    db.Close
End Sub

'------------------------------------------------------------------------------
' Sortierung beim Laden (Empfaenger, Pfandartikel, Zahlungskonditionen, Einstellungen)
'   Empfaenger/Pfandartikel: Spalte 1 = Nummer (Kundennr. bzw. Leergut-Nr.),
'     Spalte 2 = Name/Bezeichnung. Standard nach Nummer; "Name"/"Bezeichnung"
'     = nach Spalte 2, dann Nummer.
'   Zahlungskonditionen: Spalte 1 = Bezeichnung, Spalte 3 = Zahlungsziel (Tage).
'     Standard nach Zahlungsziel, dann Bezeichnung; "Bezeichnung" = nach Spalte 1.
'   "Eingabe" = Reihenfolge der Erfassung (ID, wie bis PDF2E 1.55).
'------------------------------------------------------------------------------
Private Function ZeilenSortiert(ByVal blatt As String, ByVal zeilen As Collection) As Collection
    Dim art As String, n As Long, i As Long, modus As Long, z As Variant
    Dim arr() As Variant, idx() As Long, tmp() As Long, k1() As String, k2() As String, erg As Collection
    Set ZeilenSortiert = zeilen
    n = zeilen.Count
    If n < 2 Then Exit Function
    Select Case blatt
        Case "Empfaenger": art = EinstellungOderLeer(EINST_SORT_EMPF)
        Case BLATT_PFANDARTIKEL: art = EinstellungOderLeer(EINST_SORT_PFAND)
        Case "Zahlungskonditionen": art = EinstellungOderLeer(EINST_SORT_KOND)
        Case "Einstellungen": art = EinstellungOderLeer(EINST_SORT_EINST)
        Case Else: Exit Function
    End Select
    art = LCase$(Trim$(art))
    If Left$(art, 4) = "eing" Then Exit Function
    ' modus 1 = Nummer (Spalte 1), 2 = Text (Spalte 2) + Nummer,
    '       3 = Zahlungsziel (Spalte 3) + Bezeichnung, 4 = Bezeichnung (Spalte 1),
'       5 = Einstellung (Spalte 1) + Arbeitsplatz (Spalte 4)
    If blatt = "Einstellungen" Then
        modus = 5
    ElseIf blatt = "Zahlungskonditionen" Then
        If Left$(art, 3) = "bez" Then modus = 4 Else modus = 3
    ElseIf Left$(art, 4) = "name" Or Left$(art, 3) = "bez" Then
        modus = 2
    Else
        modus = 1
    End If

    ReDim arr(1 To n): ReDim idx(1 To n): ReDim tmp(1 To n): ReDim k1(1 To n): ReDim k2(1 To n)
    i = 0
    For Each z In zeilen                    ' For Each statt zeilen(i): Index-Zugriff wäre bei vielen Zeilen langsam
        i = i + 1
        arr(i) = z
        idx(i) = i
        Select Case modus
            Case 1
                k1(i) = NummerSortSchluessel(z(1))
            Case 2
                k1(i) = TextSortSchluessel(z(2))
                k2(i) = NummerSortSchluessel(z(1))
            Case 3
                k1(i) = NummerSortSchluessel(z(3))
                k2(i) = TextSortSchluessel(z(1))
            Case 4
                k1(i) = TextSortSchluessel(z(1))
            Case 5                          ' Einstellung, dann Arbeitsplatz (leer = alle Plätze zuerst)
                k1(i) = TextSortSchluessel(z(1))
                k2(i) = TextSortSchluessel(z(4))
                If k2(i) = "1" Then k2(i) = "" Else k2(i) = "1" & k2(i)
        End Select
    Next z
    SortMischen idx, tmp, k1, k2, 1, n
    Set erg = New Collection
    For i = 1 To n
        erg.Add arr(idx(i))
    Next i
    Set ZeilenSortiert = erg
End Function

' Text ohne Groß-/Kleinschreibung, leere ans Ende
Private Function TextSortSchluessel(ByVal v As Variant) As String
    Dim s As String
    If Not IsError(v) And Not IsNull(v) Then s = Trim$(CStr(v))
    If Len(s) = 0 Then TextSortSchluessel = "1" Else TextSortSchluessel = "0" & s
End Function

' Reine Ziffern als Zahl (mit Nullen aufgefüllt, also 9999 vor 12031),
' danach Nummern mit Buchstaben, leere Nummern am Ende
Private Function NummerSortSchluessel(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then NummerSortSchluessel = "2": Exit Function
    s = Trim$(CStr(v))
    If Len(s) = 0 Then
        NummerSortSchluessel = "2"
    ElseIf Len(s) <= 20 And Not s Like "*[!0-9]*" Then
        NummerSortSchluessel = "0" & Right$(String$(20, "0") & s, 20)
    Else
        NummerSortSchluessel = "1" & s
    End If
End Function

' Stabiles Mischsortieren (Mergesort) der Indizes; gleiche Schlüssel behalten die Erfassungsreihenfolge
Private Sub SortMischen(idx() As Long, tmp() As Long, k1() As String, k2() As String, ByVal lo As Long, ByVal hi As Long)
    Dim m As Long, i As Long, j As Long, k As Long
    If hi <= lo Then Exit Sub
    m = (lo + hi) \ 2
    SortMischen idx, tmp, k1, k2, lo, m
    SortMischen idx, tmp, k1, k2, m + 1, hi
    i = lo: j = m + 1: k = lo
    Do While i <= m And j <= hi
        If SortVergleich(idx(j), idx(i), k1, k2) < 0 Then
            tmp(k) = idx(j)
            j = j + 1
        Else
            tmp(k) = idx(i)
            i = i + 1
        End If
        k = k + 1
    Loop
    Do While i <= m
        tmp(k) = idx(i)
        i = i + 1
        k = k + 1
    Loop
    Do While j <= hi
        tmp(k) = idx(j)
        j = j + 1
        k = k + 1
    Loop
    For k = lo To hi
        idx(k) = tmp(k)
    Next k
End Sub

Private Function SortVergleich(ByVal a As Long, ByVal b As Long, k1() As String, k2() As String) As Long
    SortVergleich = StrComp(k1(a), k1(b), vbTextCompare)
    If SortVergleich = 0 Then SortVergleich = StrComp(k2(a), k2(b), vbTextCompare)
End Function

' Blatt Einstellungen nach dem sortierten Laden: ausgeblendete Zeilen einblenden (Fehler, z. B. Blattschutz, ignorieren)
' Blatt Einstellungen: Spalten einheitlich formatieren (nach dem Sortieren stehen
' Zeilen an Stellen, die vorher anders formatiert waren). Wert (B) gelb wie in der
' Vorlage (Eingabefeld), Hinweis (C) grau und kursiv.
Private Sub HinweiseFormatieren(ByVal ws As Worksheet, ByVal bis As Long)
    On Error Resume Next
    ws.Range(ws.Cells(2, 2), ws.Cells(bis, 2)).Interior.Color = RGB(&HFF, &HF8, &HE1)
    With ws.Range(ws.Cells(2, 3), ws.Cells(bis, 3)).Font
        .Italic = True
        .Color = RGB(&H77, &H77, &H77)
    End With
End Sub

Private Sub ZeilenEinblenden(ByVal ws As Worksheet, ByVal bis As Long)
    On Error Resume Next
    If ws.AutoFilterMode Then Exit Sub
    If LCase$(Left$(Trim$(EinstellungOderLeer(EINST_SORT_EINST)), 4)) = "eing" Then Exit Sub
    ws.Range(ws.Rows(2), ws.Rows(bis)).EntireRow.Hidden = False
End Sub

Private Sub VerwaltungsspaltenSicherstellen(ByVal ws As Worksheet, ByVal m As Long)
    If CStr(ws.Cells(1, m + 3).Value) = "ID" Then Exit Sub
    ws.Cells(1, m + 1).Value = "Geändert am"
    ws.Cells(1, m + 2).Value = "Geändert von"
    ws.Cells(1, m + 3).Value = "ID"
    ws.Cells(1, m + 4).Value = "Rev"
    With ws.Range(ws.Cells(1, m + 1), ws.Cells(1, m + 4))
        .Font.Bold = True
        .Font.Color = ws.Cells(1, 1).Font.Color
        .Interior.Color = ws.Cells(1, 1).Interior.Color
    End With
    ws.Columns(m + 1).ColumnWidth = 17
    ws.Columns(m + 1).NumberFormat = "dd.mm.yyyy hh:mm"
    ws.Columns(m + 2).ColumnWidth = 14
    ws.Columns(m + 3).Hidden = True
    ws.Columns(m + 4).Hidden = True
End Sub

'------------------------------------------------------------------------------
' Ereignisse (aus DieseArbeitsmappe)
'------------------------------------------------------------------------------
Public Sub DatenBlattAktiviert(ByVal sh As Object)
    SpaltenBlattWechsel sh              ' Spaltenbreiten des verlassenen Blatts merken (modSpalten)
    If Not DatenAktiv() Then Exit Sub
    If Not IstDatenblatt(sh.Name) Then
        KontextmenueEntfernen
        Exit Sub
    End If
    On Error GoTo Fehler
    SchemaSicherstellen                 ' Umstellung nachholen, falls sie beim Start gescheitert ist
    If sh.Name = "Einstellungen" Then CodeEinstellungenBackend   ' fehlende Zeilen auch ohne Neustart (z. B. nach Modulimport)
    BlattLaden sh.Name
    KontextmenueAnlegen
    Exit Sub
Fehler:
    MsgBox "Die Daten konnten nicht aus dem Backend geladen werden:" & vbLf & FehlerMitHinweis(Err.Number, Err.Description) & vbLf & vbLf & _
           "Angezeigt wird der zuletzt geladene Stand. Änderungen werden derzeit nicht gespeichert.", vbExclamation, TOOL_NAME
End Sub

Public Sub DatenBlattGeaendert(ByVal sh As Object, ByVal target As Range)
    Dim n As Long, bereich As Range, z As Variant, zeilen As Collection, r As Range, a As Range
    Dim sichtbar As Boolean, abgelehnt As Long
    If mIntern Then Exit Sub
    mSammeln = False                            ' Eingabe des Anwenders: Hinweise immer sofort zeigen
    UStIdEingabePruefen sh, target              ' Blatt Empfaenger: USt-IdNr. bereinigen und prüfen
    If Not IstDatenblatt(sh.Name) Then Exit Sub
    If Not DatenAktiv() Then Exit Sub
    n = UBound(Felder(sh.Name)) + 1

    ' Ganze Zeilen oder Spalten (Zeile gelöscht/eingefügt, Spalte geleert): neu laden
    If target.Columns.Count >= sh.Columns.Count Or target.Rows.Count >= sh.Rows.Count Then
        NeuLadenMitHinweis sh.Name, "Zeilen und Spalten bitte nicht mit Excel löschen oder einfügen." & vbLf & _
            "Neue Datensätze unten anfügen, löschen über Rechtsklick > '" & DATENSATZ_MENUE & "'."
        Exit Sub
    End If
    Set bereich = Intersect(target, sh.Range(sh.Cells(2, 1), sh.Cells(sh.Rows.Count, n)))
    If bereich Is Nothing Then Exit Sub

    Set zeilen = New Collection
    On Error Resume Next
    For Each a In bereich.Areas                 ' Rows deckt nur den ersten Bereich ab
        For Each r In a.Rows
            zeilen.Add r.Row, CStr(r.Row)       ' doppelte Zeilen ergeben einen Fehler und fallen weg
        Next r
    Next a
    On Error GoTo 0
    ' Ab PDF2E 1.64.5 / XL2E 1.56.5 / TXT2E 1.36.5: Bei gesetztem Filter schreibt Excel
    ' beim Einfügen mehrerer Zellen auch in die vom Filter ausgeblendeten Zeilen. Betrifft
    ' die Änderung sichtbare und ausgeblendete Zeilen, werden ausgeblendete Zeilen nicht
    ' gespeichert, wenn sie vom Stand im Backend abweichen; das Blatt wird danach neu geladen.
    ' Eine einzelne ausgeblendete Zeile (vom Programm geschrieben) wird wie bisher gespeichert.
    If sh.FilterMode Then
        For Each z In zeilen
            If Not sh.Rows(CLng(z)).Hidden Then sichtbar = True: Exit For
        Next z
    End If
    For Each z In zeilen
        If sichtbar And sh.Rows(CLng(z)).Hidden Then
            If Not ZeileWieBackend(sh.Name, CLng(z)) Then abgelehnt = abgelehnt + 1
        ElseIf Not ZeileSpeichern(sh.Name, CLng(z), Not Intersect(target, sh.Cells(CLng(z), 1)) Is Nothing) Then
            Exit Sub
        End If
    Next z
    If abgelehnt > 0 Then
        Protokoll "Warnung", "Blatt '" & sh.Name & "': " & abgelehnt & " vom Filter ausgeblendete Zeile(n) beim Einfügen geändert, nicht gespeichert."
        NeuLadenMitHinweis sh.Name, "Der Filter ist gesetzt. Excel hat beim Einfügen auch in " & _
            IIf(abgelehnt = 1, "eine ausgeblendete Zeile", abgelehnt & " ausgeblendete Zeilen") & " geschrieben." & vbLf & vbLf & _
            "Diese Änderung wurde NICHT gespeichert, die sichtbaren Zeilen schon." & vbLf & _
            "Das Blatt zeigt jetzt den gespeicherten Stand. Bitte die sichtbaren Zeilen prüfen und Werte bei gesetztem Filter einzeln eingeben."
    End If
End Sub

' True, wenn die Zeile im Blatt dem Datensatz im Backend entspricht (gleiche ID, gleiche
' Werte) oder leer ist. Für ausgeblendete Zeilen bei gesetztem Filter (DatenBlattGeaendert).
Private Function ZeileWieBackend(ByVal blatt As String, ByVal z As Long) As Boolean
    Dim ws As Worksheet, f As Variant, n As Long, m As Long, id As Long, s As Long
    Dim db As Object, rs As Object, a As String, b As String
    On Error GoTo Fehler
    Set ws = DatenBlatt(blatt)
    f = Felder(blatt)
    n = UBound(f) + 1
    m = MetaSpalte(blatt) - 1
    id = CLng(Val(CStr(ws.Cells(z, m + 3).Value)))
    If id = 0 Then
        ZeileWieBackend = (Len(Trim$(CStr(ws.Cells(z, 1).Value))) = 0)
        Exit Function
    End If
    Set db = DbOeffnen()
    Set rs = db.OpenRecordset("SELECT * FROM [" & blatt & "] WHERE [ID] = " & id, DB_OPEN_DYNASET)
    If Not rs.EOF Then
        ZeileWieBackend = True
        For s = 1 To n
            a = CStr(Nz0(DbWert(ws.Cells(z, s).Value, FeldTyp(f(s - 1)))))
            b = CStr(Nz0(rs.Fields(FeldName(f(s - 1))).Value))
            If a <> b Then ZeileWieBackend = False: Exit For
        Next s
    End If
    rs.Close
    db.Close
    Exit Function
Fehler:
    ZeileWieBackend = False
    On Error Resume Next
    If Not db Is Nothing Then db.Close
End Function

Private Sub NeuLadenMitHinweis(ByVal blatt As String, ByVal hinweis As String)
    On Error Resume Next
    BlattLaden blatt
    If mSammeln Then                    ' Stapel-Vorprüfung: eine Meldung am Ende statt je Rechnung
        mGesammelt = mGesammelt + 1
        If Len(mGesammeltErster) = 0 Then mGesammeltErster = hinweis
        Protokoll "Warnung", "Blatt '" & blatt & "': " & Replace(hinweis, vbLf, " ")
        Exit Sub
    End If
    MsgBox hinweis, vbInformation, TOOL_NAME
End Sub

' Stapel-Vorprüfung (modStapel, ab PDF2E 1.61.10 / XL2E 1.53.8 / TXT2E 1.33.10):
' Hinweise beim Speichern der Stammdaten ("Die Änderung wurde NICHT gespeichert ...")
' nicht bei jeder Rechnung einzeln zeigen, sondern sammeln. DatenHinweiseZeigen
' beendet das Sammeln und zeigt höchstens eine Meldung.
Public Sub DatenHinweiseSammeln()
    mSammeln = True
    mGesammelt = 0
    mGesammeltErster = ""
End Sub

Public Sub DatenHinweiseZeigen()
    Dim n As Long, erster As String
    n = mGesammelt: erster = mGesammeltErster
    mSammeln = False
    mGesammelt = 0
    mGesammeltErster = ""
    If n = 0 Then Exit Sub
    MsgBox IIf(n = 1, "Beim Prüfen des Stapels konnte eine Änderung an den Stammdaten nicht gespeichert werden:", _
                      "Beim Prüfen des Stapels konnten " & n & " Änderungen an den Stammdaten nicht gespeichert werden. Die erste:") & _
           vbLf & vbLf & erster & vbLf & vbLf & "Alle Einzelheiten stehen im Blatt 'Protokoll'.", vbInformation, TOOL_NAME
End Sub

'------------------------------------------------------------------------------
' Zeile speichern (Einfügen oder Ändern). Rückgabe False = nicht gespeichert,
' Blatt wurde neu geladen.
' Auch für Neuanlagen durch das Programm (EmpfaengerAnlegen usw.).
'------------------------------------------------------------------------------
' schluesselGeaendert: der Anwender hat in dieser Zeile die erste Spalte geändert
' (DatenBlattGeaendert). Sonst muss der Schlüssel im Blatt zum Datensatz mit der ID der
' Zeile passen (ab PDF2E 1.64.7 / XL2E 1.56.6 / TXT2E 1.36.7), damit eine verschobene
' oder verdrehte Zeile nie einen anderen Datensatz überschreibt.
Public Function ZeileSpeichern(ByVal blatt As String, ByVal z As Long, Optional ByVal schluesselGeaendert As Boolean = False) As Boolean
    Dim ws As Worksheet, f As Variant, n As Long, schluessel As String, id As Long, rev As Long
    Dim db As Object, rs As Object, s As Long, info As String, m As Long, passt As Boolean
    If Not DatenAktiv() Then ZeileSpeichern = True: Exit Function
    Set ws = DatenBlatt(blatt)
    f = Felder(blatt)
    n = UBound(f) + 1
    m = MetaSpalte(blatt) - 1
    schluessel = Trim$(CStr(ws.Cells(z, 1).Value))
    If Not VerwaltungPlausibel(ws, z, m) Then
        Protokoll "Fehler", "Speichern " & blatt & " Zeile " & z & ": Verwaltungsspalten (ID/Rev) passen nicht, nicht gespeichert."
        NeuLadenMitHinweis blatt, ZEILE_PASST_NICHT
        Exit Function
    End If
    id = CLng(Val(CStr(ws.Cells(z, m + 3).Value)))
    rev = CLng(Val(CStr(ws.Cells(z, m + 4).Value)))

    If id = 0 And Len(schluessel) = 0 Then ZeileSpeichern = True: Exit Function   ' leere Zeile
    If id > 0 And Len(schluessel) = 0 Then
        NeuLadenMitHinweis blatt, "Die erste Spalte darf nicht leer sein. Die Änderung wurde nicht gespeichert." & vbLf & _
            "Löschen über Rechtsklick > '" & DATENSATZ_MENUE & "'."
        Exit Function
    End If

    On Error GoTo Fehler
    Set db = DbOeffnen()
    If id = 0 Then
        Set rs = db.OpenRecordset(blatt, DB_OPEN_DYNASET)
        rs.AddNew
        For s = 1 To n
            rs.Fields(FeldName(f(s - 1))).Value = DbWert(ws.Cells(z, s).Value, FeldTyp(f(s - 1)))
        Next s
        rs.Fields("Rev").Value = 1
        rs.Fields("GeaendertAm").Value = Now
        rs.Fields("GeaendertVon").Value = Benutzer()
        rs.Update
        rs.Bookmark = rs.LastModified
        id = rs.Fields("ID").Value
        rs.Close
        rev = 1
    Else
        ' Über das Recordset statt UPDATE mit Parametern (Parameter lieferten im Test
        ' für ein Pflichtfeld Null). Edit sperrt den Datensatz (pessimistisch);
        ' danach wird der Änderungszähler geprüft.
        Set rs = db.OpenRecordset("SELECT * FROM [" & blatt & "] WHERE [ID] = " & id, DB_OPEN_DYNASET)
        If Not rs.EOF Then
            passt = schluesselGeaendert Or _
                    StrComp(Trim$(CStr(Nz0(rs.Fields(FeldName(f(0))).Value))), schluessel, vbTextCompare) = 0
            If Not passt Then
                rs.Close
                db.Close
                Set db = Nothing
                Protokoll "Fehler", "Speichern " & blatt & " Zeile " & z & ": Schlüssel '" & schluessel & _
                                    "' passt nicht zum Datensatz mit ID " & id & ", nicht gespeichert."
                NeuLadenMitHinweis blatt, ZEILE_PASST_NICHT
                Exit Function
            End If
            rs.Edit
            If CLng(Val(CStr(Nz0(rs.Fields("Rev").Value)))) <> rev Then
                rs.CancelUpdate
                rs.Close
                Set rs = Nothing
            End If
        Else
            rs.Close
            Set rs = Nothing
        End If
        If rs Is Nothing Then
            info = AenderungsInfo(db, blatt, id)
            db.Close
            Set db = Nothing
            NeuLadenMitHinweis blatt, "Die Änderung wurde NICHT gespeichert." & vbLf & vbLf & info & vbLf & vbLf & _
                "Das Blatt zeigt jetzt den aktuellen Stand. Bitte die Änderung bei Bedarf erneut eingeben."
            Exit Function
        End If
        For s = 1 To n
            rs.Fields(FeldName(f(s - 1))).Value = DbWert(ws.Cells(z, s).Value, FeldTyp(f(s - 1)))
        Next s
        rs.Fields("Rev").Value = rev + 1
        rs.Fields("GeaendertAm").Value = Now
        rs.Fields("GeaendertVon").Value = Benutzer()
        rs.Update
        rs.Close
        rev = rev + 1
    End If
    db.Close
    Set db = Nothing
    VerwaltungSchreiben ws, z, m, id, rev
    ZeileSpeichern = True
    Exit Function

Fehler:
    Dim nr As Long, txt As String
    nr = Err.Number: txt = Err.Description
    On Error Resume Next
    If Not db Is Nothing Then db.Close
    If nr = 3022 Then
        If blatt = "Einstellungen" Then
            txt = "Die Einstellung '" & schluessel & "' gibt es für diesen Arbeitsplatz (Spalte Arbeitsplatz, leer = alle) schon."
        Else
            txt = "'" & schluessel & "' gibt es schon (erste Spalte muss eindeutig sein)."
        End If
    End If
    Protokoll "Fehler", "Speichern " & blatt & " Zeile " & z & ": " & txt
    NeuLadenMitHinweis blatt, "Die Änderung wurde NICHT gespeichert:" & vbLf & txt
End Function

' Verwaltungsspalten einer Zeile plausibel? ID und Rev leer oder ganze Zahlen (kein Datum,
' kein Text); ohne ID dürfen auch "Geändert am/von" nicht gefüllt sein (ab PDF2E 1.64.7).
Private Function VerwaltungPlausibel(ByVal ws As Worksheet, ByVal z As Long, ByVal m As Long) As Boolean
    Dim v As Variant, s As Long
    For s = m + 3 To m + 4
        v = ws.Cells(z, s).Value
        If Not IsEmpty(v) Then
            If VarType(v) = vbDate Or VarType(v) = vbBoolean Or IsError(v) Then Exit Function
            If Not IsNumeric(v) Then Exit Function
            If CDbl(v) <> Int(CDbl(v)) Or CDbl(v) < 0 Then Exit Function
        End If
    Next s
    If Val(CStr(ws.Cells(z, m + 3).Value)) = 0 Then
        If Len(CStr(ws.Cells(z, m + 1).Value)) > 0 Or Len(CStr(ws.Cells(z, m + 2).Value)) > 0 Then Exit Function
    End If
    VerwaltungPlausibel = True
End Function

' Wer hat den Datensatz zuletzt geändert (oder gelöscht)?
Private Function AenderungsInfo(ByVal db As Object, ByVal blatt As String, ByVal id As Long) As String
    Dim rs As Object
    Set rs = db.OpenRecordset("SELECT [GeaendertAm], [GeaendertVon] FROM [" & blatt & "] WHERE [ID] = " & id)
    If rs.EOF Then
        AenderungsInfo = "Der Datensatz wurde inzwischen an einem anderen Platz gelöscht."
    Else
        AenderungsInfo = "Der Datensatz wurde inzwischen von " & Nz0(rs.Fields("GeaendertVon").Value) & _
                         " am " & Format$(rs.Fields("GeaendertAm").Value, "dd.mm.yyyy hh:nn:ss") & " geändert."
    End If
    rs.Close
End Function

Private Sub VerwaltungSchreiben(ByVal ws As Worksheet, ByVal z As Long, ByVal m As Long, ByVal id As Long, ByVal rev As Long)
    Dim ereignisse As Boolean
    ereignisse = Application.EnableEvents
    Application.EnableEvents = False
    mIntern = True
    VerwaltungsspaltenSicherstellen ws, m
    ws.Cells(z, m + 1).Value = Now
    ws.Cells(z, m + 2).Value = Benutzer()
    ws.Cells(z, m + 3).Value = id
    ws.Cells(z, m + 4).Value = rev
    mIntern = False
    Application.EnableEvents = ereignisse
End Sub

'------------------------------------------------------------------------------
' Datensatz löschen (Kontextmenü der Zelle)
'------------------------------------------------------------------------------
Public Sub DatensatzLoeschen()
    Dim ws As Worksheet, n As Long, z As Long, id As Long, rev As Long, db As Object, info As String
    Set ws = ActiveSheet
    If Not IstDatenblatt(ws.Name) Then Exit Sub
    n = MetaSpalte(ws.Name) - 1
    z = ActiveCell.Row
    If z < 2 Then Exit Sub
    id = CLng(Val(CStr(ws.Cells(z, n + 3).Value)))
    rev = CLng(Val(CStr(ws.Cells(z, n + 4).Value)))
    If id = 0 Then
        MsgBox "In dieser Zeile steht kein gespeicherter Datensatz.", vbInformation, TOOL_NAME
        Exit Sub
    End If
    If MsgBox("Datensatz '" & ws.Cells(z, 1).Value & "' im Blatt '" & ws.Name & "' für alle Plätze löschen?", _
              vbYesNo + vbQuestion + vbDefaultButton2, TOOL_NAME) <> vbYes Then Exit Sub
    On Error GoTo Fehler
    Set db = DbOeffnen()
    db.Execute "DELETE FROM [" & ws.Name & "] WHERE [ID] = " & id & " AND [Rev] = " & rev, DB_FAIL_ON_ERROR
    If db.RecordsAffected = 0 Then
        info = AenderungsInfo(db, ws.Name, id)
        db.Close
        NeuLadenMitHinweis ws.Name, "Nicht gelöscht. " & info
        Exit Sub
    End If
    db.Close
    Protokoll "Info", "Datensatz '" & ws.Cells(z, 1).Value & "' im Blatt '" & ws.Name & "' gelöscht."
    BlattLaden ws.Name
    Exit Sub
Fehler:
    If Not db Is Nothing Then db.Close
    MsgBox "Löschen fehlgeschlagen:" & vbLf & FehlerMitHinweis(Err.Number, Err.Description), vbExclamation, TOOL_NAME
End Sub

Private Sub KontextmenueAnlegen()
    Dim c As Object
    KontextmenueEntfernen
    On Error Resume Next
    Set c = Application.CommandBars("Cell").Controls.Add(Type:=1, Temporary:=True)   ' 1 = msoControlButton
    c.Caption = DATENSATZ_MENUE
    c.OnAction = "'" & ThisWorkbook.Name & "'!DatensatzLoeschen"
    c.BeginGroup = True
    c.Tag = "PDF2E_Datensatz"
End Sub

' Beim Wechsel zurück in diese Mappe (Workbook_Activate)
Public Sub DatenMappeAktiviert()
    If Not DatenAktiv() Then Exit Sub
    If IstDatenblatt(ActiveSheet.Name) Then KontextmenueAnlegen
End Sub

Public Sub KontextmenueEntfernen()
    Dim c As Object
    On Error Resume Next
    Do
        Set c = Nothing
        Set c = Application.CommandBars("Cell").FindControl(Tag:="PDF2E_Datensatz")
        If c Is Nothing Then Exit Do
        c.Delete
    Loop
End Sub

'------------------------------------------------------------------------------
' Verarbeitungsprotokoll (Tabelle Verarbeitung)
'------------------------------------------------------------------------------
' Text "erzeugt am ... von ... (Rechner)" oder leer, wenn unbekannt
' Rückfrage, wenn eine Rechnung schon erzeugt wurde (beim Einlesen und beim
' Überschreiben der E-Rechnung)? Einstellung "Rückfrage bei erzeugter Rechnung":
' leer/Nein = nie (nur Info im Protokoll), Ja = immer, Andere Plätze = nur wenn
' die Rechnung an einem anderen Rechner erzeugt wurde (fremd).
Public Function ErzeugtRueckfrage(ByVal fremd As Boolean) As Boolean
    Select Case UCase$(Trim$(EinstellungOderLeer("Rückfrage bei erzeugter Rechnung")))
        Case "JA": ErzeugtRueckfrage = True
        Case "ANDERE PLÄTZE", "ANDERE PLAETZE", "ANDERE": ErzeugtRueckfrage = fremd
    End Select
End Function

' fremd = True, wenn sie an einem anderen Rechner erzeugt wurde
Public Function VerarbeitungInfo(ByVal rechNr As String, Optional ByRef fremd As Boolean) As String
    Dim db As Object, rs As Object
    If Not DatenAktiv() Or Len(rechNr) = 0 Then Exit Function
    On Error GoTo Fehler
    Set db = DbOeffnen()
    Set rs = db.OpenRecordset("SELECT * FROM Verarbeitung WHERE RechNr = '" & Replace(rechNr, "'", "''") & "'")
    If Not rs.EOF Then
        VerarbeitungInfo = "Rechnung " & rechNr & " wurde am " & Format$(rs.Fields("ErzeugtAm").Value, "dd.mm.yyyy hh:nn") & _
            " von " & Nz0(rs.Fields("ErzeugtVon").Value) & " (Platz " & Nz0(rs.Fields("Rechner").Value) & ") erzeugt"
        fremd = (StrComp(Nz0(rs.Fields("Rechner").Value), Rechner(), vbTextCompare) <> 0)
        If Not IsNull(rs.Fields("MailAm").Value) Then
            VerarbeitungInfo = VerarbeitungInfo & ", E-Mail erstellt am " & Format$(rs.Fields("MailAm").Value, "dd.mm.yyyy hh:nn") & _
                " von " & Nz0(rs.Fields("MailVon").Value)
        End If
        VerarbeitungInfo = VerarbeitungInfo & "."
    End If
    rs.Close
    db.Close
    Exit Function
Fehler:
    If Not db Is Nothing Then db.Close
    Protokoll "Warnung", "Verarbeitungsprotokoll nicht lesbar: " & Err.Description
End Function

' Zeitpunkte laut Verarbeitungsprotokoll im Format des Stapelfensters (dd.mm. hh:nn,
' aus einem anderen Jahr dd.mm.yy hh:nn); leer = keiner
Public Sub VerarbeitungZeitpunkte(ByVal rechNr As String, ByRef erzeugtAm As String, ByRef mailAm As String)
    Dim db As Object, rs As Object
    If Not DatenAktiv() Or Len(rechNr) = 0 Then Exit Sub
    On Error GoTo Fehler
    Set db = DbOeffnen()
    Set rs = db.OpenRecordset("SELECT ErzeugtAm, MailAm FROM Verarbeitung WHERE RechNr = '" & Replace(rechNr, "'", "''") & "'")
    If Not rs.EOF Then
        If Not IsNull(rs.Fields("ErzeugtAm").Value) Then erzeugtAm = StapelZeit(rs.Fields("ErzeugtAm").Value)
        If Not IsNull(rs.Fields("MailAm").Value) Then mailAm = StapelZeit(rs.Fields("MailAm").Value)
    End If
    rs.Close
    db.Close
    Exit Sub
Fehler:
    If Not db Is Nothing Then db.Close
End Sub

Private Function StapelZeit(ByVal d As Date) As String
    If Year(d) = Year(Date) Then StapelZeit = Format$(d, "dd.mm. hh:nn") Else StapelZeit = Format$(d, "dd.mm.yy hh:nn")
End Function

' Pfad der erzeugten E-Rechnung laut Verarbeitungsprotokoll ("" = keiner)
Public Function VerarbeitungAusgabedatei(ByVal rechNr As String) As String
    Dim db As Object, rs As Object
    If Not DatenAktiv() Or Len(rechNr) = 0 Then Exit Function
    On Error GoTo Fehler
    Set db = DbOeffnen()
    Set rs = db.OpenRecordset("SELECT Ausgabedatei FROM Verarbeitung WHERE RechNr = '" & Replace(rechNr, "'", "''") & "'")
    If Not rs.EOF Then VerarbeitungAusgabedatei = Nz0(rs.Fields("Ausgabedatei").Value)
    rs.Close
    db.Close
    Exit Function
Fehler:
    If Not db Is Nothing Then db.Close
End Function

' Nach dem Erzeugen: Datensatz anlegen oder aktualisieren
Public Sub VerarbeitungErzeugt(ByVal rechNr As String, ByVal quelle As String, ByVal ziel As String, _
                               ByVal empfaenger As String, ByVal brutto As Currency, ByVal status As String)
    Dim db As Object, rs As Object
    If Not DatenAktiv() Then Exit Sub
    On Error GoTo Fehler
    Set db = DbOeffnen()
    Set rs = db.OpenRecordset("SELECT * FROM Verarbeitung WHERE RechNr = '" & Replace(rechNr, "'", "''") & "'", DB_OPEN_DYNASET)
    If rs.EOF Then
        rs.AddNew
        rs.Fields("RechNr").Value = rechNr
    Else
        rs.Edit
        rs.Fields("MailAm").Value = Null
        rs.Fields("MailVon").Value = Null
    End If
    rs.Fields("Quelldatei").Value = Left$(quelle, 255)
    rs.Fields("Ausgabedatei").Value = Left$(ziel, 255)
    rs.Fields("Empfaenger").Value = Left$(empfaenger, 255)
    rs.Fields("Brutto").Value = brutto
    rs.Fields("Status").Value = status
    rs.Fields("ErzeugtAm").Value = Now
    rs.Fields("ErzeugtVon").Value = Benutzer()
    rs.Fields("Rechner").Value = Rechner()
    rs.Update
    rs.Close
    db.Close
    Exit Sub
Fehler:
    If Not db Is Nothing Then db.Close
    Protokoll "Warnung", "Verarbeitungsprotokoll nicht geschrieben: " & Err.Description
End Sub

' Nach dem E-Mail-Entwurf
Public Sub VerarbeitungMail(ByVal rechNr As String)
    Dim db As Object, qd As Object
    If Not DatenAktiv() Or Len(rechNr) = 0 Then Exit Sub
    On Error GoTo Fehler
    Set db = DbOeffnen()
    Set qd = db.CreateQueryDef("", "UPDATE Verarbeitung SET MailAm = [pAm], MailVon = [pVon] WHERE RechNr = [pNr]")
    qd.Parameters("pAm").Value = Now
    qd.Parameters("pVon").Value = Benutzer()
    qd.Parameters("pNr").Value = rechNr
    qd.Execute DB_FAIL_ON_ERROR
    db.Close
    Exit Sub
Fehler:
    If Not db Is Nothing Then db.Close
    Protokoll "Warnung", "Verarbeitungsprotokoll (Mail) nicht geschrieben: " & Err.Description
End Sub

'------------------------------------------------------------------------------
' Import von Stammdaten aus einer Arbeitsmappe
'------------------------------------------------------------------------------
' Makro: Stammdaten einer älteren PDF2E-Mappe übernehmen. Nur fehlende
' Schlüssel werden angelegt, vorhandene Datensätze bleiben unverändert.
Public Sub StammdatenAusMappeUebernehmen()
    Dim pfad As Variant, wb As Workbook, ereignisse As Boolean
    If Not DatenAktiv() Then
        MsgBox "Kein Backend eingestellt (Einstellung 'Backend-Pfad').", vbExclamation, TOOL_NAME
        Exit Sub
    End If
    pfad = Application.GetOpenFilename("Excel-Arbeitsmappen (*.xlsm;*.xlsx),*.xlsm;*.xlsx", , "Mappe mit den Stammdaten auswählen")
    If VarType(pfad) = vbBoolean Then Exit Sub
    If StrComp(CStr(pfad), ThisWorkbook.FullName, vbTextCompare) = 0 Then
        MsgBox "Bitte eine andere Mappe als diese auswählen.", vbExclamation, TOOL_NAME
        Exit Sub
    End If
    On Error GoTo Fehler
    ereignisse = Application.EnableEvents
    Application.EnableEvents = False
    Set wb = Workbooks.Open(CStr(pfad), UpdateLinks:=0, ReadOnly:=True)
    Application.EnableEvents = ereignisse
    ImportAusMappe wb, False, Array("Brauerei", "Bankkonten", "Zahlungskonditionen", "Empfaenger", "Pfandartikel", BLATT_LIEFERORTE)
    wb.Close False
    StammdatenLaden
    MsgBox "Übernahme abgeschlossen. Einzelheiten im Blatt 'Protokoll'.", vbInformation, TOOL_NAME
    Exit Sub
Fehler:
    Application.EnableEvents = ereignisse
    If Not wb Is Nothing Then wb.Close False
    MsgBox "Übernahme fehlgeschlagen:" & vbLf & FehlerMitHinweis(Err.Number, Err.Description), vbExclamation, TOOL_NAME
End Sub

' Blätter einer Mappe ins Backend übernehmen (nur fehlende Schlüssel).
' erstbefuellung = True: aus dieser Mappe beim Anlegen des Backends.
Private Sub ImportAusMappe(ByVal wb As Workbook, ByVal erstbefuellung As Boolean, ByVal liste As Variant)
    Dim t As Variant, ws As Worksheet, f As Variant, n As Long, z As Long, s As Long
    Dim db As Object, rs As Object, schluessel As String, neu As Long, da As Long, krit As String, nQ As Long
    Set db = DbOeffnen()
    For Each t In liste
        Set ws = Nothing
        On Error Resume Next
        Set ws = wb.Worksheets(CStr(t))
        On Error GoTo 0
        If Not ws Is Nothing Then
            f = Felder(CStr(t))
            n = UBound(f) + 1
            neu = 0: da = 0
            ' Ältere Mappe mit weniger Datenspalten: nur bis vor die Verwaltungsspalten lesen
            nQ = n
            For s = 2 To n
                If CStr(ws.Cells(1, s).Value) = "Geändert am" Then nQ = s - 1: Exit For
            Next s
            Set rs = db.OpenRecordset(CStr(t), DB_OPEN_DYNASET)
            For z = 2 To LetzteZeile(ws, 1)
                schluessel = Trim$(CStr(ws.Cells(z, 1).Value))
                If IstPlatzEinstellung(CStr(t), schluessel) Then schluessel = ""     ' gehört nicht ins Backend
                If Len(schluessel) > 0 Then
                    krit = "[" & FeldName(f(0)) & "] = '" & Replace(schluessel, "'", "''") & "'"
                    If CStr(t) = "Einstellungen" Then krit = krit & " AND [Arbeitsplatz] = '" & _
                        Replace(CStr(DbWert(ws.Cells(z, 4).Value, "A")), "'", "''") & "'"
                    rs.FindFirst krit
                    If rs.NoMatch Then
                        rs.AddNew
                        For s = 1 To nQ
                            rs.Fields(FeldName(f(s - 1))).Value = DbWert(ws.Cells(z, s).Value, FeldTyp(f(s - 1)))
                        Next s
                        rs.Fields("Rev").Value = 1
                        rs.Fields("GeaendertAm").Value = Now
                        rs.Fields("GeaendertVon").Value = Benutzer()
                        rs.Update
                        neu = neu + 1
                    Else
                        da = da + 1
                    End If
                End If
            Next z
            rs.Close
            If Not erstbefuellung And neu > 0 Then
                Protokoll "Info", "Übernahme " & t & ": " & neu & " neu, " & da & " bereits vorhanden (unverändert)."
            End If
        End If
    Next t
    db.Close
End Sub

'------------------------------------------------------------------------------
' Hilfen
'------------------------------------------------------------------------------
' Platzbezogene Einstellungen (Blatt Arbeitsplatz, vom Starter gesetzt) nie ins Backend
Private Function IstPlatzEinstellung(ByVal tabelle As String, ByVal schluessel As String) As Boolean
    If tabelle <> "Einstellungen" Then Exit Function
    IstPlatzEinstellung = (schluessel = "Backend-Pfad") Or (PlatzWert(schluessel) <> vbNullChar)
End Function

Private Function DatenBlatt(ByVal name As String) As Worksheet
    On Error Resume Next
    Set DatenBlatt = ThisWorkbook.Worksheets(name)
    If DatenBlatt Is Nothing And name = BLATT_PFANDARTIKEL Then
        On Error GoTo 0
        PfandartikelSicherstellen
        Set DatenBlatt = ThisWorkbook.Worksheets(name)
    ElseIf DatenBlatt Is Nothing And name = BLATT_LIEFERORTE Then
        On Error GoTo 0
        LieferorteSicherstellen
        Set DatenBlatt = ThisWorkbook.Worksheets(name)
    End If
End Function

Private Function FeldVorhanden(ByVal rs As Object, ByVal name As String) As Boolean
    Dim fld As Object
    For Each fld In rs.Fields
        If StrComp(fld.Name, name, vbTextCompare) = 0 Then FeldVorhanden = True: Exit Function
    Next fld
End Function

Private Function OrdnerExistiert(ByVal ordner As String) As Boolean
    OrdnerExistiert = OrdnerVorhanden(ordner)
End Function

' Wert aus der Zelle für die Datenbank: leer = Null
Private Function DbWert(ByVal v As Variant, ByVal typ As String) As Variant
    Dim s As String
    If IsError(v) Then DbWert = Null: Exit Function
    s = Trim$(CStr(v))
    If Len(s) = 0 Then
        If typ = "A" Then DbWert = "*" Else DbWert = Null
        Exit Function
    End If
    Select Case typ
        Case "N": If IsNumeric(v) Then DbWert = CDbl(v) Else DbWert = Null
        Case "T": DbWert = Left$(s, 255)
        Case "A": DbWert = Left$(s, 100)
        Case Else: DbWert = CStr(v)
    End Select
End Function

' Wert aus der Datenbank für die Zelle
Private Function ZellWert(ByVal v As Variant, ByVal typ As String) As Variant
    If IsNull(v) Then ZellWert = Empty: Exit Function
    If typ = "A" And v = "*" Then ZellWert = Empty: Exit Function
    ZellWert = v
End Function

Private Function Nz0(ByVal v As Variant) As Variant
    If IsNull(v) Then Nz0 = "" Else Nz0 = v
End Function

Private Function OrdnerVon(ByVal pfad As String) As String
    OrdnerVon = OrdnerVonPfad(pfad)
End Function

Private Function DateiStamm(ByVal pfad As String) As String
    Dim d As String
    d = Mid$(pfad, InStrRev(pfad, "\") + 1)
    If InStrRev(d, ".") > 0 Then d = Left$(d, InStrRev(d, ".") - 1)
    DateiStamm = d
End Function
