Attribute VB_Name = "modStapel"
'==============================================================================
' Stapel - mehrere Rechnungen nacheinander bearbeiten (gemeinsam für PDF2E, XL2E, TXT2E)
'
' Quellen: TXT2E eine Spool-Datei mit mehreren Rechnungen (modSpool.StapelAusSpool),
' PDF2E/XL2E mehrere ins Ablagefenster gezogene Dateien (StapelAusDateien, ab
' PDF2E 1.41.0 / XL2E 1.32.0 / TXT2E 1.14.0), XL2E auch eine Sammeldatei mit
' mehreren Rechnungen (modSammel, ab XL2E 1.51.0; Spalte Herkunft = Sammeldatei).
' Ab PDF2E 1.61.0 / XL2E 1.53.0 / TXT2E 1.33.0 (Frank 16.12.2026): Ist das Stapelfenster
' offen, wird eine einzelne Datei angehängt (StapelAnhaengen), ebenso eine Spool- oder
' Sammeldatei mit höchstens "Stapel anhängen bis" Rechnungen (Standard 5); mehrere
' abgelegte Dateien oder mehr Rechnungen ergeben einen neuen Stapel. Ist das Fenster
' zu, wird eine einzelne Datei (PDF2E/XL2E) still ein Stapel mit einer Zeile
' (Einzelstapel, Zelle N5), den "Stapel anzeigen" zeigt; ein Einzelstapel erscheint nie
' von selbst, fragt nicht beim Schließen und wird von der nächsten einzelnen Datei
' ohne Rückfrage ersetzt. "Stapel leeren" im Fenster: alle oder nur erledigte entfernen.
' Mehr Rechnungen als "Stapel max. Rechnungen": Rückfrage, nie abschneiden
' (StapelGrenzeOk, ab PDF2E 1.59.0 / XL2E 1.51.0 / TXT2E 1.31.0). StapelAnlegen legt eine Liste an
' (verborgenes Blatt "Stapel", legt der Code bei Bedarf selbst an), prüft alle
' Rechnungen vorab (einlesen und prüfen wie sonst, ohne E-Rechnung) und zeigt das
' Stapelfenster (frmStapel, nicht modal). Bearbeitet wird immer EINE Rechnung im
' Blatt Rechnung, mit den gewohnten Schaltflächen. Mails entstehen weiter einzeln
' (jeder Entwurf wird angesehen).
' Mehrfachauswahl (ab PDF2E 1.65.0 / XL2E 1.57.0 / TXT2E 1.37.0, Frank 30.12.2026):
' Strg+Klick und Umschalt+Klick markieren mehrere Zeilen, ohne zu laden (mMarkiert).
' Dann gelten "Prüfen" und "E-Rechnung erzeugen" im Fenster für die markierten
' (StapelMarkiertePruefen, StapelMarkierteErzeugen): einlesen und prüfen wie die
' Vorprüfung, beim Erzeugen eine Rückfrage vorab (mit Warnung ja/nein), dann ohne
' Meldungen je Rechnung (modZugferd.ZugferdErzeugenSerie) und am Ende eine Übersicht.
' Ein einfacher Klick hebt die Markierung auf und lädt wie bisher.
'
' Spalten im Fenster: Nr, RE-Nr, Kd-Nr, Name, Betrag, Geprüft, E-Rechnung, E-Mail,
' Hinweis. Rot = Fehler, Orange = Warnung, Grün = E-Rechnung erzeugt, Grau =
' zurückgestellt. "Nächste Rechnung" hält an, wenn für die aktuelle Rechnung noch
' keine E-Rechnung erzeugt ist (Rückfrage).
' Klick auf eine Spaltenüberschrift sortiert die Liste nach dieser Spalte, ein
' zweiter Klick dreht die Richtung um (StapelSpalteKlick/StapelReihenfolge, ab
' PDF2E 1.64.8 / XL2E 1.56.7 / TXT2E 1.36.8, Frank 28.12.2026). Sortiert wird nur die
' Anzeige, das Blatt Stapel bleibt in der Reihenfolge der Datei. "Nächste Rechnung"
' folgt der angezeigten Reihenfolge. Leere Werte stehen immer unten.
'
' Status kommt aus dem Ablauf selbst: modEinlesen, modZugferd und modMail rufen
' über ProduktAufruf StapelEingelesen, StapelErzeugt und StapelMail auf (in
' allen drei Produkten, seit der Stapel gemeinsam ist).
' Bei Mehrplatz zeigt das Verarbeitungsprotokoll (modDaten) zusätzlich, was
' schon an einem anderen Platz oder früher erzeugt wurde.
'==============================================================================
Option Explicit

Public Const BLATT_STAPEL As String = "Stapel"

Private Const S_NR As Long = 1
Private Const S_RENR As Long = 2
Private Const S_KDNR As Long = 3
Private Const S_NAME As Long = 4
Private Const S_BETRAG As Long = 5
Private Const S_PRUEF As Long = 6          ' OK, Warnung, Fehler, Keine E-Rechnung
Private Const S_HINWEIS As Long = 7
Private Const S_ERECH As Long = 8          ' Zeitpunkt E-Rechnung erzeugt
Private Const S_MAIL As Long = 9           ' Zeitpunkt E-Mail-Entwurf
Private Const S_TEIL As Long = 10          ' Teildatei (modSpool) bzw. abgelegte Datei
Private Const S_ZURUECK As Long = 11       ' "x" = zurückgestellt
Private Const S_HERKUNFT As Long = 12      ' Sammeldatei, aus der die Teildatei stammt (XL2E)
Private Const S_LETZTE As Long = 12
Private Const ZELLE_SPOOL As String = "N1"
Private Const ZELLE_AKTUELL As String = "N2"
Private Const ZELLE_ERGEBNIS As String = "N3"
Private Const ZELLE_ART As String = "N4"    ' "Spool" oder "Dateien"
Private Const ZELLE_EINZEL As String = "N5" ' "x" = Einzelstapel (eine Datei, Fenster nicht geöffnet)
Private Const ART_DATEIEN As String = "Dateien"
Private Const MAX_EINSTELLUNG As String = "Stapel max. Rechnungen"
Private Const MAX_ALT As String = "Stapel max. Dateien"         ' Name bis PDF2E 1.58 / XL2E 1.50, wird weiter gelesen
Private Const MAX_VORGABE As Long = 50
Private Const ANHAENGEN_EINSTELLUNG As String = "Stapel anhängen bis"
Private Const ANHAENGEN_VORGABE As Long = 5
Private Const FENSTER_SCHLUESSEL As String = "Stapel"   ' gemerkte Lage in der Registry (modFenster)

Public Const PRUEF_OK As String = "OK"
Public Const PRUEF_WARNUNG As String = "Warnung"
Public Const PRUEF_FEHLER As String = "Fehler"
Public Const PRUEF_KEINE As String = "Keine E-Rechnung nötig"

Private mVorgabe As String          ' Teildatei für den nächsten Aufruf von QuelleAuswaehlen
Private mZeigen As Boolean          ' Fenster nach dem Einlesen anzeigen (neuer Stapel)
Private mGeschlossen As Boolean     ' mit Schließen/X verborgen: erst "Stapel anzeigen" holt es zurück
Private mLinks As Single            ' letzte Position des Fensters (beim Verbergen gemerkt)
Private mOben As Single
Private mKlickZeile As Long         ' per Klick gewählte Zeile, geladen nach dem Ereignis
Private mAnzeigeZeile As Long       ' per Doppelklick gewählte Zeile, Datei wird im Editor gezeigt
Private mDoppelGemeldet As Boolean  ' erster Doppelklick einmal ins Protokoll (Fehlersuche)
Private mPruefung As Boolean        ' Stapelprüfung läuft (StapelVorpruefen, Excel gesperrt)
Private mSortSpalte As Long         ' Sortierung der Liste: Spalte 0-8 (0 = Nr = Reihenfolge im Stapel)
Private mSortAb As Boolean          ' True = absteigend
Private mSortKlick As Long          ' angeklickte Spaltenüberschrift + 1, sortiert nach dem Ereignis
Private mMarkiert As String         ' mit Strg/Umschalt markierte Zeilen des Blatts Stapel, ";2;5;"; leer = keine Mehrfachauswahl
Private mLaufText As String         ' Text unter der Liste während gesperrter Läufe (leer = Prüfung)

'------------------------------------------------------------------------------
' Stapel anlegen (aus modProdukt.QuelleAuswaehlen)
'------------------------------------------------------------------------------

' Stapel ersetzen, wenn der alte noch offene Rechnungen hat? (Rückfrage)
Public Function StapelErsetzenOk(ByVal neu As String) As Boolean
    Dim offen As Long
    offen = StapelOffen()                   ' Einzelstapel: 0, also ohne Rückfrage
    If offen > 0 Then
        If MsgBox("Im Stapel sind noch " & offen & " Rechnung(en) ohne E-Rechnung (" & _
                  DateiName(CStr(StapelBlatt().Range(ZELLE_SPOOL).Value)) & ")." & vbLf & vbLf & _
                  "Durch " & neu & " ersetzen?", vbYesNo + vbQuestion + vbDefaultButton2, TOOL_NAME) <> vbYes Then Exit Function
    End If
    StapelErsetzenOk = True
End Function

' PDF2E/XL2E: eine einzelne Datei abgelegt, während ein Stapel besteht (ab PDF2E
' 1.46.0 / XL2E 1.37.0). Ja = Stapel schließen und Datei einlesen, Nein = Datei
' einlesen, Stapel behalten, Abbrechen = nichts tun (Rückgabe False).
Public Function StapelEinzelDateiOk(ByVal datei As String) As Boolean
    Dim n As Long, offen As Long
    n = StapelAnzahl()
    If n = 0 Then StapelEinzelDateiOk = True: Exit Function
    offen = StapelOffen()
    Select Case MsgBox("Abgelegt wurde eine einzelne Datei:" & vbLf & "  " & DateiName(datei) & vbLf & vbLf & _
                       "Das Stapelfenster enthält noch " & n & " Rechnung(en)" & _
                       IIf(offen > 0, ", davon " & offen & " ohne E-Rechnung", ", alle erledigt") & "." & vbLf & vbLf & _
                       "Ja = Stapel schließen und die Datei einlesen" & vbLf & _
                       "Nein = Datei einlesen, Stapel behalten" & vbLf & _
                       "Abbrechen = nichts tun", _
                       vbYesNoCancel + vbQuestion + IIf(offen > 0, vbDefaultButton2, vbDefaultButton1), TOOL_NAME)
        Case vbYes
            StapelLeeren
            StapelSchliessen
            Protokoll "Info", "Stapel geschlossen (einzelne Datei abgelegt)."
            StapelEinzelDateiOk = True
        Case vbNo
            StapelEinzelDateiOk = True
    End Select
End Function

' Neuen Stapel anlegen: dateien = je Rechnung eine Datei (Teildatei bzw. abgelegte
' Datei), nummern = RE-Nr bzw. Dateiname bis zum Einlesen; quelle = Spool-Datei
' bzw. Bezeichnung, art = "Spool" oder "Dateien"; herkunft = je Datei die
' Sammeldatei (XL2E) oder leer. Prüft alle vorab und gibt die Datei der ersten
' offenen Rechnung zurück (leer = keine offene, Fenster wird gezeigt).
Public Function StapelAnlegen(ByVal dateien As Collection, ByVal nummern As Collection, ByVal quelle As String, _
                              ByVal art As String, ByVal ergebnis As String, Optional ByVal herkunft As Collection = Nothing) As String
    Dim ws As Worksheet, i As Long, z As Long
    StapelLeeren
    Set ws = StapelBlatt()
    If Len(CStr(ws.Cells(1, S_HERKUNFT).Value)) = 0 Then ws.Cells(1, S_HERKUNFT).Value = "Herkunft"   ' Blatt aus älterer Version
    ws.Range(ZELLE_SPOOL).Value = quelle
    ws.Range(ZELLE_ERGEBNIS).Value = ergebnis
    ws.Range(ZELLE_ART).Value = art
    For i = 1 To dateien.Count
        ws.Cells(i + 1, S_NR).Value = i
        ws.Cells(i + 1, S_RENR).Value = "'" & CStr(nummern(i))
        ws.Cells(i + 1, S_TEIL).Value = CStr(dateien(i))
        If Not herkunft Is Nothing Then ws.Cells(i + 1, S_HERKUNFT).Value = CStr(herkunft(i))
    Next i
    mGeschlossen = False
    On Error Resume Next                    ' Liste zuerst zeigen, dann Zeile für Zeile prüfen
    If ActiveSheet.Name <> BLATT_RECHNUNG Then ThisWorkbook.Worksheets(BLATT_RECHNUNG).Activate
    FensterZeigen
    On Error GoTo 0
    StapelVorpruefen
    z = NaechsteOffene(0)
    If z = 0 Then
        mZeigen = False
        mGeschlossen = False
        StapelAnzeigen
        Exit Function
    End If
    mZeigen = True
    StapelAnlegen = TeilVonZeile(z)
End Function

' Kein Stapel (z. B. Spool-Datei mit nur einer Rechnung): Liste leeren, Fenster schließen
Public Sub StapelAnlegenLeer()
    StapelLeeren
    StapelSchliessen
End Sub

' PDF2E/XL2E: mehrere ins Ablagefenster gezogene Dateien als Stapel (aus
' modProdukt.QuelleAuswaehlen; XL2E über modSammel.StapelAusSammlung, dort sind
' Sammeldateien schon durch ihre Teildateien ersetzt). Doppelte fallen weg.
' ergebnis = Hinweis aus dem Ablagefenster (z. B. übersprungene Dateien),
' herkunft = je Datei die Sammeldatei oder leer, bezeichnung = Kopfzeile des
' Fensters (leer = Dateiname bzw. "n abgelegte Dateien"). Rückgabe wie
' StapelAnlegen, leer = abgebrochen.
Public Function StapelAusDateien(ByVal dateien As Collection, ByVal ergebnis As String, _
                                 Optional ByVal herkunft As Collection = Nothing, Optional ByVal bezeichnung As String = "") As String
    Dim neu As New Collection, namen As New Collection, herk As New Collection, v As Variant, p As String
    Dim schluessel As String, doppelt As Long, i As Long
    On Error Resume Next
    For Each v In dateien
        i = i + 1
        p = PfadBereinigt(CStr(v))
        schluessel = LCase$(p)
        Err.Clear
        namen.Add DateiName(p), schluessel
        If Err.Number = 0 Then
            neu.Add p
            If herkunft Is Nothing Then herk.Add "" Else herk.Add CStr(herkunft(i))
        Else
            doppelt = doppelt + 1
        End If
    Next v
    Err.Clear
    On Error GoTo 0
    If doppelt > 0 Then ergebnis = Trim$(ergebnis & " " & doppelt & " doppelt abgelegt.")
    If Not StapelGrenzeOk(neu.Count, IIf(Len(bezeichnung) > 0, "Eingelesen werden sollen", "Die abgelegten Dateien enthalten")) Then Exit Function
    If Not StapelErsetzenOk(IIf(Len(bezeichnung) > 0, bezeichnung, "die abgelegten Dateien")) Then Exit Function
    If Len(bezeichnung) = 0 Then bezeichnung = IIf(neu.Count = 1, DateiName(CStr(neu(1))), neu.Count & " abgelegte Dateien")
    Protokoll "Info", "Stapel aus " & bezeichnung & ": " & neu.Count & " Rechnung(en)." & IIf(Len(ergebnis) > 0, " " & ergebnis, "")
    StapelAusDateien = StapelAnlegen(neu, namen, bezeichnung, ART_DATEIEN, ergebnis, herk)
End Function

' Mehr Rechnungen als "Stapel max. Rechnungen"? Dann Rückfrage, ob alle übernommen
' werden (die Vorprüfung dauert entsprechend). Es wird nie abgeschnitten: eine
' erneut eingelesene Datei brächte sonst wieder nur die ersten (Frank 16.12.2026).
' satz = Satzanfang, z. B. "Die Spool-Datei enthält". False = abgebrochen.
Public Function StapelGrenzeOk(ByVal anzahl As Long, ByVal satz As String) As Boolean
    Dim grenze As Long
    grenze = StapelMax()
    If anzahl <= grenze Then StapelGrenzeOk = True: Exit Function
    If MsgBox(satz & " " & anzahl & " Rechnungen." & vbLf & vbLf & _
              "Ohne Rückfrage nimmt das Stapelfenster bis zu " & grenze & " Rechnungen auf (Einstellung '" & MAX_EINSTELLUNG & "'). " & _
              "Alle " & anzahl & " Rechnungen werden vorab geprüft, das kann etwas dauern." & vbLf & vbLf & _
              "OK = alle " & anzahl & " Rechnungen übernehmen" & vbLf & "Abbrechen = nichts einlesen", _
              vbOKCancel + vbQuestion, TOOL_NAME) <> vbOK Then
        Protokoll "Info", "Stapel mit " & anzahl & " Rechnungen abgebrochen (Grenze " & grenze & ")."
        Exit Function
    End If
    Protokoll "Info", "Stapel mit " & anzahl & " Rechnungen über der Grenze " & grenze & " bestätigt."
    StapelGrenzeOk = True
End Function

' Höchstzahl Rechnungen im Stapel ohne Rückfrage: Einstellung "Stapel max.
' Rechnungen", leer = alter Name "Stapel max. Dateien", leer/ungültig = 50
Private Function StapelMax() As Long
    Dim t As String
    t = Trim$(EinstellungOderLeer(MAX_EINSTELLUNG))
    If Len(t) = 0 Then t = Trim$(EinstellungOderLeer(MAX_ALT))
    If IsNumeric(t) And Len(t) > 0 Then StapelMax = CLng(Val(t))
    If StapelMax < 2 Then StapelMax = MAX_VORGABE
End Function

' Spool-Datei bzw. Bezeichnung des aktuellen Stapels (für modSpool.StapelTeileNeu)
Public Function StapelQuelle() As String
    StapelQuelle = CStr(StapelBlatt().Range(ZELLE_SPOOL).Value)
End Function

' Alle Rechnungen des Stapels einlesen und prüfen (ohne E-Rechnung). Das Blatt
' Rechnung enthält danach die letzte; der Aufrufer liest die gewünschte neu ein.
Private Sub StapelVorpruefen(Optional ByVal von As Long = 2, Optional ByVal bis As Long = 0)
    Dim zeilen As New Collection, z As Long
    If bis = 0 Then bis = StapelAnzahl() + 1
    For z = von To bis
        zeilen.Add z
    Next z
    ZeilenPruefen zeilen
End Sub

' Die Rechnungen der Zeilen (Blatt Stapel) einlesen und prüfen, in dieser Reihenfolge
' (StapelVorpruefen, markierte Rechnungen ab PDF2E 1.65.0 / XL2E 1.57.0 / TXT2E 1.37.0)
Private Sub ZeilenPruefen(ByVal zeilen As Collection)
    Dim ws As Worksheet, z As Long, n As Long, i As Long, info As String
    Dim fremd As Boolean, erzeugtAm As String, mailAm As String
    Dim nr As Long, txt As String, quelle As String
    Set ws = StapelBlatt()
    n = zeilen.Count
    If n = 0 Then Exit Sub
    DatenHinweiseSammeln                ' Stammdaten-Hinweise einmal am Ende statt je Rechnung (ab 1.61.10)
    ' Excel sperren, Fenster bleiben bedienbar (ab PDF2E 1.64.16 / XL2E 1.56.15 /
    ' TXT2E 1.36.16): Knöpfe im Stapelfenster grau, Klicks in der Liste und Ablegen
    ' werden ignoriert, das Blatt wird bis zum Ende nicht neu gezeichnet
    PruefungSperren True
    On Error GoTo Fehler
    For i = 1 To n
        z = zeilen(i)
        Application.StatusBar = TOOL_NAME & ": Rechnung " & i & " von " & n & " wird geprüft ..."
        AktionAuffrischen                   ' lange Stapel: Sperre "läuft noch" nicht nach 10 Minuten verlieren
        KurzFreigeben
        If TeilSicherstellen(z) Then
            On Error Resume Next
            RechnungEinlesenPfad CStr(ws.Cells(z, S_TEIL).Value), True
            If Err.Number <> 0 Then
                ws.Cells(z, S_PRUEF).Value = PRUEF_FEHLER
                ws.Cells(z, S_HINWEIS).Value = "Einlesen fehlgeschlagen: " & Replace(Err.Description, vbLf, " ") & _
                    IIf(StapelAusAblage(), " (" & DateiName(CStr(ws.Cells(z, S_TEIL).Value)) & ")", "")
                Err.Clear
                On Error GoTo Fehler
            Else
                On Error GoTo Fehler
                ZeileAusRechnung z
            End If
            ' schon erzeugt (Verarbeitungsprotokoll): Zeitpunkte statt "früher" (ab PDF2E
            ' 1.48.2 / XL2E 1.39.2 / TXT2E 1.20.2), Hinweis nur bei anderem Platz
            info = VerarbeitungInfo(CStr(ws.Cells(z, S_RENR).Value), fremd)
            If Len(info) > 0 And Len(CStr(ws.Cells(z, S_ERECH).Value)) = 0 Then
                erzeugtAm = "": mailAm = ""
                VerarbeitungZeitpunkte CStr(ws.Cells(z, S_RENR).Value), erzeugtAm, mailAm
                ws.Cells(z, S_ERECH).Value = IIf(Len(erzeugtAm) > 0, erzeugtAm, "früher")
                ws.Cells(z, S_ZURUECK).Value = ""   ' erledigt: nicht mehr zurückgestellt
                If InStr(info, "E-Mail erstellt") > 0 Then ws.Cells(z, S_MAIL).Value = IIf(Len(mailAm) > 0, mailAm, "früher")
                ws.Cells(z, S_HINWEIS).Value = IIf(fremd, info, "")
            End If
        End If
        ListeAktualisieren
        KurzFreigeben
    Next i
    On Error GoTo 0
    PruefungSperren False
    Application.StatusBar = False
    Protokoll "Info", "Stapel: " & n & " Rechnungen vorab geprüft."
    DatenHinweiseZeigen
    Exit Sub

Fehler:
    ' Sperre in jedem Fall lösen, dann Fehler an den Aufrufer (AktionFehler)
    nr = Err.Number: txt = Err.Description: quelle = Err.Source
    On Error Resume Next
    PruefungSperren False
    Application.StatusBar = False
    On Error GoTo 0
    Err.Raise nr, quelle, txt
End Sub

' Stapelprüfung beginnt/endet: Excel sperren bzw. freigeben (modHilfen), Knöpfe
' im Stapelfenster grau bzw. wieder nach Auswahl, Bildschirm am Ende wieder ein
Private Sub PruefungSperren(ByVal ein As Boolean)
    On Error Resume Next
    If ein Then
        mPruefung = True
        mKlickZeile = 0: mAnzeigeZeile = 0: mSortKlick = 0
        Application.ScreenUpdating = False
        ExcelSperren
        If FensterGeladen() Then frmStapel.ListeFuellen   ' Knöpfe grau, Hinweis "Prüfung läuft"
    Else
        mPruefung = False
        mLaufText = ""
        mKlickZeile = 0: mAnzeigeZeile = 0: mSortKlick = 0   ' Klicks während der Prüfung verwerfen
        ExcelEntsperren
        Application.ScreenUpdating = True
        If FensterGeladen() Then frmStapel.ListeFuellen
    End If
End Sub

' True, solange die Stapelprüfung läuft (frmStapel: Knöpfe grau, X ohne Wirkung;
' modAblage: Ablegen wird abgelehnt)
Public Function StapelPruefungLaeuft() As Boolean
    StapelPruefungLaeuft = mPruefung And ExcelGesperrt()
End Function

' Text unter der Liste, solange Excel gesperrt ist (frmStapel)
Public Function StapelLaufText() As String
    StapelLaufText = mLaufText
    If Len(StapelLaufText) = 0 Then StapelLaufText = "Prüfung läuft. Das Fenster lässt sich schon verschieben und in der Größe ändern."
End Function

'------------------------------------------------------------------------------
' Einzelne Datei und Anhängen (PDF2E/XL2E, ab PDF2E 1.61.0 / XL2E 1.53.0)
'------------------------------------------------------------------------------

' Stapelfenster offen (nicht mit Schließen/X verborgen, nur beim Wechsel aufs Blatt
' Start ausgeblendet zählt als offen) und ein Stapel aus abgelegten Dateien? TXT2E nie.
Public Function StapelFensterAktiv() As Boolean
    On Error Resume Next
    If mGeschlossen Then Exit Function
    If Not FensterGeladen() Then Exit Function
    StapelFensterAktiv = Not StapelIstEinzel()
End Function

' Darf eine Datei mit anzahl Rechnungen an den offenen Stapel (Art "Dateien" bzw.
' "Spool") angehängt werden? Eine Rechnung immer, mehr bis "Stapel anhängen bis".
Public Function StapelAnhaengenMoeglich(ByVal art As String, ByVal anzahl As Long) As Boolean
    Dim bis As Long
    If Len(art) = 0 Then art = ART_DATEIEN
    If Not StapelFensterAktiv() Then Exit Function
    If StapelAnzahl() > 0 And CStr(StapelBlatt().Range(ZELLE_ART).Value) <> art Then Exit Function
    bis = AnhaengenBis()
    If bis < 1 Then bis = 1
    StapelAnhaengenMoeglich = (anzahl >= 1 And anzahl <= bis)
End Function

' Einstellung "Stapel anhängen bis": leer/ungültig = 5, 0 = nur einzelne Rechnungen
Private Function AnhaengenBis() As Long
    Dim t As String
    t = Trim$(EinstellungOderLeer(ANHAENGEN_EINSTELLUNG))
    If Len(t) > 0 And IsNumeric(t) Then AnhaengenBis = CLng(Val(t)) Else AnhaengenBis = ANHAENGEN_VORGABE
    If AnhaengenBis < 0 Then AnhaengenBis = ANHAENGEN_VORGABE
End Function

' Eine Datei wird eingelesen (abgelegt oder über die Dateiauswahl), aus
' modProdukt.QuelleAuswaehlen. Fenster offen: anhängen. Sonst Einzelstapel mit
' einer Zeile, ohne Fenster; besteht ein richtiger Stapel, Rückfrage wie bisher.
' Rückgabe: einzulesende Datei, leer = abgebrochen.
Public Function StapelEinzelDatei(ByVal pfad As String) As String
    Dim c As New Collection, n As Long, offen As Long
    On Error GoTo Fehler
    pfad = PfadBereinigt(pfad)
    StapelEinzelDatei = pfad
    If ABLAGE_ENDUNGEN = "*" Then Exit Function             ' TXT2E: eigener Ablauf (Spool)
    c.Add pfad
    If StapelAnhaengenMoeglich(ART_DATEIEN, 1) Then
        StapelEinzelDatei = StapelAnhaengen(c, Nothing, "")
        Exit Function
    End If
    n = StapelAnzahl()
    If n > 0 And StapelAusAblage() And Not StapelIstEinzel() Then
        offen = StapelOffen()
        Select Case MsgBox("Eingelesen wird eine einzelne Datei:" & vbLf & "  " & DateiName(pfad) & vbLf & vbLf & _
                           "Der Stapel (Stapelfenster geschlossen) enthält noch " & n & " Rechnung(en)" & _
                           IIf(offen > 0, ", davon " & offen & " ohne E-Rechnung", ", alle erledigt") & "." & vbLf & vbLf & _
                           "Ja = Stapel schließen und nur diese Datei einlesen" & vbLf & _
                           "Nein = Datei an den Stapel anhängen" & vbLf & _
                           "Abbrechen = nichts tun", _
                           vbYesNoCancel + vbQuestion + IIf(offen > 0, vbDefaultButton2, vbDefaultButton1), TOOL_NAME)
            Case vbYes
                Protokoll "Info", "Stapel geschlossen (einzelne Datei eingelesen)."
            Case vbNo
                StapelEinzelDatei = StapelAnhaengen(c, Nothing, "")
                Exit Function
            Case Else
                StapelEinzelDatei = vbNullString
                Exit Function
        End Select
    End If
    EinzelstapelAnlegen pfad
    Exit Function
Fehler:
    Protokoll "Warnung", "Stapel für einzelne Datei nicht angelegt (" & Err.Number & ": " & Err.Description & ")."
End Function

' Stapel mit einer Zeile ohne Fenster und ohne Vorprüfung (die Datei wird gleich eingelesen)
Private Sub EinzelstapelAnlegen(ByVal pfad As String)
    Dim ws As Worksheet
    StapelLeeren
    If FensterGeladen() Then
        If frmStapel.Visible Then FensterVerbergen
    End If
    Set ws = StapelBlatt()
    If Len(CStr(ws.Cells(1, S_HERKUNFT).Value)) = 0 Then ws.Cells(1, S_HERKUNFT).Value = "Herkunft"
    ws.Range(ZELLE_SPOOL).Value = DateiName(pfad)
    ws.Range(ZELLE_ART).Value = ART_DATEIEN
    ws.Range(ZELLE_EINZEL).Value = "x"
    ws.Cells(2, S_NR).Value = 1
    ws.Cells(2, S_RENR).Value = "'" & DateiName(pfad)
    ws.Cells(2, S_TEIL).Value = pfad
    mGeschlossen = True                     ' erscheint nur über "Stapel anzeigen"
    mZeigen = False
End Sub

' Dateien unten an den Stapel hängen. Schon enthaltene werden nicht doppelt
' angehängt. Mehrere neue werden vorab geprüft; Rückgabe: erste neue Datei (bzw.
' die schon enthaltene), leer = abgebrochen.
Public Function StapelAnhaengen(ByVal dateien As Collection, ByVal herkunft As Collection, ByVal ergebnis As String, _
                                Optional ByVal art As String = "", Optional ByVal nummern As Collection = Nothing) As String
    Dim ws As Worksheet, nrNeu As New Collection, n As Long, i As Long, z As Long, p As String, ersteDoppelt As Long, doppelt As Long
    Dim neu As New Collection, herk As New Collection, schluessel As New Collection
    Set ws = StapelBlatt()
    n = StapelAnzahl()
    For i = 1 To dateien.Count
        p = PfadBereinigt(CStr(dateien(i)))
        z = ZeileVonDatei(p)
        If z > 0 Then
            doppelt = doppelt + 1
            If ersteDoppelt = 0 Then ersteDoppelt = z
        Else
            On Error Resume Next
            schluessel.Add p, LCase$(p)
            If Err.Number = 0 Then
                neu.Add p
                If herkunft Is Nothing Then herk.Add "" Else herk.Add CStr(herkunft(i))
                If nummern Is Nothing Then nrNeu.Add DateiName(p) Else nrNeu.Add CStr(nummern(i))
            End If
            Err.Clear
            On Error GoTo 0
        End If
    Next i
    If doppelt > 0 Then ergebnis = Trim$(ergebnis & " " & doppelt & " schon im Stapel.")
    If neu.Count = 0 Then
        Protokoll "Info", "Stapel: Datei schon enthalten, Zeile " & ersteDoppelt - 1 & " wird geladen."
        If ersteDoppelt > 0 Then
            If TeilSicherstellen(ersteDoppelt) Then StapelAnhaengen = TeilVonZeile(ersteDoppelt)
        End If
        Exit Function
    End If
    If Not StapelGrenzeOk(n + neu.Count, "Mit den neuen Dateien enthält der Stapel") Then Exit Function
    If Len(CStr(ws.Cells(1, S_HERKUNFT).Value)) = 0 Then ws.Cells(1, S_HERKUNFT).Value = "Herkunft"
    If Len(art) = 0 Then art = ART_DATEIEN
    For i = 1 To neu.Count
        z = n + 1 + i
        ws.Cells(z, S_NR).Value = n + i
        ws.Cells(z, S_RENR).Value = "'" & CStr(nrNeu(i))
        ws.Cells(z, S_TEIL).Value = CStr(neu(i))
        ws.Cells(z, S_HERKUNFT).Value = CStr(herk(i))
    Next i
    ws.Range(ZELLE_EINZEL).ClearContents
    ws.Range(ZELLE_ART).Value = art
    If art = ART_DATEIEN Then
        ws.Range(ZELLE_SPOOL).Value = "Abgelegte Dateien"
    ElseIf n = 0 Or Len(CStr(ws.Range(ZELLE_SPOOL).Value)) = 0 Then
        ws.Range(ZELLE_SPOOL).Value = CStr(herk(1))   ' Spool-Datei (leerer Stapel)
    End If
    ws.Range(ZELLE_ERGEBNIS).Value = ergebnis
    Protokoll "Info", "Stapel: " & neu.Count & " Rechnung(en) angehängt, jetzt " & n + neu.Count & "." & IIf(Len(ergebnis) > 0, " " & ergebnis, "")
    StapelAktualisieren
    If neu.Count > 1 Then StapelVorpruefen n + 2, n + 1 + neu.Count   ' eine einzelne wird gleich eingelesen
    mZeigen = False
    StapelAuffrischen                       ' Fenster wieder zeigen (z. B. nach Leeren ausgeblendet)
    StapelAnhaengen = TeilVonZeile(n + 2)
End Function

' Schaltfläche "Stapel leeren" (frmStapel): sind alle erledigt, ohne Rückfrage leeren;
' sonst Ja = alle entfernen, Nein = nur erledigte entfernen, Abbrechen. Das Fenster
' bleibt offen, neue Dateien werden angehängt (ab PDF2E 1.61.0 / XL2E 1.53.0 / TXT2E 1.33.0)
Public Sub StapelLeerenKnopf()
    Dim ws As Worksheet, n As Long, z As Long, offen As Long, alle As Boolean, weg As Long, filterZustand As Variant
    On Error GoTo Fehler
    n = StapelAnzahl()
    If n = 0 Then Exit Sub
    Set ws = StapelBlatt()
    For z = 2 To n + 1
        If Not Erledigt(z) Then offen = offen + 1
    Next z
    If offen = 0 Then
        alle = True
    Else
        Select Case MsgBox("Im Stapel sind noch " & offen & " von " & n & " Rechnung(en) ohne E-Rechnung." & vbLf & vbLf & _
                           "Ja = alle entfernen (leerer Stapel)" & vbLf & _
                           "Nein = nur die erledigten entfernen, die offenen bleiben" & vbLf & _
                           "Abbrechen = nichts tun", vbYesNoCancel + vbQuestion + vbDefaultButton2, TOOL_NAME)
            Case vbYes: alle = True
            Case vbNo: alle = False
            Case Else: Exit Sub
        End Select
    End If
    filterZustand = FilterAufheben(ws)      ' Delete/ClearContents wirken sonst nur auf sichtbare Zeilen (ab 1.64.7)
    mMarkiert = ""                          ' Zeilennummern ändern sich
    If alle Then
        ws.Range(ws.Cells(2, 1), ws.Cells(ws.Rows.Count, S_LETZTE)).ClearContents
        weg = n
    Else
        For z = n + 1 To 2 Step -1          ' nur Spalten A bis S_LETZTE verschieben (Zellen N1:N5 bleiben)
            If Erledigt(z) Then
                ws.Range(ws.Cells(z, 1), ws.Cells(z, S_LETZTE)).Delete xlShiftUp
                weg = weg + 1
            End If
        Next z
        For z = 2 To StapelAnzahl() + 1
            ws.Cells(z, S_NR).Value = z - 1
        Next z
    End If
    FilterWiederherstellen ws, filterZustand
    ws.Range(ZELLE_AKTUELL).ClearContents
    ws.Range(ZELLE_ERGEBNIS).ClearContents
    If StapelAusAblage() Then ws.Range(ZELLE_SPOOL).Value = "Abgelegte Dateien"
    Protokoll "Info", "Stapel geleert: " & weg & " Rechnung(en) entfernt, " & StapelAnzahl() & " bleiben."
    StapelAktualisieren
    Exit Sub
Fehler:
    Protokoll "Warnung", "Stapel leeren fehlgeschlagen (" & Err.Number & ": " & Err.Description & ")."
    MsgBox "Der Stapel konnte nicht geleert werden:" & vbLf & Err.Description, vbExclamation, TOOL_NAME
End Sub

' Zeile der Datei im Stapel (0 = nicht enthalten)
Private Function ZeileVonDatei(ByVal pfad As String) As Long
    Dim ws As Worksheet, z As Long, k As String
    Set ws = StapelBlatt()
    k = LCase$(PfadBereinigt(pfad))
    For z = 2 To StapelAnzahl() + 1
        If LCase$(CStr(ws.Cells(z, S_TEIL).Value)) = k Then ZeileVonDatei = z: Exit Function
    Next z
End Function

' Einzelstapel (eine Datei, Fenster nie geöffnet)?
Public Function StapelIstEinzel() As Boolean
    On Error Resume Next
    StapelIstEinzel = (CStr(StapelBlatt().Range(ZELLE_EINZEL).Value) = "x")
End Function

' Werte der eingelesenen Rechnung (Blatt Rechnung, Protokoll) in die Stapelzeile
Private Sub ZeileAusRechnung(ByVal z As Long)
    Dim ws As Worksheet, status As String, hinweis As String
    Set ws = StapelBlatt()
    On Error Resume Next
    ' abgelegte Dateien: bis zum Einlesen steht der Dateiname in RE-Nr; danach die Nummer,
    ' ohne Nummer (z. B. Gutschrift) bleibt die Spalte leer (ab 1.56.5 / 1.48.5 / 1.28.7)
    ws.Cells(z, S_RENR).Value = "'" & CStr(Feld("f_RechNr").Value)
    ws.Cells(z, S_KDNR).Value = "'" & CStr(Feld("f_KundenNr").Value)
    ws.Cells(z, S_NAME).Value = CStr(Feld("f_KName").Value)
    ws.Cells(z, S_BETRAG).Value = Zahlbetrag()
    status = CStr(Feld("f_Status").Value)
    On Error GoTo 0
    If InStr(1, status, "Fehler", vbTextCompare) > 0 Then
        ws.Cells(z, S_PRUEF).Value = PRUEF_FEHLER
        hinweis = ErsteMeldung("Fehler")
    ElseIf InStr(1, status, "keine E-Rechnung", vbTextCompare) > 0 Then
        ws.Cells(z, S_PRUEF).Value = PRUEF_KEINE
        hinweis = status
    ElseIf InStr(1, status, "Warnung", vbTextCompare) > 0 Then
        ws.Cells(z, S_PRUEF).Value = PRUEF_WARNUNG
        hinweis = ErsteMeldung("Warnung")
    ElseIf Len(status) > 0 Then
        ws.Cells(z, S_PRUEF).Value = PRUEF_OK
    End If
    ws.Cells(z, S_HINWEIS).Value = hinweis
End Sub

' Erste Meldung einer Art im Blatt Protokoll (für die Spalte Hinweis)
Private Function ErsteMeldung(ByVal art As String) As String
    Dim ws As Worksheet, z As Long, n As Long
    Set ws = ThisWorkbook.Worksheets(BLATT_PROTOKOLL)
    For z = 2 To LetzteZeile(ws, 1)
        If CStr(ws.Cells(z, 2).Value) = art Then
            n = n + 1
            If n = 1 Then ErsteMeldung = CStr(ws.Cells(z, 3).Value)
        End If
    Next z
    If n > 1 Then ErsteMeldung = ErsteMeldung & " (+" & n - 1 & " weitere)"
End Function

'------------------------------------------------------------------------------
' Aufrufe aus dem Ablauf (ProduktAufruf in modEinlesen, modZugferd, modMail)
'------------------------------------------------------------------------------

' Nach dem Einlesen einer Rechnung (nicht im Selbsttest/in der Vorprüfung)
Public Sub StapelEingelesen()
    Dim z As Long
    On Error Resume Next
    z = AktuelleZeile()
    If z = 0 Then mZeigen = False: Exit Sub
    ZeileAusRechnung z
    StapelBlatt().Range(ZELLE_AKTUELL).Value = StapelBlatt().Cells(z, S_RENR).Value
    If mZeigen Then
        mZeigen = False
        mGeschlossen = False
        StapelAnzeigen
    Else
        StapelAktualisieren
    End If
End Sub

' Nach "Prüfen" (Schaltfläche im Blatt Rechnung oder im Stapelfenster)
Public Sub StapelGeprueft()
    Dim z As Long
    On Error Resume Next
    z = AktuelleZeile()
    If z = 0 Then Exit Sub
    ZeileAusRechnung z
    StapelAktualisieren
End Sub

' Nach "E-Rechnung erzeugen"
Public Sub StapelErzeugt()
    Dim z As Long
    On Error Resume Next
    z = AktuelleZeile()
    If z = 0 Then Exit Sub
    StapelBlatt().Cells(z, S_ERECH).Value = Format$(Now, "dd.mm. hh:nn")
    StapelBlatt().Cells(z, S_ZURUECK).Value = ""
    StapelAktualisieren
End Sub

' Nach "E-Mail erstellen" (Outlook-Entwurf)
Public Sub StapelMail()
    Dim z As Long
    On Error Resume Next
    z = AktuelleZeile()
    If z = 0 Then Exit Sub
    StapelBlatt().Cells(z, S_MAIL).Value = Format$(Now, "dd.mm. hh:nn")
    StapelAktualisieren
End Sub

'------------------------------------------------------------------------------
' Schaltflächen im Stapelfenster
'------------------------------------------------------------------------------

' Nächste offene Rechnung laden. Hält an, wenn die aktuelle noch keine E-Rechnung hat.
Public Sub StapelNaechste()
    Dim z As Long, ws As Worksheet, ziel As Long, frage As String
    If StapelAnzahl() = 0 Then Exit Sub
    Set ws = StapelBlatt()
    z = AktuelleZeile()
    If z > 0 Then
        If Not Erledigt(z) And ws.Cells(z, S_ZURUECK).Value <> "x" Then
            If ws.Cells(z, S_PRUEF).Value = PRUEF_FEHLER Then
                frage = "Rechnung " & ws.Cells(z, S_RENR).Value & " hat Fehler und noch keine E-Rechnung." & vbLf & vbLf & _
                        "Zurückstellen und mit der nächsten weitermachen?"
            Else
                frage = "Für Rechnung " & ws.Cells(z, S_RENR).Value & " ist noch keine E-Rechnung erzeugt." & vbLf & vbLf & _
                        "Zurückstellen und mit der nächsten weitermachen?"
            End If
            If MsgBox(frage, vbYesNo + vbQuestion + vbDefaultButton2, TOOL_NAME) <> vbYes Then Exit Sub
            ws.Cells(z, S_ZURUECK).Value = "x"
        End If
    End If
    ziel = NaechsteOffene(z)
    If ziel = 0 Then
        StapelAktualisieren
        If StapelOffen() = 0 Then
            MsgBox "Alle Rechnungen des Stapels sind erledigt.", vbInformation, TOOL_NAME
        Else
            MsgBox "Keine weitere offene Rechnung. Zurückgestellt: " & StapelOffen() & "." & vbLf & _
                   "Zum Bearbeiten in der Liste anklicken.", vbInformation, TOOL_NAME
        End If
        Exit Sub
    End If
    ZeileLaden ziel
End Sub

' Klick in der Liste (frmStapel/clsStapelListe): Rechnung nach dem Ereignis laden.
' Direkt im Ereignis würde das Einlesen nicht sauber laufen, daher OnTime.
Public Sub StapelKlick(ByVal z As Long)
    If StapelPruefungLaeuft() Then Exit Sub  ' während der Stapelprüfung keine Klicks (ab 1.64.16)
    If z < 2 Or z > StapelAnzahl() + 1 Then Exit Sub
    ' Auch ein Klick auf die geladene Rechnung wird ausgewertet: er kann eine
    ' Mehrfachauswahl beenden (StapelKlickAusfuehren lädt sie nicht erneut)
    mKlickZeile = z
    KlickPlanen
End Sub

' Doppelklick in der Liste: Teildatei im Editor zeigen (geladen wird schon beim Klick)
Public Sub StapelDoppelklick(ByVal z As Long)
    If StapelPruefungLaeuft() Then Exit Sub  ' während der Stapelprüfung keine Klicks (ab 1.64.16)
    If Not mDoppelGemeldet Then
        mDoppelGemeldet = True
        Protokoll "Info", "Stapelfenster: Doppelklick empfangen (Zeile " & z & ")."
    End If
    If z = 0 Then Exit Sub
    mAnzeigeZeile = z
    KlickPlanen
End Sub

' Klick auf eine Spaltenüberschrift (clsStapelListe, spalte 0-basiert): nach dem
' Ereignis sortieren (OnTime wie beim Klick in die Liste)
Public Sub StapelSpalteKlick(ByVal spalte As Long)
    If StapelPruefungLaeuft() Then Exit Sub  ' während der Stapelprüfung keine Klicks (ab 1.64.16)
    If spalte < 0 Or spalte > 8 Then Exit Sub
    mSortKlick = spalte + 1
    KlickPlanen
End Sub

' Liste nach Spalte sortieren; dieselbe Spalte noch einmal = Richtung umdrehen
Public Sub StapelSortieren(ByVal spalte As Long)
    If spalte < 0 Or spalte > 8 Then Exit Sub
    If spalte = mSortSpalte Then
        mSortAb = Not mSortAb
    Else
        mSortSpalte = spalte
        mSortAb = False
    End If
    On Error Resume Next
    If FensterGeladen() Then
        frmStapel.ListeFuellen
        frmStapel.FokusAufKnopf
    End If
End Sub

' Aktuelle Sortierung für die Spaltenüberschriften im Fenster
Public Function StapelSortierung(ByRef absteigend As Boolean) As Long
    StapelSortierung = mSortSpalte
    absteigend = mSortAb
End Function

' Schaltfläche im Stapelfenster gedrückt: einen noch nicht ausgeführten Klick in der
' Liste verwerfen. Er kann nur vom Aktivieren des Fensters stammen (Windows markiert
' dabei die erste Zeile), ein echter Klick ist zu diesem Zeitpunkt schon geladen.
' True = verworfen (ab PDF2E 1.58.1 / XL2E 1.50.1 / TXT2E 1.30.1)
Public Function StapelKlickVerwerfen() As Boolean
    If mKlickZeile = 0 Then Exit Function
    Protokoll "Info", "Stapelfenster: Auswahl von Zeile " & (mKlickZeile - 1) & " beim Aktivieren des Fensters verworfen."
    mKlickZeile = 0
    StapelKlickVerwerfen = True
End Function

Private Sub KlickPlanen()
    Application.OnTime Now, "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!StapelKlickAusfuehren"
End Sub

' Nach Klick bzw. Doppelklick (per OnTime): erst laden, dann ggf. Datei zeigen
Public Sub StapelKlickAusfuehren()
    Dim laden As Long, zeigen As Long, sortieren As Long
    On Error GoTo Fehler                    ' per OnTime: sonst VBA-Debugger (ab 1.61.6)
    laden = mKlickZeile: mKlickZeile = 0
    zeigen = mAnzeigeZeile: mAnzeigeZeile = 0
    sortieren = mSortKlick: mSortKlick = 0
    If sortieren > 0 Then
        ' Klick auf die Überschrift: ein gleichzeitig gemeldeter Zeilenklick kann nur vom
        ' Fokus auf der Liste stammen (Windows markiert dann Zeile 1), also nicht laden
        If laden > 0 Then Protokoll "Info", "Stapelfenster: Auswahl von Zeile " & (laden - 1) & " beim Sortieren verworfen."
        laden = 0
        StapelSortieren sortieren - 1
    End If
    ' Fokus weg von der Liste, sonst markiert Windows beim nächsten Aktivieren des
    ' Fensters die erste Zeile und lädt diese Rechnung (ab PDF2E 1.58.1 / XL2E 1.50.1 / TXT2E 1.30.1)
    ' Mehrfachauswahl (Strg/Umschalt+Klick, ab PDF2E 1.65.0 / XL2E 1.57.0 / TXT2E 1.37.0):
    ' Sind danach mehrere Zeilen markiert, wird nichts geladen, nur gemerkt. Bleibt eine
    ' markiert, wird sie geladen, wenn es die angeklickte ist (sonst hat Strg+Klick eine
    ' abgewählt); die Liste zeigt dann wieder die geladene Rechnung.
    If laden > 0 Then
        If Not KlickAuswerten(laden) Then laden = 0
    End If
    If laden > 0 Or zeigen > 0 Then
        On Error Resume Next
        If FensterGeladen() Then frmStapel.FokusAufKnopf
        On Error GoTo Fehler
    End If
    If laden > 0 Then
        On Error Resume Next
        AppActivate Application.Caption
        ThisWorkbook.Activate
        On Error GoTo Fehler
        If laden <> AktuelleZeile() Then StapelZeileLaden laden
    End If
    If zeigen > 0 Then StapelDateiAnzeigen zeigen
    Exit Sub
Fehler:
    EreignisFehler "Rechnung aus dem Stapel laden"
End Sub

' Klick in die Liste nach dem Ereignis: Markierung aus dem Fenster übernehmen. True =
' Zeile z laden; False = nicht laden (mehrere markiert, abgewählt oder schon geladen)
Private Function KlickAuswerten(ByVal z As Long) As Boolean
    Dim sel As String, n As Long, vorher As Boolean
    On Error Resume Next
    n = 1: sel = ";" & z & ";"
    If FensterGeladen() Then sel = frmStapel.MarkierteListe(n)
    On Error GoTo 0
    If n >= 2 Then
        mMarkiert = sel
        ' Nur die Knöpfe ("Prüfen (n)" usw.), die Liste nicht neu aufbauen: sonst verlöre
        ' die ListView den Ausgangspunkt für den nächsten Umschalt+Klick
        On Error Resume Next
        frmStapel.AuswahlGeaendert
        Exit Function
    End If
    vorher = (Len(mMarkiert) > 0)
    mMarkiert = ""
    If n = 1 And sel = ";" & z & ";" And z <> AktuelleZeile() Then
        KlickAuswerten = True
    ElseIf vorher Or n <> 1 Or sel <> ";" & AktuelleZeile() & ";" Then
        StapelAktualisieren                 ' Markierung wieder auf der geladenen Rechnung
    End If
End Function

' Markierung beim Druck auf eine Schaltfläche aus dem Fenster übernehmen (auch per
' Tastatur markiert): sel = ";2;5;", n = Anzahl. Ab 2 gelten Prüfen/Erzeugen für diese.
Public Sub StapelMarkierungSetzen(ByVal sel As String, ByVal n As Long)
    If n >= 2 Then mMarkiert = sel Else mMarkiert = ""
End Sub

' Anzahl markierter Zeilen (0 = keine Mehrfachauswahl, dann nie 1)
Public Function StapelMarkiertAnzahl() As Long
    Dim t() As String, i As Long
    If Len(mMarkiert) = 0 Then Exit Function
    t = Split(mMarkiert, ";")
    For i = 0 To UBound(t)
        If Val(t(i)) >= 2 And Val(t(i)) <= StapelAnzahl() + 1 Then StapelMarkiertAnzahl = StapelMarkiertAnzahl + 1
    Next i
    If StapelMarkiertAnzahl < 2 Then StapelMarkiertAnzahl = 0
End Function

' Ist Zeile z (Blatt Stapel) markiert? Nur bei Mehrfachauswahl
Public Function StapelIstMarkiert(ByVal z As Long) As Boolean
    If Len(mMarkiert) = 0 Then Exit Function
    StapelIstMarkiert = InStr(mMarkiert, ";" & z & ";") > 0
End Function

' Markierte Zeilen in der angezeigten Reihenfolge
Private Function MarkierteZeilen() As Collection
    Dim c As New Collection, r As Variant, i As Long
    Set MarkierteZeilen = c
    If StapelMarkiertAnzahl() = 0 Then Exit Function
    r = StapelReihenfolge()
    For i = 0 To UBound(r)
        If StapelIstMarkiert(CLng(r(i))) Then c.Add CLng(r(i))
    Next i
End Function

'------------------------------------------------------------------------------
' Mehrere markierte Rechnungen prüfen bzw. als E-Rechnung erzeugen (Schaltflächen
' "Prüfen" und "E-Rechnung erzeugen" im Stapelfenster bei Mehrfachauswahl, ab
' PDF2E 1.65.0 / XL2E 1.57.0 / TXT2E 1.37.0)
'------------------------------------------------------------------------------

Public Sub StapelMarkiertePruefen()
    If Not AktionBeginnen("Markierte prüfen") Then Exit Sub
    On Error GoTo Fehler
    MarkiertePruefenAblauf
    ExcelZuruecksetzen
    AktionBeenden
    Exit Sub
Fehler:
    AktionFehler "Markierte prüfen"
End Sub

Private Sub MarkiertePruefenAblauf()
    Dim zeilen As Collection, z0 As Long, i As Long, z As Long, ws As Worksheet
    Dim nOk As Long, nWarn As Long, nFehler As Long, nKeine As Long, text As String
    Set zeilen = MarkierteZeilen()
    If zeilen.Count = 0 Then Exit Sub
    Set ws = StapelBlatt()
    z0 = AktuelleZeile()
    mLaufText = zeilen.Count & " markierte Rechnungen werden geprüft. Das Fenster lässt sich schon verschieben."
    ZeilenPruefen zeilen
    WiederLaden IIf(z0 > 0, z0, zeilen(zeilen.Count))
    For i = 1 To zeilen.Count
        z = zeilen(i)
        Select Case CStr(ws.Cells(z, S_PRUEF).Value)
            Case PRUEF_OK: nOk = nOk + 1
            Case PRUEF_WARNUNG: nWarn = nWarn + 1
            Case PRUEF_FEHLER: nFehler = nFehler + 1
            Case PRUEF_KEINE: nKeine = nKeine + 1
        End Select
    Next i
    StapelAktualisieren
    text = zeilen.Count & " markierte Rechnungen geprüft:" & vbLf & vbLf & _
           "OK: " & nOk & vbLf & "Warnung (orange): " & nWarn & vbLf & "Fehler (rot): " & nFehler & _
           IIf(nKeine > 0, vbLf & "Keine E-Rechnung nötig: " & nKeine, "") & vbLf & vbLf & _
           "Die Markierung bleibt, 'E-Rechnung erzeugen' gilt jetzt für diese Rechnungen."
    Protokoll "Info", Replace(Replace(text, vbLf & vbLf, " "), vbLf, ", ")
    MsgBox text, IIf(nFehler > 0, vbExclamation, vbInformation), TOOL_NAME
End Sub

' Rechnung der Zeile z wieder ins Blatt Rechnung (nach einem Lauf über mehrere)
Private Sub WiederLaden(ByVal z As Long)
    If z < 2 Or z > StapelAnzahl() + 1 Then Exit Sub
    If Not DateiVorhanden(TeilVonZeile(z)) Then Exit Sub
    RechnungEinlesenPfad TeilVonZeile(z), True
    ZeileAusRechnung z
    StapelBlatt().Range(ZELLE_AKTUELL).Value = StapelBlatt().Cells(z, S_RENR).Value
    ThisWorkbook.Worksheets(BLATT_RECHNUNG).Activate
End Sub

Public Sub StapelMarkierteErzeugen()
    If Not AktionBeginnen("E-Rechnungen erzeugen") Then Exit Sub
    On Error GoTo Fehler
    MarkierteErzeugenAblauf
    ExcelZuruecksetzen
    AktionBeenden
    Exit Sub
Fehler:
    On Error Resume Next
    PruefungSperren False
    On Error GoTo 0
    AktionFehler "E-Rechnungen erzeugen"
End Sub

Private Sub MarkierteErzeugenAblauf()
    Dim ws As Worksheet, zeilen As Collection, kand As New Collection, z As Long, i As Long, z0 As Long
    Dim erzeugt As New Collection, ueber As New Collection, fehl As New Collection
    Dim nWarn As Long, mitWarnung As Boolean, frage As String, antwort As VbMsgBoxResult
    Dim pr As String, grund As String, art As Long, nr As String, nUeberVorab As Long
    Dim erneut As New Collection, erneutText As New Collection, ersetzen As Boolean, nMail As Long, nFremd As Long
    Dim fremd As Boolean, t As String, alle As New Collection, v As Variant

    Set zeilen = MarkierteZeilen()
    If zeilen.Count = 0 Then Exit Sub
    Set ws = StapelBlatt()

    ' Vorab nach dem letzten Prüfergebnis sortieren: was sicher nicht geht, gleich weglassen
    For i = 1 To zeilen.Count
        z = zeilen(i)
        nr = ZeilenName(z)
        pr = CStr(ws.Cells(z, S_PRUEF).Value)
        If pr = PRUEF_KEINE Then
            ueber.Add nr & ": keine E-Rechnung nötig"
        ElseIf Len(CStr(ws.Cells(z, S_ERECH).Value)) > 0 Then
            ' schon erzeugt: Rückfrage, ob erneut erzeugen (Frank 30.12.2026, ab PDF2E 1.65.3 /
            ' XL2E 1.57.2 / TXT2E 1.37.3), Hinweis auf E-Mail und anderen Platz
            erneut.Add z
            fremd = False
            If Len(VerarbeitungInfo(CStr(ws.Cells(z, S_RENR).Value), fremd)) = 0 Then fremd = False
            t = nr & ": erzeugt " & CStr(ws.Cells(z, S_ERECH).Value)
            If Len(CStr(ws.Cells(z, S_MAIL).Value)) > 0 Then t = t & ", E-Mail erstellt " & CStr(ws.Cells(z, S_MAIL).Value): nMail = nMail + 1
            If fremd Then t = t & ", an einem anderen Platz": nFremd = nFremd + 1
            erneutText.Add t
        ElseIf CStr(ws.Cells(z, S_ZURUECK).Value) = "x" Then
            ueber.Add nr & ": zurückgestellt"
        ElseIf pr = PRUEF_FEHLER Then
            ueber.Add nr & ": Prüfung meldet Fehler"
        Else
            kand.Add z
            If pr = PRUEF_WARNUNG Then nWarn = nWarn + 1
        End If
    Next i
    If erneut.Count > 0 Then
        frage = IIf(erneut.Count = 1, "1 der markierten Rechnungen hat", erneut.Count & " der markierten Rechnungen haben") & _
                " schon eine E-Rechnung:" & vbLf & vbLf & ListeText(erneutText, 10)
        If nMail > 0 Then frage = frage & vbLf & "Achtung: Für " & IIf(nMail = 1, "eine davon", nMail & " davon") & _
                " wurde schon eine E-Mail erstellt. Die neue E-Rechnung wird nicht automatisch verschickt."
        If nFremd > 0 Then frage = frage & vbLf & IIf(nFremd = 1, "Eine davon wurde", nFremd & " davon wurden") & _
                " an einem anderen Platz erzeugt."
        frage = frage & vbLf & vbLf & "Jede Rechnung wird neu eingelesen. Was im Blatt 'Rechnung' nur von Hand geändert wurde, geht dabei verloren." & _
                vbLf & vbLf & "Ja = erneut erzeugen, die vorhandene Datei wird ersetzt" & _
                IIf(kand.Count > 0, " (dazu die " & kand.Count & " anderen)", "") & vbLf & _
                IIf(kand.Count > 0, "Nein = nur die " & kand.Count & " anderen erzeugen", "Nein = nichts erzeugen") & vbLf & _
                "Abbrechen = nichts erzeugen"
        antwort = MsgBox(frage, vbYesNoCancel + vbQuestion + vbDefaultButton2, TOOL_NAME)
        If antwort = vbCancel Then Exit Sub
        If antwort = vbNo And kand.Count = 0 Then Exit Sub
        If antwort = vbYes Then
            ersetzen = True
            ' in der angezeigten Reihenfolge zusammenführen
            For Each v In zeilen
                If ZeileEnthalten(kand, CLng(v)) Or ZeileEnthalten(erneut, CLng(v)) Then alle.Add CLng(v)
                If ZeileEnthalten(erneut, CLng(v)) Then
                    If CStr(ws.Cells(CLng(v), S_PRUEF).Value) = PRUEF_WARNUNG Then nWarn = nWarn + 1
                End If
            Next v
            Set kand = alle
        Else
            For i = 1 To erneutText.Count
                ueber.Add Replace(CStr(erneutText(i)), ": erzeugt ", ": E-Rechnung schon erzeugt ", , 1)
            Next i
        End If
    End If
    nUeberVorab = ueber.Count
    If kand.Count = 0 Then
        MsgBox "Für keine der " & zeilen.Count & " markierten Rechnungen kann eine E-Rechnung erzeugt werden:" & vbLf & vbLf & _
               ListeText(ueber, 15), vbInformation, TOOL_NAME
        Exit Sub
    End If

    ' Eine Rückfrage vorab (Frank 30.12.2026: bei Warnungen nachfragen statt still auslassen)
    frage = IIf(kand.Count = 1, "1 Rechnung wird", kand.Count & " Rechnungen werden") & _
            " neu eingelesen, geprüft und als E-Rechnung erzeugt, ohne Meldung je Rechnung. Am Ende kommt eine Übersicht." & _
            IIf(nUeberVorab > 0, vbLf & vbLf & nUeberVorab & " weitere markierte werden übersprungen " & _
                "(schon erzeugt, Fehler, zurückgestellt oder keine E-Rechnung nötig).", "") & vbLf & vbLf & _
            "Wichtig: Was im Blatt 'Rechnung' von Hand geändert und nicht in den Stammdaten eingetragen wurde, " & _
            "geht beim neuen Einlesen verloren. Solche Rechnungen bitte einzeln erzeugen."
    If nWarn > 0 Then
        frage = frage & vbLf & vbLf & IIf(nWarn = 1, "1 davon hat", nWarn & " davon haben") & " eine Warnung (orange)." & vbLf & vbLf & _
                "Ja = alle " & kand.Count & " erzeugen, auch mit Warnung" & vbLf & _
                "Nein = nur die " & kand.Count - nWarn & " ohne Warnung erzeugen" & vbLf & _
                "Abbrechen = nichts erzeugen"
        antwort = MsgBox(frage, vbYesNoCancel + vbQuestion + vbDefaultButton2, TOOL_NAME)
        If antwort = vbCancel Then Exit Sub
        mitWarnung = (antwort = vbYes)
        If Not mitWarnung And kand.Count = nWarn Then
            MsgBox "Alle in Frage kommenden Rechnungen haben eine Warnung. Es wurde nichts erzeugt.", vbInformation, TOOL_NAME
            Exit Sub
        End If
    ElseIf erneut.Count = 0 Then        ' bei schon erzeugten war die Rückfrage oben die Bestätigung
        If MsgBox(frage & vbLf & vbLf & "Fortfahren?", vbOKCancel + vbQuestion, TOOL_NAME) <> vbOK Then Exit Sub
    End If
    ' Ausgabeordner einmal vorab (Meldung und ggf. Anlegen wie beim Einzelnen)
    If Not OrdnerBereit(PfadEinstellung("Ausgabeordner"), "Ausgabeordner") Then Exit Sub

    z0 = AktuelleZeile()
    Protokoll "Info", "E-Rechnungen für " & kand.Count & " markierte Rechnungen" & IIf(mitWarnung, " (auch mit Warnung)", "") & " gestartet."
    DatenHinweiseSammeln
    mLaufText = "E-Rechnungen werden erzeugt ..."
    PruefungSperren True
    For i = 1 To kand.Count
        z = kand(i)
        mLaufText = "E-Rechnung " & i & " von " & kand.Count & " wird erzeugt. Das Fenster lässt sich schon verschieben."
        Application.StatusBar = TOOL_NAME & ": " & mLaufText
        AktionAuffrischen
        ListeAktualisieren
        KurzFreigeben
        nr = ZeilenName(z)
        If Not TeilSicherstellen(z) Then
            fehl.Add nr & ": Datei nicht gefunden"
            GoTo naechste
        End If
        On Error Resume Next
        RechnungEinlesenPfad TeilVonZeile(z), True
        If Err.Number <> 0 Then
            grund = Replace(Err.Description, vbLf, " ")
            Err.Clear
            On Error GoTo 0
            ws.Cells(z, S_PRUEF).Value = PRUEF_FEHLER
            ws.Cells(z, S_HINWEIS).Value = "Einlesen fehlgeschlagen: " & grund
            fehl.Add nr & ": Einlesen fehlgeschlagen: " & grund
            GoTo naechste
        End If
        On Error GoTo 0
        ZeileAusRechnung z
        nr = ZeilenName(z)
        pr = CStr(ws.Cells(z, S_PRUEF).Value)
        If pr = PRUEF_FEHLER Then
            ueber.Add nr & ": Prüfung meldet Fehler (" & CStr(ws.Cells(z, S_HINWEIS).Value) & ")"
        ElseIf pr = PRUEF_KEINE Then
            ueber.Add nr & ": keine E-Rechnung nötig"
        ElseIf pr = PRUEF_WARNUNG And Not mitWarnung Then
            ueber.Add nr & ": Warnung (" & CStr(ws.Cells(z, S_HINWEIS).Value) & ")"
        Else
            grund = ""
            art = ZugferdErzeugenSerie(grund, ersetzen)   ' ersetzen: vorhandene Datei ohne Nachfrage ersetzen
            Select Case art
                Case SERIE_ERZEUGT
                    erzeugt.Add nr & IIf(Len(grund) > 0, " (" & grund & ")", "")
                Case SERIE_FEHLGESCHLAGEN
                    fehl.Add nr & ": " & grund
                    ws.Cells(z, S_HINWEIS).Value = "Erzeugen fehlgeschlagen: " & Replace(grund, vbLf, " ")
                Case Else
                    ueber.Add nr & ": " & grund
            End Select
        End If
naechste:
        ListeAktualisieren
        KurzFreigeben
    Next i
    PruefungSperren False
    Application.StatusBar = False
    mMarkiert = ""                          ' erledigt: wieder die geladene Rechnung markieren
    WiederLaden IIf(z0 > 0, z0, CLng(kand(kand.Count)))
    StapelAktualisieren

    ' Übersicht: ins Protokoll (nach dem Wiederladen, das das Protokoll neu beginnt) und als Meldung
    Protokoll "Info", "E-Rechnungen für markierte Rechnungen: " & erzeugt.Count & " erzeugt, " & ueber.Count & " übersprungen, " & fehl.Count & " fehlgeschlagen."
    For i = 1 To erzeugt.Count
        Protokoll "Info", "Erzeugt: " & erzeugt(i)
    Next i
    For i = 1 To ueber.Count
        Protokoll "Info", "Übersprungen: " & ueber(i)
    Next i
    For i = 1 To fehl.Count
        Protokoll "Fehler", "Fehlgeschlagen: " & fehl(i)
    Next i
    DatenHinweiseZeigen
    frage = "E-Rechnungen für " & zeilen.Count & " markierte Rechnungen:" & vbLf & vbLf & _
            "Erzeugt: " & erzeugt.Count & vbLf & ListeText(erzeugt, 10)
    If ueber.Count > 0 Then frage = frage & vbLf & "Übersprungen: " & ueber.Count & vbLf & ListeText(ueber, 10)
    If fehl.Count > 0 Then frage = frage & vbLf & "Fehlgeschlagen: " & fehl.Count & vbLf & ListeText(fehl, 10)
    frage = frage & vbLf & "Die vollständige Liste steht im Blatt 'Protokoll'."
    MsgBox frage, IIf(fehl.Count > 0, vbExclamation, vbInformation), TOOL_NAME
End Sub

' Steht Zeile z in der Sammlung?
Private Function ZeileEnthalten(ByVal c As Collection, ByVal z As Long) As Boolean
    Dim v As Variant
    For Each v In c
        If CLng(v) = z Then ZeileEnthalten = True: Exit Function
    Next v
End Function

' Rechnungsnummer der Zeile für Meldungen (ohne Nummer: Dateiname bzw. Nr im Stapel)
Private Function ZeilenName(ByVal z As Long) As String
    ZeilenName = Trim$(CStr(StapelBlatt().Cells(z, S_RENR).Value))
    If Len(ZeilenName) = 0 Then ZeilenName = "Zeile " & StapelBlatt().Cells(z, S_NR).Value
    If Len(ZeilenName) > 40 Then ZeilenName = Left$(ZeilenName, 37) & "..."
End Function

' Einträge als Zeilen für eine Meldung, höchstens max (Rest: "... und n weitere"),
' jede Zeile gekürzt, damit die Meldung auf den Bildschirm passt
Private Function ListeText(ByVal c As Collection, ByVal max As Long) As String
    Dim i As Long, s As String
    For i = 1 To c.Count
        If i > max Then
            ListeText = ListeText & "  ... und " & c.Count - max & " weitere" & vbLf
            Exit For
        End If
        s = Replace(CStr(c(i)), vbLf, " ")
        If Len(s) > 110 Then s = Left$(s, 107) & "..."
        ListeText = ListeText & "  " & s & vbLf
    Next i
End Function

' Teildatei (TEMP) der Rechnung im Editor öffnen, abgelegte PDF-/Excel-Datei mit
' dem zugehörigen Programm. Ohne Auswahl: die geladene Rechnung.
Public Sub StapelDateiAnzeigen(ByVal z As Long)
    Dim pfad As String
    If z < 2 Then z = AktuelleZeile()
    If z < 2 Or z > StapelAnzahl() + 1 Then
        MsgBox "Bitte zuerst eine Rechnung in der Liste auswählen.", vbInformation, TOOL_NAME
        Exit Sub
    End If
    If Not TeilSicherstellen(z) Then Exit Sub
    pfad = TeilVonZeile(z)
    On Error GoTo Fehler
    If StapelAusAblage() Then
        CreateObject("Shell.Application").ShellExecute pfad, "", "", "open", 1
    Else
        Shell "notepad.exe " & Chr$(34) & pfad & Chr$(34), vbNormalFocus
    End If
    Exit Sub
Fehler:
    MsgBox "Die Datei konnte nicht geöffnet werden:" & vbLf & pfad & vbLf & vbLf & _
           FehlerMitHinweis(Err.Number, Err.Description), vbExclamation, TOOL_NAME
End Sub

' Schaltfläche "E-Rechnung anzeigen" (ab PDF2E 1.45.0 / XL2E 1.36.0 / TXT2E 1.18.0):
' erzeugte E-Rechnung der gewählten Zeile mit dem PDF-Programm öffnen. Pfad aus
' dem Verarbeitungsprotokoll (auch "früher" erzeugte), sonst aus dem Blatt Rechnung.
Public Sub StapelERechnungAnzeigen(ByVal z As Long)
    If z < 2 Then z = AktuelleZeile()
    If z < 2 Or z > StapelAnzahl() + 1 Then
        MsgBox "Bitte zuerst eine Rechnung in der Liste auswählen.", vbInformation, TOOL_NAME
        Exit Sub
    End If
    ERechnungOeffnen CStr(StapelBlatt().Cells(z, S_RENR).Value)   ' modAnwendung
End Sub

' Zustand der Schaltflächen im Stapelfenster (ab PDF2E 1.54.0 / XL2E 1.46.0 /
' TXT2E 1.26.0, Regeln in modAnwendung.SchaltZustand). Prüfen, Erzeugen und
' E-Mail wirken auf die geladene Rechnung, "E-Rechnung anzeigen" auf die in der
' Liste gewählte Zeile (zAuswahl). grund: Text unter der Liste.
Public Sub StapelKnoepfe(ByVal zAuswahl As Long, ByRef pruefen As Boolean, ByRef erzeugen As Boolean, _
                         ByRef anzeigen As Boolean, ByRef mail As Boolean, ByRef grund As String)
    Dim ws As Worksheet, z As Long, eDa As Boolean
    pruefen = False: erzeugen = False: anzeigen = False: mail = False: grund = ""
    On Error GoTo Ende
    If StapelAnzahl() = 0 Then Exit Sub
    Set ws = StapelBlatt()
    If zAuswahl < 2 Or zAuswahl > StapelAnzahl() + 1 Then zAuswahl = AktuelleZeile()
    ' Nur aktiv, wenn die Datei der E-Rechnung vorhanden ist (ab PDF2E 1.61.3 / XL2E 1.53.3 / TXT2E 1.33.3)
    If zAuswahl >= 2 Then anzeigen = Len(ERechnungPfad(CStr(ws.Cells(zAuswahl, S_RENR).Value))) > 0
    z = AktuelleZeile()
    If z = 0 Then
        grund = "Keine Rechnung geladen: in der Liste anklicken oder 'Nächste Rechnung'."
        Exit Sub
    End If
    eDa = Len(ERechnungPfad(CStr(ws.Cells(z, S_RENR).Value))) > 0
    SchaltZustand eDa, pruefen, erzeugen, mail, grund
    If Len(grund) > 0 Then
        If Len(CStr(ws.Cells(z, S_RENR).Value)) > 0 Then grund = "Rechnung " & CStr(ws.Cells(z, S_RENR).Value) & ": " & grund
    End If
Ende:
End Sub

' Ergebnis der Verbindung aus frmStapel ins Protokoll (nur bei Fehlschlag)
Public Sub StapelDoppelklickVerbunden(ByVal grund As String)
    If Len(grund) > 0 Then
        Protokoll "Warnung", "Stapelfenster: Klick und Doppelklick nicht verfügbar, bitte die Schaltflächen 'Ausgewählte laden' und 'Datei anzeigen' nutzen. " & grund
    Else
        Protokoll "Info", "Stapelfenster: Doppelklick verbunden."
    End If
End Sub

' Zeile (Blattzeile) aus dem Fenster laden
Public Sub StapelZeileLaden(ByVal z As Long)
    If z < 2 Or z > StapelAnzahl() + 1 Then
        MsgBox "Bitte zuerst eine Rechnung in der Liste auswählen.", vbInformation, TOOL_NAME
        Exit Sub
    End If
    ZeileLaden z
End Sub

' Zurückstellen bzw. Zurückstellung aufheben
Public Sub StapelZurueckstellen(ByVal z As Long)
    Dim ws As Worksheet
    If z < 2 Or z > StapelAnzahl() + 1 Then
        MsgBox "Bitte zuerst eine Rechnung in der Liste auswählen.", vbInformation, TOOL_NAME
        Exit Sub
    End If
    Set ws = StapelBlatt()
    If Erledigt(z) Then                     ' erledigte nie zurückstellen (ab 1.61.1 / 1.53.1 / 1.33.1)
        ws.Cells(z, S_ZURUECK).Value = ""
    Else
        ws.Cells(z, S_ZURUECK).Value = IIf(ws.Cells(z, S_ZURUECK).Value = "x", "", "x")
    End If
    StapelAktualisieren
End Sub

' Schaltfläche "Zurückstellen" aktiv? Nicht bei erledigten Rechnungen (E-Rechnung
' erzeugt oder nicht nötig); ohne Auswahl aktiv (Hinweis "zuerst auswählen")
Public Function StapelZurueckstellbar(ByVal z As Long) As Boolean
    On Error Resume Next
    If z < 2 Or z > StapelAnzahl() + 1 Then StapelZurueckstellbar = (StapelAnzahl() > 0): Exit Function
    StapelZurueckstellbar = Not Erledigt(z)
End Function

' Alle Rechnungen erneut prüfen (z. B. nach Änderung der Stammdaten), danach
' die aktuelle wieder ins Blatt Rechnung
Public Sub StapelNeuPruefen()
    If Not AktionBeginnen("Stapel prüfen") Then Exit Sub
    On Error GoTo Fehler
    StapelNeuPruefenAblauf
    ExcelZuruecksetzen
    AktionBeenden
    Exit Sub
Fehler:
    AktionFehler "Stapel prüfen"
End Sub

Private Sub StapelNeuPruefenAblauf()
    Dim z As Long
    If StapelAnzahl() = 0 Then Exit Sub
    z = AktuelleZeile()
    StapelVorpruefen
    If z = 0 Then z = NaechsteOffene(0)
    If z > 0 Then
        RechnungEinlesenPfad TeilVonZeile(z), True
        ZeileAusRechnung z
        StapelBlatt().Range(ZELLE_AKTUELL).Value = StapelBlatt().Cells(z, S_RENR).Value
        ThisWorkbook.Worksheets(BLATT_RECHNUNG).Activate
    End If
    StapelAktualisieren
End Sub

Private Sub ZeileLaden(ByVal z As Long)
    mMarkiert = ""                          ' eine Rechnung geladen: Mehrfachauswahl endet
    If Not TeilSicherstellen(z) Then Exit Sub
    mVorgabe = TeilVonZeile(z)
    RechnungEinlesen                        ' derselbe Ablauf wie die Schaltfläche (QuelleAuswaehlen holt mVorgabe)
    mVorgabe = vbNullString
End Sub

' Für modProdukt.QuelleAuswaehlen: Rechnung aus dem Stapelfenster (einmalig)
Public Function StapelVorgabeHolen() As String
    StapelVorgabeHolen = mVorgabe
    mVorgabe = vbNullString
End Function

'------------------------------------------------------------------------------
' Fenster
'------------------------------------------------------------------------------

' Fenster ausdrücklich zeigen (neuer Stapel, Schaltfläche "Stapel anzeigen",
' Start mit offenem Stapel). Wie das Ablagefenster erscheint es nur beim Blatt
' Rechnung; deshalb wird dieses Blatt vorher aktiviert.
Public Sub StapelAnzeigen()
    On Error GoTo Fehler
    If StapelAnzahl() = 0 And Not FensterGeladen() Then
        If ABLAGE_ENDUNGEN = "*" Then
            MsgBox "Es gibt keinen Stapel. Eine Spool-Datei mit mehreren Rechnungen über '" & QUELLE_SCHALTFLAECHE & _
                   "' einlesen.", vbInformation, TOOL_NAME
        Else
            MsgBox "Es gibt keinen Stapel. Eine oder mehrere " & ABLAGE_DATEIART & "-Dateien ins Ablagefenster ziehen " & _
                   "oder über '" & QUELLE_SCHALTFLAECHE & "' einlesen.", vbInformation, TOOL_NAME
        End If
        Exit Sub
    End If
    mGeschlossen = False
    StapelBlatt().Range(ZELLE_EINZEL).ClearContents   ' ab jetzt ein normaler Stapel (neue Dateien werden angehängt)
    If ActiveSheet.Name <> BLATT_RECHNUNG Then ThisWorkbook.Worksheets(BLATT_RECHNUNG).Activate   ' löst StapelAuffrischen aus
    FensterZeigen
    Exit Sub
Fehler:
    Protokoll "Warnung", "Stapelfenster nicht angezeigt (" & Err.Number & ": " & Err.Description & ")."
    MsgBox "Das Stapelfenster konnte nicht angezeigt werden:" & vbLf & Err.Description, vbExclamation, TOOL_NAME
End Sub

' Bei jedem Blattwechsel und beim Aktivieren der Mappe (DieseArbeitsmappe):
' Fenster zeigen, wenn das Blatt "Rechnung" dieser Mappe angezeigt wird und ein
' Stapel offen ist, sonst verbergen (wie das Ablagefenster)
Public Sub StapelAuffrischen()
    On Error Resume Next
    If AktionLaeuft() Then Exit Sub
    If StartLaeuft() Then Exit Sub          ' erst nach ProduktNachStart (modAnwendung, ab 1.64.13)         ' kein Flackern; AktionBeenden ruft erneut auf
    If ActiveWorkbook Is ThisWorkbook And ActiveSheet.Name = BLATT_RECHNUNG Then
        If Not mGeschlossen And (StapelAnzahl() > 0 Or FensterGeladen()) And Not StapelIstEinzel() Then FensterZeigen
    Else
        StapelVerbergen
    End If
End Sub

Public Sub StapelVerbergen()
    On Error Resume Next
    If AktionLaeuft() Then Exit Sub         ' Mappenwechsel während einer Aktion
    FensterVerbergen
End Sub

Private Sub FensterVerbergen()
    On Error Resume Next
    If Not FensterGeladen() Then Exit Sub
    If frmStapel.Visible Then
        mLinks = frmStapel.Left
        mOben = frmStapel.Top
        FensterMerken frmStapel, FENSTER_SCHLUESSEL   ' nur wenn verschoben/Größe geändert (Registry)
        frmStapel.Hide
    End If
End Sub

' Schließen/X im Fenster: bis "Stapel anzeigen" (oder neuer Stapel) nicht mehr zeigen
Public Sub StapelGeschlossen()
    mGeschlossen = True
    FensterVerbergen
End Sub

' Beim Schließen der Mappe
Public Sub StapelEntladen()
    FensterBeenden                          ' ab jetzt kein Anzeigen/Größe ändern mehr (modFenster)
    StapelSchliessen
    SpeicherfrageVermeiden                  ' modAnwendung; so auch ohne eigene Zeile in DieseArbeitsmappe
End Sub

Private Sub FensterZeigen()
    If FensterBeendet() Then Exit Sub       ' Mappe wird geschlossen (modFenster)
    If Not FensterGeladen() Then FensterLog "Stapelfenster: laden"   ' Spur (Speichermeldung 28.12.2026)
    frmStapel.ListeFuellen
    If frmStapel.Visible Then Exit Sub
    FensterLog "Stapelfenster: anzeigen"
    ' Vom Anwender verschoben/vergrößert (ab PDF2E 1.60.0 / XL2E 1.52.0 / TXT2E 1.32.0):
    ' gemerkte Lage aus der Registry, sonst wie bisher unter den Schaltflächen
    If Not FensterGemerktSetzen(frmStapel, FENSTER_SCHLUESSEL) Then
        If Not UnterSchaltflaechen() Then   ' sonst letzte Position
            If mLinks <> 0 Or mOben <> 0 Then
                frmStapel.Left = mLinks
                frmStapel.Top = mOben
            End If
        End If
        FensterStand frmStapel
    End If
    frmStapel.Show vbModeless
    FensterRahmen frmStapel                 ' Größe mit der Maus änderbar
    FensterLog "Stapelfenster: angezeigt"
    If Not FensterIstGemerkt(FENSTER_SCHLUESSEL) Then FensterStand frmStapel   ' Rand kann die Größe minimal ändern
    On Error Resume Next
    ' Nach dem Blattwechsel hat Excel Fenster und Bildlauf evtl. noch nicht fertig
    ' aufgebaut: Position eine Sekunde später noch einmal setzen (wie Ablagefenster)
    Application.OnTime Now + TimeSerial(0, 0, 1), "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!StapelAusrichten"
    AppActivate ActiveWindow.Caption        ' Fokus zurück an Excel (Tastatur im Blatt)
End Sub

' Fenster unter die Schaltflächen im Blatt Rechnung setzen, linksbündig mit ihnen
' (rechts daneben steht das Ablagefenster). False, wenn sie nicht sichtbar sind.
Private Function UnterSchaltflaechen() As Boolean
    Dim l As Double, o As Double, r As Double, u As Double, grund As String
    On Error GoTo Ende
    If ActiveSheet.Name <> BLATT_RECHNUNG Then Exit Function
    If Not SchaltflaechenBereich(l, o, r, u, grund) Then Exit Function
    frmStapel.StartUpPosition = 0
    frmStapel.Left = l
    frmStapel.Top = u + 12
    FensterStand frmStapel                  ' vom Programm gesetzt, nicht vom Anwender (modFenster)
    UnterSchaltflaechen = True
Ende:
End Function

Public Sub StapelAusrichten()
    On Error Resume Next
    If Not FensterGeladen() Then Exit Sub
    If FensterBeendet() Then Exit Sub
    If FensterIstGemerkt(FENSTER_SCHLUESSEL) Then Exit Sub      ' Anwender hat es selbst platziert
    If frmStapel.Visible Then UnterSchaltflaechen
End Sub

' Liste neu aufbauen, wenn das Fenster offen ist
Public Sub StapelAktualisieren()
    On Error Resume Next
    If FensterGeladen() Then frmStapel.ListeFuellen
End Sub

Public Sub StapelSchliessen()
    On Error Resume Next
    If FensterGeladen() Then
        FensterMerken frmStapel, FENSTER_SCHLUESSEL
        Unload frmStapel
    End If
End Sub

' Nach dem Start: offenen Stapel wieder anzeigen
Public Sub StapelNachStart()
    On Error Resume Next
    If StapelOffen() > 0 Then
        Protokoll "Info", "Offener Stapel aus " & DateiName(CStr(StapelBlatt().Range(ZELLE_SPOOL).Value)) & ": " & StapelOffen() & " Rechnung(en) ohne E-Rechnung."
        StapelAuffrischen                   ' erscheint beim Blatt Rechnung
    End If
End Sub

' Während der Vorprüfung: geprüfte Zeile sofort im Fenster zeigen
Private Sub ListeAktualisieren()
    On Error Resume Next
    If Not FensterGeladen() Then Exit Sub
    If Not frmStapel.Visible Then Exit Sub
    frmStapel.ListeFuellen
    frmStapel.Repaint
End Sub

Private Function FensterGeladen() As Boolean
    Dim f As Object
    For Each f In VBA.UserForms
        If f.Name = "frmStapel" Then FensterGeladen = True: Exit Function
    Next f
End Function

' Schaltfläche "Stapel anzeigen" auf Start und Rechnung unter den vorhandenen ergänzen
Public Sub StapelSchaltflaeche()
    Dim blatt As Variant, ws As Worksheet, s As Shape, shp As Shape, unten As Double, links As Double
    Dim gespeichert As Boolean, name As String
    On Error GoTo Ende
    gespeichert = ThisWorkbook.Saved
    name = TOOL_NAME & "_" & TOOL_NAME & "_Stapel"
    For Each blatt In Array("Start", BLATT_RECHNUNG)
        Set ws = ThisWorkbook.Worksheets(CStr(blatt))
        unten = 0: links = -1
        For Each s In ws.Shapes
            If s.Name = name Then GoTo naechstes
            If Left$(s.Name, Len(TOOL_NAME) + 1) = TOOL_NAME & "_" Then
                If s.Top + s.Height > unten Then unten = s.Top + s.Height
                If links < 0 Or s.Left < links Then links = s.Left
            End If
        Next s
        If links >= 0 Then
            Set shp = ws.Shapes.AddShape(5, links, unten + 6, 160, 26)
            With shp
                .Name = name
                .OnAction = TOOL_NAME & "_Stapel"
                .Placement = xlFreeFloating
                .Fill.ForeColor.RGB = RGB(122, 74, 18)
                .Line.Visible = msoFalse
                With .TextFrame2
                    .VerticalAnchor = 3
                    .TextRange.Text = "Stapel anzeigen"
                    .TextRange.ParagraphFormat.Alignment = 2
                    .TextRange.Font.Size = 10
                    .TextRange.Font.Bold = msoTrue
                    .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
                End With
            End With
        End If
naechstes:
    Next blatt
    ThisWorkbook.Saved = gespeichert
Ende:
End Sub

'------------------------------------------------------------------------------
' Daten für das Fenster (frmStapel)
'------------------------------------------------------------------------------

Public Function StapelAnzahl() As Long
    Dim ws As Worksheet
    Set ws = StapelBlatt()
    StapelAnzahl = LetzteZeile(ws, S_NR) - 1   ' Spalte Nr ist immer gefüllt (RE-Nr kann leer sein)
    If StapelAnzahl < 0 Then StapelAnzahl = 0
End Function

' Rechnungen ohne E-Rechnung (zurückgestellte zählen mit)
Public Function StapelOffen() As Long
    Dim z As Long
    If StapelIstEinzel() Then Exit Function ' Einzelstapel: keine Rückfragen, nicht von selbst zeigen
    For z = 2 To StapelAnzahl() + 1
        If Not Erledigt(z) Then StapelOffen = StapelOffen + 1
    Next z
End Function

' Text für die Kopfzeile des Fensters
Public Function StapelKopf() As String
    Dim ws As Worksheet, n As Long, e As Long, z As Long
    Set ws = StapelBlatt()
    n = StapelAnzahl()
    For z = 2 To n + 1
        If Erledigt(z) Then e = e + 1
    Next z
    StapelKopf = DateiName(CStr(ws.Range(ZELLE_SPOOL).Value)) & ":  " & n & " Rechnungen, " & e & " erledigt, " & n - e & " offen." & _
                 IIf(Len(CStr(ws.Range(ZELLE_ERGEBNIS).Value)) > 0, "  " & ws.Range(ZELLE_ERGEBNIS).Value, "")
End Function

' Werte einer Zeile für die Liste: Nr, RE-Nr, Kd-Nr, Name, Betrag, Geprüft,
' E-Rechnung, E-Mail, Hinweis; zustand: 0 offen, 1 Warnung, 2 Fehler, 3 erledigt,
' 4 zurückgestellt; aktuell = zuletzt ins Blatt Rechnung geladen
Public Function StapelZeile(ByVal z As Long, ByRef zustand As Long, ByRef aktuell As Boolean) As Variant
    Dim ws As Worksheet, w(0 To 8) As String, pr As String
    Set ws = StapelBlatt()
    pr = CStr(ws.Cells(z, S_PRUEF).Value)
    w(0) = CStr(ws.Cells(z, S_NR).Value)
    w(1) = CStr(ws.Cells(z, S_RENR).Value)
    w(2) = CStr(ws.Cells(z, S_KDNR).Value)
    w(3) = CStr(ws.Cells(z, S_NAME).Value)
    If Len(CStr(ws.Cells(z, S_BETRAG).Value)) > 0 Then w(4) = Format$(ws.Cells(z, S_BETRAG).Value, "#,##0.00")
    Select Case pr
        Case PRUEF_OK, PRUEF_KEINE: w(5) = "OK"
        Case PRUEF_WARNUNG: w(5) = "Warnung"
        Case PRUEF_FEHLER: w(5) = "Fehler"
    End Select
    If Len(CStr(ws.Cells(z, S_ERECH).Value)) > 0 Then w(6) = CStr(ws.Cells(z, S_ERECH).Value)
    If pr = PRUEF_KEINE And Len(w(6)) = 0 Then w(6) = "nicht nötig"
    If Len(CStr(ws.Cells(z, S_MAIL).Value)) > 0 Then w(7) = CStr(ws.Cells(z, S_MAIL).Value)
    w(8) = CStr(ws.Cells(z, S_HINWEIS).Value)
    If ws.Cells(z, S_ZURUECK).Value = "x" And Not Erledigt(z) Then w(8) = "zurückgestellt" & IIf(Len(w(8)) > 0, ": " & w(8), "")
    If Erledigt(z) Then
        zustand = 3
    ElseIf ws.Cells(z, S_ZURUECK).Value = "x" Then
        zustand = 4
    ElseIf pr = PRUEF_FEHLER Then
        zustand = 2
    ElseIf pr = PRUEF_WARNUNG Then
        zustand = 1
    Else
        zustand = 0
    End If
    aktuell = (CStr(ws.Cells(z, S_RENR).Value) = CStr(ws.Range(ZELLE_AKTUELL).Value)) And _
              (CStr(ws.Cells(z, S_RENR).Value) = CStr(Feld("f_RechNr").Value))
    StapelZeile = w
End Function

' Zeilen des Blatts Stapel (2 bis n+1) in der angezeigten Reihenfolge, Index 0 bis n-1.
' Leere Werte stehen in beiden Richtungen unten, bei Gleichstand gilt die Nr.
' Einfügesortierung: ein Stapel hat selten mehr als einige Dutzend Rechnungen.
Public Function StapelReihenfolge() As Variant
    Dim n As Long, i As Long, j As Long, r() As Long, k() As Variant, leer() As Boolean
    Dim zr As Long, kr As Variant, lr As Boolean
    n = StapelAnzahl()
    If n = 0 Then StapelReihenfolge = Array(): Exit Function
    ReDim r(0 To n - 1): ReDim k(0 To n - 1): ReDim leer(0 To n - 1)
    For i = 0 To n - 1
        r(i) = i + 2
        k(i) = SortSchluessel(i + 2, mSortSpalte, leer(i))
    Next i
    If mSortSpalte > 0 Or mSortAb Then
        For i = 1 To n - 1
            zr = r(i): kr = k(i): lr = leer(i)
            j = i - 1
            Do While j >= 0
                If Not KommtVor(kr, lr, zr, k(j), leer(j), r(j)) Then Exit Do
                r(j + 1) = r(j): k(j + 1) = k(j): leer(j + 1) = leer(j)
                j = j - 1
            Loop
            r(j + 1) = zr: k(j + 1) = kr: leer(j + 1) = lr
        Next i
    End If
    StapelReihenfolge = r
End Function

' Steht Zeile a (Schlüssel ka) in der Anzeige vor Zeile b?
Private Function KommtVor(ByVal ka As Variant, ByVal la As Boolean, ByVal za As Long, _
                          ByVal kb As Variant, ByVal lb As Boolean, ByVal zb As Long) As Boolean
    Dim c As Long
    If la <> lb Then KommtVor = lb: Exit Function       ' leer immer unten
    If Not la Then
        If VarType(ka) = vbString Or VarType(kb) = vbString Then
            c = StrComp(CStr(ka), CStr(kb), vbTextCompare)
        ElseIf ka < kb Then
            c = -1
        ElseIf ka > kb Then
            c = 1
        End If
        If mSortAb Then c = -c
    End If
    If c = 0 Then c = za - zb                          ' Gleichstand: Reihenfolge im Stapel
    KommtVor = (c < 0)
End Function

' Sortierschlüssel der Zeile z für eine Spalte der Liste: Zahl (Nr, Betrag, Geprüft,
' Zeitpunkte) oder Text; leer = True, wenn die Zelle nichts enthält
Private Function SortSchluessel(ByVal z As Long, ByVal spalte As Long, ByRef leer As Boolean) As Variant
    Dim ws As Worksheet, v As Variant, s As String, w As Variant, zustand As Long, aktuell As Boolean
    Set ws = StapelBlatt()
    leer = False
    Select Case spalte
        Case 0
            SortSchluessel = CDbl(z)
        Case 1, 2
            s = Trim$(CStr(ws.Cells(z, IIf(spalte = 1, S_RENR, S_KDNR)).Value))
            leer = (Len(s) = 0)
            SortSchluessel = ZahlVorn(s)
        Case 3
            s = Trim$(CStr(ws.Cells(z, S_NAME).Value))
            leer = (Len(s) = 0)
            SortSchluessel = s
        Case 4
            v = ws.Cells(z, S_BETRAG).Value
            If IsNumeric(v) And Len(CStr(v)) > 0 Then SortSchluessel = CDbl(v) Else leer = True
        Case 5
            Select Case CStr(ws.Cells(z, S_PRUEF).Value)
                Case PRUEF_OK, PRUEF_KEINE: SortSchluessel = 1#
                Case PRUEF_WARNUNG: SortSchluessel = 2#
                Case PRUEF_FEHLER: SortSchluessel = 3#
                Case Else: leer = True
            End Select
        Case 6, 7
            SortSchluessel = Zeitpunkt(ws.Cells(z, IIf(spalte = 6, S_ERECH, S_MAIL)).Value, leer)
        Case Else
            w = StapelZeile(z, zustand, aktuell)
            s = CStr(w(8))                      ' wie angezeigt, mit "zurückgestellt"
            leer = (Len(s) = 0)
            SortSchluessel = s
    End Select
End Function

' Text mit führender Zahl so, dass die Zahl numerisch sortiert ("9" vor "10",
' "16085 / FFW ..." nach "1608"); ohne führende Ziffern der Text selbst
Private Function ZahlVorn(ByVal s As String) As String
    Dim i As Long
    i = 1
    Do While i <= Len(s)
        If Not (Mid$(s, i, 1) Like "#") Then Exit Do
        i = i + 1
    Loop
    If i = 1 Or i > 19 Then ZahlVorn = s: Exit Function
    ZahlVorn = Right$(String$(18, "0") & Left$(s, i - 1), 18) & Mid$(s, i)
End Function

' Zeitpunkt aus Spalte E-Rechnung/E-Mail ("dd.mm. hh:nn", Datum oder "früher") als
' Zahl MMTThhnn; "früher" (aus dem Verarbeitungsprotokoll) vor allen Zeitpunkten
Private Function Zeitpunkt(ByVal v As Variant, ByRef leer As Boolean) As Double
    Dim s As String, t() As String, d As String, u As String
    leer = False
    If VarType(v) = vbDate Then
        Zeitpunkt = CDbl(Format$(v, "mmddhhnn"))
        Exit Function
    End If
    s = Trim$(CStr(v))
    If Len(s) = 0 Then leer = True: Exit Function
    If Not (s Like "##.##.*") Then Zeitpunkt = 0: Exit Function     ' "früher"
    t = Split(s, " ")
    d = t(0)
    If UBound(t) >= 1 Then u = Replace(t(UBound(t)), ":", "")
    If Not (u Like "####") Then u = "0000"
    Zeitpunkt = Val(Mid$(d, 4, 2)) * 1000000# + Val(Left$(d, 2)) * 10000# + Val(u)
End Function

'------------------------------------------------------------------------------
' Hilfen
'------------------------------------------------------------------------------

' Blatt "Stapel" (verborgen); fehlt es, wird es angelegt
Public Function StapelBlatt() As Worksheet
    Dim ws As Worksheet, gespeichert As Boolean, vorher As Object
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(BLATT_STAPEL)
    Set vorher = ActiveSheet
    On Error GoTo 0
    If ws Is Nothing Then
        gespeichert = ThisWorkbook.Saved
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = BLATT_STAPEL
        ws.Range("A1:L1").Value = Array("Nr", "RE-Nr", "Kd-Nr", "Name", "Betrag", "Prüfung", "Hinweis", _
                                        "E-Rechnung", "E-Mail", "Teildatei", "Zurückgestellt", "Herkunft")
        ws.Range("M1:M4").Value = Application.WorksheetFunction.Transpose(Array("Spool-Datei", "Aktuell", "Ergebnis", "Art"))
        ws.Visible = xlSheetHidden
        On Error Resume Next
        If Not vorher Is Nothing Then vorher.Activate
        On Error GoTo 0
        ThisWorkbook.Saved = gespeichert
    End If
    Set StapelBlatt = ws
End Function

Private Sub StapelLeeren()
    Dim ws As Worksheet, filterZustand As Variant
    Set ws = StapelBlatt()
    filterZustand = FilterAufheben(ws)      ' ab 1.64.7, siehe StapelLeerenKnopf
    mMarkiert = ""
    ws.Range(ws.Cells(2, 1), ws.Cells(ws.Rows.Count, S_LETZTE)).ClearContents
    ws.Range("N1:N5").ClearContents
    FilterWiederherstellen ws, filterZustand
End Sub

' E-Rechnung erzeugt (auch früher/anderer Platz) oder keine nötig
Private Function Erledigt(ByVal z As Long) As Boolean
    Dim ws As Worksheet
    Set ws = StapelBlatt()
    Erledigt = Len(CStr(ws.Cells(z, S_ERECH).Value)) > 0 Or ws.Cells(z, S_PRUEF).Value = PRUEF_KEINE
End Function

' Nächste Zeile nach Zeile "nach" in der angezeigten Reihenfolge (Sortierung im
' Fenster), die nicht erledigt und nicht zurückgestellt ist; danach von oben.
' nach = 0: ab der obersten. 0 = keine.
Private Function NaechsteOffene(ByVal nach As Long) As Long
    Dim n As Long, i As Long, z As Long, r As Variant, pos As Long
    n = StapelAnzahl()
    If n = 0 Then Exit Function
    r = StapelReihenfolge()
    pos = 0                                 ' Position (0-basiert), ab der gesucht wird
    For i = 0 To n - 1
        If r(i) = nach Then pos = i + 1: Exit For
    Next i
    For i = 0 To n - 1
        z = r((pos + i) Mod n)
        If Not Erledigt(z) And StapelBlatt().Cells(z, S_ZURUECK).Value <> "x" Then NaechsteOffene = z: Exit Function
    Next i
End Function

' Stapelzeile der Rechnung im Blatt Rechnung (nur wenn sie aus diesem Stapel stammt)
Private Function AktuelleZeile() As Long
    Dim ws As Worksheet, z As Long, nr As String, quelle As String
    nr = CStr(Feld("f_RechNr").Value)
    quelle = LCase$(PfadBereinigt(CStr(Feld("f_Quelldatei").Value)))
    If Len(nr) = 0 And Len(quelle) = 0 Then Exit Function
    Set ws = StapelBlatt()
    ' Ohne Rechnungsnummer (z. B. Gutschrift, Nummer wird von Hand ergänzt) zählt nur die Datei;
    ' in der Spalte RE-Nr steht dann noch der Dateiname (ab 1.56.1 / 1.48.1 / 1.28.2)
    For z = 2 To StapelAnzahl() + 1
        If LCase$(CStr(ws.Cells(z, S_TEIL).Value)) = quelle And _
           (CStr(ws.Cells(z, S_RENR).Value) = nr Or Len(nr) = 0 Or StapelAusAblage()) Then
            AktuelleZeile = z
            Exit Function
        End If
    Next z
End Function

Private Function TeilVonZeile(ByVal z As Long) As String
    If z >= 2 Then TeilVonZeile = CStr(StapelBlatt().Cells(z, S_TEIL).Value)
End Function

' Datei der Zeile vorhanden? Fehlt eine Teildatei (TEMP-Ordner aufgeräumt), teilt
' TXT2E die Spool-Datei erneut auf (modSpool.StapelTeileNeu). False = nicht möglich
' (Meldung kam schon).
Private Function TeilSicherstellen(ByVal z As Long) As Boolean
    Dim quelle As String
    If DateiVorhanden(TeilVonZeile(z)) Then TeilSicherstellen = True: Exit Function
    If StapelAusAblage() Then
        ' Teildatei einer Sammeldatei (XL2E): Sammeldatei erneut aufteilen (modSammel)
        quelle = CStr(StapelBlatt().Cells(z, S_HERKUNFT).Value)
        If Len(quelle) > 0 And DateiVorhanden(quelle) Then
            On Error Resume Next
            Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!SammelTeileNeu", quelle
            On Error GoTo 0
            If DateiVorhanden(TeilVonZeile(z)) Then TeilSicherstellen = True: Exit Function
        End If
        MsgBox "Die Datei wurde nicht gefunden:" & vbLf & TeilVonZeile(z) & vbLf & vbLf & _
               "Wurde sie verschoben oder umbenannt, oder ist das Laufwerk nicht erreichbar?", vbExclamation, TOOL_NAME
        Exit Function
    End If
    quelle = CStr(StapelBlatt().Cells(z, S_HERKUNFT).Value)  ' angehängte Spool-Datei (ab TXT2E 1.33.0)
    If Len(quelle) > 0 And DateiVorhanden(quelle) Then
        On Error Resume Next
        Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!SpoolAufteilen", quelle
        On Error GoTo 0
        If DateiVorhanden(TeilVonZeile(z)) Then TeilSicherstellen = True: Exit Function
    End If
    quelle = StapelQuelle()
    If DateiVorhanden(quelle) Then
        ProduktAufruf "StapelTeileNeu"
        If DateiVorhanden(TeilVonZeile(z)) Then TeilSicherstellen = True: Exit Function
    End If
    MsgBox "Die Rechnung " & StapelBlatt().Cells(z, S_RENR).Value & " ist nicht mehr vorhanden, und die Spool-Datei wurde nicht gefunden:" & _
           vbLf & quelle & vbLf & vbLf & "Bitte die Spool-Datei erneut einlesen.", vbExclamation, TOOL_NAME
End Function

' Stapel aus abgelegten Dateien (PDF2E/XL2E) statt aus einer Spool-Datei
Private Function StapelAusAblage() As Boolean
    StapelAusAblage = (CStr(StapelBlatt().Range(ZELLE_ART).Value) = ART_DATEIEN)
End Function

Private Function DateiName(ByVal pfad As String) As String
    DateiName = Mid$(pfad, InStrRev(pfad, "\") + 1)
End Function
