Attribute VB_Name = "modSpool"
'==============================================================================
' TXT2E: Spool-Datei der BSI-Software in einzelne Rechnungen aufteilen
'
' Die BSI-Software druckt Rechnungen auf einen Nadeldrucker (ESC/P). Statt des
' Druckers kann sie in eine Datei schreiben ("Spool-Datei", z. B. L400_261127_...):
'   - Codepage 437 (DOS), Zeilenende CR LF
'   - Seitenvorschub FF (Chr 12), oft direkt nach CR
'   - Druckersteuerung ESC @, ESC E/F (fett), ESC W/w (breit/hoch), ESC x, ESC r ...
'   - beliebig viele Rechnungen hintereinander, eine Rechnung über mehrere Seiten
'     ("Blatt: 2"), dazwischen Duplikate (Vermerk "Duplikat") und Kopien für den
'     Zentralregulierer ohne Rechnungsnummer
'
' SpoolAufteilen liest die Datei, entfernt die Steuerzeichen, trennt die Seiten,
' gruppiert sie nach der Rechnungsnummer im Kopf und schreibt je Rechnung eine
' Textdatei (UTF-8, Seiten durch FF getrennt) in den Arbeitsordner
' %TEMP%\TXT2E\<Name der Spool-Datei>\RE_<Rechnungsnummer>.txt. Übersprungene
' Seiten stehen im Protokoll. Diese Teildatei ist danach die "Quelldatei" der
' Rechnung (Blatt Rechnung, Doppelklick öffnet sie).
'
' Mit tests/spool_test.py (aufteilen, rumpf) abgleichen.
'==============================================================================
Option Explicit

Public Const SPOOL_TEIL_PRAEFIX As String = "RE_"

' Codepage 437, Zeichen 128-255 als Unicode (hexadezimal)
Private Const CP437_OBEN As String = _
    "00C7 00FC 00E9 00E2 00E4 00E0 00E5 00E7 00EA 00EB 00E8 00EF 00EE 00EC 00C4 00C5 " & _
    "00C9 00E6 00C6 00F4 00F6 00F2 00FB 00F9 00FF 00D6 00DC 00A2 00A3 00A5 20A7 0192 " & _
    "00E1 00ED 00F3 00FA 00F1 00D1 00AA 00BA 00BF 2310 00AC 00BD 00BC 00A1 00AB 00BB " & _
    "2591 2592 2593 2502 2524 2561 2562 2556 2555 2563 2551 2557 255D 255C 255B 2510 " & _
    "2514 2534 252C 251C 2500 253C 255E 255F 255A 2554 2569 2566 2560 2550 256C 2567 " & _
    "2568 2564 2565 2559 2558 2552 2553 256B 256A 2518 250C 2588 2584 258C 2590 2580 " & _
    "03B1 00DF 0393 03C0 03A3 03C3 00B5 03C4 03A6 0398 03A9 03B4 221E 03C6 03B5 2229 " & _
    "2261 00B1 2265 2264 2320 2321 00F7 2248 00B0 2219 00B7 221A 207F 00B2 25A0 00A0"

' ESC mit Folgezeichen (ohne bzw. mit einem Parameterbyte), danach übrige
' Steuerzeichen außer LF und FF
Private Const MUSTER_ESC As String = "\x1b(?:[@4567EFMPg]|[xrwWlQC-][\s\S])"
Private Const MUSTER_STEUER As String = "[\x00-\x08\x0b\x0d-\x1f\x7f]"
' Kunde, Rechnungsnummer, Datum im Kopf (wie modParserBSI)
Private Const MUSTER_KOPF As String = "(\d+)\s+(\d{5,})\s+(\d{1,2}\.\d{1,2}\.\d{4})\s*$"

Private mTabelle(128 To 255) As Long
' Ergebnis des letzten Aufteilens für das Stapelfenster ("3 Seiten übersprungen ...")
Public SpoolErgebnis As String

'------------------------------------------------------------------------------
' Aufteilen
'------------------------------------------------------------------------------

' Teilt die Spool-Datei auf. Ergebnis: Pfade der Teildateien in der Reihenfolge
' der Spool-Datei (leer, wenn keine Rechnung erkannt wurde).
Public Function SpoolAufteilen(ByVal spoolPfad As String) As Collection
    Dim text As String, seiten() As String, i As Long, m As Object, reKopf As Object
    Dim nummern As New Collection, inhalt As Object, nr As String, ordner As String
    Dim erg As New Collection, ueber As Long, z As Variant

    spoolPfad = PfadBereinigt(spoolPfad)
    If Not DateiVorhanden(spoolPfad) Then Err.Raise vbObjectError + 70, , "Spool-Datei nicht gefunden: " & spoolPfad
    text = SpoolText(spoolPfad)
    Set reKopf = NeuesRegex(MUSTER_KOPF)
    reKopf.MultiLine = True
    Set inhalt = CreateObject("Scripting.Dictionary")
    seiten = Split(text, Chr$(12))
    For i = 0 To UBound(seiten)
        If Len(Trim$(Replace(Replace(seiten(i), vbLf, ""), vbTab, ""))) > 0 Then
            Set m = Treffer(reKopf, seiten(i))
            If m Is Nothing Then
                ueber = ueber + 1
                Protokoll "Info", "Spool-Datei: Seite " & i + 1 & " ohne Rechnungsnummer übersprungen (z. B. Kopie für den Zentralregulierer): " & SeitenAnfang(seiten(i))
            ElseIf InStr(1, seiten(i), "Duplikat", vbTextCompare) > 0 Then
                ueber = ueber + 1
                Protokoll "Info", "Spool-Datei: Seite " & i + 1 & " übersprungen (Duplikat der Rechnung " & m.SubMatches(1) & ")."
            Else
                nr = m.SubMatches(1)
                If inhalt.Exists(nr) Then
                    inhalt(nr) = inhalt(nr) & Chr$(12) & seiten(i)
                Else
                    inhalt.Add nr, seiten(i)
                    nummern.Add nr
                End If
            End If
        End If
    Next i
    Protokoll "Info", "Spool-Datei " & Mid$(spoolPfad, InStrRev(spoolPfad, "\") + 1) & ": " & nummern.Count & _
                      " Rechnung(en), " & ueber & " Seite(n) übersprungen."
    SpoolErgebnis = IIf(ueber > 0, ueber & " Seite(n) übersprungen (Duplikate, Kopien ohne Rechnungsnummer).", "")
    If nummern.Count = 0 Then
        Set SpoolAufteilen = erg
        Exit Function
    End If

    ordner = SpoolArbeitsordner(spoolPfad)
    If Not OrdnerVorhanden(ordner) Then
        If Not OrdnerAnlegen(ordner) Then Err.Raise vbObjectError + 71, , "Arbeitsordner für die Rechnungen nicht anlegbar: " & ordner
    End If
    ' alte Teildateien entfernen (Spool-Datei erneut eingelesen)
    On Error Resume Next
    Kill ordner & "\" & SPOOL_TEIL_PRAEFIX & "*.txt"
    On Error GoTo 0
    For Each z In nummern
        Utf8Schreiben ordner & "\" & SPOOL_TEIL_PRAEFIX & DateinameBereinigt(CStr(z)) & ".txt", CStr(inhalt(CStr(z)))
        erg.Add ordner & "\" & SPOOL_TEIL_PRAEFIX & DateinameBereinigt(CStr(z)) & ".txt"
    Next z
    Set SpoolAufteilen = erg
End Function

' Spool-Datei aufteilen und als Stapel anlegen (aus modProdukt.QuelleAuswaehlen).
' Eine Rechnung: ihre Teildatei zurück, kein Stapel. Mehrere: Stapel (modStapel),
' alle vorab prüfen, Teildatei der ersten offenen Rechnung zurück; das Fenster
' erscheint nach dem Einlesen. Leer = abgebrochen bzw. nichts erkannt (Meldung kam schon).
Public Function StapelAusSpool(ByVal spool As String) As String
    Dim teile As Collection, nummern As New Collection, z As Variant, herk As New Collection
    Set teile = SpoolAufteilen(spool)
    If teile.Count = 0 Then
        MsgBox "In der Datei wurde keine BSI-Rechnung erkannt:" & vbLf & spool & vbLf & vbLf & _
               "Erwartet wird die Druckdatei (Spool) der BSI-Software mit dem Kopf 'Kun-Nr. Rech-Nr. Datum'.", vbExclamation, TOOL_NAME
        Exit Function
    End If
    ' Stapelfenster offen und höchstens "Stapel anhängen bis" Rechnungen: anhängen
    ' (ab TXT2E 1.33.0, Frank 16.12.2026), sonst neuer Stapel wie bisher
    For Each z In teile
        nummern.Add SpoolTeilNummer(CStr(z))
        herk.Add spool
    Next z
    If StapelAnhaengenMoeglich("Spool", teile.Count) Then
        StapelAusSpool = StapelAnhaengen(teile, herk, SpoolErgebnis, "Spool", nummern)
        Exit Function
    End If
    If Not StapelErsetzenOk("die neue Spool-Datei") Then Exit Function
    ' Mehr Rechnungen als "Stapel max. Rechnungen": Rückfrage (ab TXT2E 1.31.0)
    If Not StapelGrenzeOk(teile.Count, "Die Spool-Datei enthält") Then Exit Function
    ' Auch eine Spool-Datei mit nur einer Rechnung wird ein Stapel (mit einem Eintrag): jede
    ' eingelesene Datei ersetzt den Stapel (Frank 15.12.2026, ab TXT2E 1.28.4)
    StapelAusSpool = StapelAnlegen(teile, nummern, spool, "Spool", SpoolErgebnis)
End Function

' Teildateien fehlen (TEMP aufgeräumt): Spool-Datei des Stapels erneut aufteilen
' (über ProduktAufruf aus modStapel)
Public Sub StapelTeileNeu()
    On Error Resume Next
    If DateiVorhanden(StapelQuelle()) Then SpoolAufteilen StapelQuelle()
End Sub

' Arbeitsordner für die Teildateien einer Spool-Datei (ohne Backslash am Ende)
Public Function SpoolArbeitsordner(ByVal spoolPfad As String) As String
    SpoolArbeitsordner = SpoolBasisordner() & "\" & DateinameBereinigt(Mid$(spoolPfad, InStrRev(spoolPfad, "\") + 1))
End Function

Private Function SpoolBasisordner() As String
    Dim t As String
    t = Environ$("TEMP")
    If Len(t) = 0 Then t = Environ$("TMP")
    If Len(t) = 0 Then t = ThisWorkbook.Path
    SpoolBasisordner = PfadBereinigt(t) & "\" & TOOL_NAME
End Function

' Liegt die Datei im Arbeitsordner (Teildatei einer Spool-Datei)?
Public Function IstSpoolTeil(ByVal pfad As String) As Boolean
    Dim basis As String
    basis = LCase$(SpoolBasisordner() & "\")
    IstSpoolTeil = (LCase$(Left$(PfadBereinigt(pfad), Len(basis))) = basis) And _
                   LCase$(Right$(pfad, 4)) = ".txt"
End Function

' Rechnungsnummer aus dem Namen der Teildatei (RE_2606935.txt -> 2606935)
Public Function SpoolTeilNummer(ByVal pfad As String) As String
    Dim n As String
    n = Mid$(pfad, InStrRev(pfad, "\") + 1)
    If LCase$(Left$(n, Len(SPOOL_TEIL_PRAEFIX))) = LCase$(SPOOL_TEIL_PRAEFIX) Then n = Mid$(n, Len(SPOOL_TEIL_PRAEFIX) + 1)
    If InStrRev(n, ".") > 0 Then n = Left$(n, InStrRev(n, ".") - 1)
    SpoolTeilNummer = n
End Function

'------------------------------------------------------------------------------
' Text
'------------------------------------------------------------------------------

' Ganze Spool-Datei als Text: Codepage 437 nach Unicode, CR LF -> LF,
' Druckersteuerung entfernt, Seiten durch FF getrennt
Public Function SpoolText(ByVal pfad As String) As String
    Dim re As Object, t As String
    t = Cp437Lesen(pfad)
    t = Replace(Replace(t, vbCrLf, vbLf), vbCr & Chr$(12), Chr$(12))
    t = Replace(t, vbCr, vbLf)              ' einzelnes CR (Überdrucken) als neue Zeile
    Set re = NeuesRegex(MUSTER_ESC)
    re.Global = True
    t = re.Replace(t, "")
    re.Pattern = MUSTER_STEUER
    t = re.Replace(t, "")
    SpoolText = t
End Function

' Text einer Teildatei (UTF-8)
Public Function SpoolTeilLesen(ByVal pfad As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2                             ' Text
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile pfad
    SpoolTeilLesen = Replace(Replace(st.ReadText(-1), vbCrLf, vbLf), vbCr, vbLf)
    st.Close
End Function

' Text für die Positionen (wie pdftotext -raw): je Zeile die Leerzeichen
' zusammengefasst, Leerzeilen entfernt, Seiten weiter durch FF getrennt
Public Function RumpfAusLayout(ByVal text As String) As String
    Dim seiten() As String, zeilen() As String, i As Long, j As Long, s As String, seite As String, erg As String
    seiten = Split(text, Chr$(12))
    For i = 0 To UBound(seiten)
        zeilen = Split(seiten(i), vbLf)
        seite = ""
        For j = 0 To UBound(zeilen)
            s = Application.WorksheetFunction.Trim(Replace(zeilen(j), vbTab, " "))
            If Len(s) > 0 Then seite = seite & IIf(Len(seite) > 0, vbLf, "") & s
        Next j
        erg = erg & IIf(i > 0, Chr$(12), "") & seite
    Next i
    RumpfAusLayout = erg
End Function

' Bytes lesen und nach Unicode wandeln (über ein Byte-Feld, schnell auch bei
' großen Dateien)
Private Function Cp437Lesen(ByVal pfad As String) As String
    Dim f As Integer, b() As Byte, u() As Byte, n As Long, i As Long, c As Long
    TabelleAufbauen
    f = FreeFile
    Open pfad For Binary Access Read Shared As #f
    n = LOF(f)
    If n = 0 Then Close #f: Exit Function
    ReDim b(0 To n - 1)
    Get #f, , b
    Close #f
    ReDim u(0 To 2 * n - 1)
    For i = 0 To n - 1
        If b(i) < 128 Then c = b(i) Else c = mTabelle(b(i))
        u(2 * i) = c And &HFF
        u(2 * i + 1) = (c \ 256) And &HFF
    Next i
    Cp437Lesen = u                          ' Byte-Feld (UTF-16LE) -> String
End Function

Private Sub TabelleAufbauen()
    Dim t() As String, i As Long
    If mTabelle(128) <> 0 Then Exit Sub
    t = Split(CP437_OBEN, " ")
    For i = 0 To 127
        mTabelle(128 + i) = CLng("&H" & t(i))
    Next i
End Sub

Private Sub Utf8Schreiben(ByVal pfad As String, ByVal text As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText Replace(text, vbLf, vbCrLf)
    st.SaveToFile pfad, 2                   ' adSaveCreateOverWrite
    st.Close
End Sub

' Erste nicht leere Zeilen einer Seite für das Protokoll
Private Function SeitenAnfang(ByVal seite As String) As String
    Dim z As Variant, n As Long
    For Each z In Split(seite, vbLf)
        If Len(Trim$(z)) > 0 Then
            SeitenAnfang = SeitenAnfang & IIf(n > 0, " / ", "") & Trim$(z)
            n = n + 1
            If n >= 3 Then Exit For
        End If
    Next z
End Function
