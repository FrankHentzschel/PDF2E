Attribute VB_Name = "modStarter"
'==============================================================================
' Starter für PDF2E, XL2E und TXT2E (eine Mappe für alle Produkte)
'
' Die Starter-Mappe (Start.xlsm, ältere Plätze: Start_PDF2E.xlsm) liegt lokal,
' die Desktop-Verknüpfung zeigt auf sie. Welches Produkt sie startet, steht im
' Blatt "Starter" unter "Produkt". Beim Öffnen:
'   1. Einstellungen und Pfade prüfen (Blatt "Starter")
'   2. Ist der letzte Start nicht fertig geworden (Merker <Produkt>.start im
'      lokalen Programmordner), Vorversion anbieten
'   3. Vorgegebene Version bestimmen:
'        - ab 1.3.0 zuerst im Web (Eintrag "Update-URL" = Kanal des Kunden):
'          <URL>/<Produkt>.version.txt mit Version, Datei (.bin), Groesse,
'          Sha256 (der Datei) und Signatur (RSA, ab 1.4.0). Weicht die lokale Version ab,
'          wird die Mappe geladen: in den Update-Ordner (Zwischenspeicher für
'          die anderen Plätze, mit Versionsdatei), ohne Schreibrechte dort
'          direkt in den lokalen Programmordner. Übernommen wird nur eine Mappe
'          mit gültiger Signatur und passender Prüfsumme. Web nicht erreichbar
'          (3 s): weiter wie unten
'        - Versionsdatei <Produkt>.version.txt im Update-Ordner vorhanden:
'          deren "Version" gilt, auch wenn sie niedriger ist als die lokale
'          (Rückschritt bzw. Korrekturversion zentral steuerbar)
'        - sonst wie bisher: Version der Mappe im Update-Ordner (Blatt Start,
'          Zelle Z1), geholt wird nur eine neuere
'   4. Weicht die lokale Version ab: Mappe unter Temp-Namen kopieren, prüfen
'      (Größe, Version), bisherige Mappe in "Vorversionen" sichern (die zwei
'      neuesten bleiben), dann ersetzen
'   5. Lokale Mappe ohne Ereignisse öffnen, Bereich 2 in das Blatt
'      "Arbeitsplatz" übertragen, Programm starten (AnwendungStart)
'   6. Gibt das Web oder der Update-Ordner einen anderen Starter vor
'      (Start.version.txt), ersetzt sich der Starter selbst; die Einträge im
'      Blatt "Starter" werden in die neue Mappe übernommen
'
' Vorversion: beim Öffnen Strg oder Umschalt gedrückt halten, dann zeigt der
' Starter sein Blatt mit den Schaltflächen "Jetzt starten" und "Vorversion
' starten". Die Vorversion läuft einmalig; beim nächsten normalen Start gilt
' wieder die Vorgabe aus dem Update-Ordner.
'
' Pfade dürfen absolut (C:\..., \\SERVER\...) oder relativ zum Ordner dieser
' Starter-Mappe angegeben werden (z. B. Programm, .\Daten\PDF2E_Daten.accdb,
' ..\Update). Relative Pfade werden beim Start in absolute umgerechnet, auch
' die Pfade aus Bereich 2 (Einträge mit "Pfad" oder "Ordner" im Namen).
'
' Ereignisse schreibt der Starter in Starter.log im lokalen Programmordner.
'==============================================================================
Option Explicit

Private Const BLATT As String = "Starter"
Private Const BEREICH2 As String = "Einstellung für die Programmmappe"
Private Const STARTER_VERSION As String = "1.4.3"
Private Const PRODUKTE As String = "|PDF2E|XL2E|TXT2E|"
Private Const ORDNER_VORVERSIONEN As String = "Vorversionen"
Private Const VORVERSIONEN_BEHALTEN As Long = 2
Private Const STARTER_NAME As String = "Start"            ' Start.xlsm / Start.version.txt im Update-Ordner
Private Const PROTOKOLL_DATEI As String = "Starter.log"
' Web-Update (ab 1.3.0). Eintrag "Update-URL" im Blatt Starter, ab 1.4.0 je Kunde
' ein eigener Kanal: vollständige Adresse (https://...) oder nur der Kanalname
' (dann UPDATE_BASIS davor). Leer, fehlt oder "aus" = kein Web-Abruf.
Private Const UPDATE_BASIS As String = "https://office-dev.de/updates/"
Private Const WEB_SEKUNDEN_VERSION As Double = 3          ' Zeitlimit Versionsdatei
Private Const WEB_SEKUNDEN_DATEI As Double = 300          ' Zeitlimit Mappe
' Öffentlicher Schlüssel (RSA-2048, BCRYPT_RSAPUBLIC_BLOB als Hex) zum Prüfen
' der Signatur. Darf jeder sehen. Den privaten Schlüssel zum Unterschreiben hat
' nur Frank (SchluesselErzeugen.ps1 / Veroeffentlichen.ps1). Leer = kein Web-Update.
Private Const OEFFENTLICHER_SCHLUESSEL As String = "525341310008000003000000000100000000000000000000010001c3c79f70ccb49559392f3f61673a497d6eb42a6b63f629b722d50949b4638455928f82a10e758057a4188117de8ba8167b922ea1c52cd7c04f5bd2c0132fc83bca7624e233b270cbb7a746eefca9a27e12005c24197b862099e067fbaf9ee486caed78c806898b83586a10810d5489c6d1fa8158f0a524d9216deea5c6409ef0c30bfcfe5961a3bb74e9e28851cc8de891004ca5e9d789a893c64724d68a2ba228279a820540341a7d7b83332cddb57fed652521f68eee255274a581e0aa1b449fffbbff81532b0dd21bd5decedf335477da5bd364ffbf101e38c520a4b5a961e04b1fe69ab2998c4fa8094718de97c32f9641f8d1258b33cd4a6e2e6728e3d1"
Private Const BCRYPT_PAD_PKCS1 As Long = 2
Private Const SIGNATUR_PRAEFIX As String = "Starter-Signatur-1|"
' Ältere Starter prüfen keine Signatur: kein Selbst-Update auf eine Version darunter
' (auch nicht über eine alte Start.version.txt im Update-Ordner).
Private Const STARTER_MIN_VERSION As String = "1.4.0"

Private mLokal As String                ' lokaler Programmordner (für Protokoll und Vorversionen)
Private mUrl As String                  ' Web-Adresse ohne / am Ende, leer = kein Web-Abruf
Private mWebFehler As String            ' Grund des letzten fehlgeschlagenen Web-Abrufs

#If VBA7 Then
    Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    Private Declare PtrSafe Function BCryptOpenAlgorithmProvider Lib "bcrypt.dll" (ByRef phAlgorithm As LongPtr, ByVal pszAlgId As LongPtr, _
        ByVal pszImplementation As LongPtr, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function BCryptCloseAlgorithmProvider Lib "bcrypt.dll" (ByVal hAlgorithm As LongPtr, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function BCryptCreateHash Lib "bcrypt.dll" (ByVal hAlgorithm As LongPtr, ByRef phHash As LongPtr, _
        ByVal pbHashObject As LongPtr, ByVal cbHashObject As Long, ByVal pbSecret As LongPtr, ByVal cbSecret As Long, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function BCryptHashData Lib "bcrypt.dll" (ByVal hHash As LongPtr, ByVal pbInput As LongPtr, ByVal cbInput As Long, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function BCryptFinishHash Lib "bcrypt.dll" (ByVal hHash As LongPtr, ByVal pbOutput As LongPtr, ByVal cbOutput As Long, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function BCryptDestroyHash Lib "bcrypt.dll" (ByVal hHash As LongPtr) As Long
    Private Declare PtrSafe Function BCryptImportKeyPair Lib "bcrypt.dll" (ByVal hAlgorithm As LongPtr, ByVal hImportKey As LongPtr, _
        ByVal pszBlobType As LongPtr, ByRef phKey As LongPtr, ByVal pbInput As LongPtr, ByVal cbInput As Long, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function BCryptVerifySignature Lib "bcrypt.dll" (ByVal hKey As LongPtr, ByVal pPaddingInfo As LongPtr, _
        ByVal pbHash As LongPtr, ByVal cbHash As Long, ByVal pbSignature As LongPtr, ByVal cbSignature As Long, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function BCryptDestroyKey Lib "bcrypt.dll" (ByVal hKey As LongPtr) As Long
#Else
    Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    Private Declare Function BCryptOpenAlgorithmProvider Lib "bcrypt.dll" (ByRef phAlgorithm As Long, ByVal pszAlgId As Long, _
        ByVal pszImplementation As Long, ByVal dwFlags As Long) As Long
    Private Declare Function BCryptCloseAlgorithmProvider Lib "bcrypt.dll" (ByVal hAlgorithm As Long, ByVal dwFlags As Long) As Long
    Private Declare Function BCryptCreateHash Lib "bcrypt.dll" (ByVal hAlgorithm As Long, ByRef phHash As Long, _
        ByVal pbHashObject As Long, ByVal cbHashObject As Long, ByVal pbSecret As Long, ByVal cbSecret As Long, ByVal dwFlags As Long) As Long
    Private Declare Function BCryptHashData Lib "bcrypt.dll" (ByVal hHash As Long, ByVal pbInput As Long, ByVal cbInput As Long, ByVal dwFlags As Long) As Long
    Private Declare Function BCryptFinishHash Lib "bcrypt.dll" (ByVal hHash As Long, ByVal pbOutput As Long, ByVal cbOutput As Long, ByVal dwFlags As Long) As Long
    Private Declare Function BCryptDestroyHash Lib "bcrypt.dll" (ByVal hHash As Long) As Long
    Private Declare Function BCryptImportKeyPair Lib "bcrypt.dll" (ByVal hAlgorithm As Long, ByVal hImportKey As Long, _
        ByVal pszBlobType As Long, ByRef phKey As Long, ByVal pbInput As Long, ByVal cbInput As Long, ByVal dwFlags As Long) As Long
    Private Declare Function BCryptVerifySignature Lib "bcrypt.dll" (ByVal hKey As Long, ByVal pPaddingInfo As Long, _
        ByVal pbHash As Long, ByVal cbHash As Long, ByVal pbSignature As Long, ByVal cbSignature As Long, ByVal dwFlags As Long) As Long
    Private Declare Function BCryptDestroyKey Lib "bcrypt.dll" (ByVal hKey As Long) As Long
#End If

' Aufruf aus Workbook_Open
Public Sub StarterOeffnen()
    If GetKeyState(&H11) < 0 Or GetKeyState(&H10) < 0 Then       ' Strg oder Umschalt gedrückt
        On Error Resume Next
        ZeilenSicherstellen
        SchaltflaechenSicherstellen
        TitelSetzen
        On Error GoTo 0
        ThisWorkbook.Worksheets(BLATT).Activate
        Exit Sub
    End If
    Application.OnTime Now, "'" & ThisWorkbook.Name & "'!Starten"    ' erst nach dem vollständigen Öffnen
End Sub

' Makro für die Schaltfläche "Jetzt starten" (und den normalen Start)
Public Sub Starten()
    StartAblauf False
End Sub

' Makro für die Schaltfläche "Vorversion starten": einmalig, ohne Update
Public Sub VorversionStarten()
    StartAblauf True
End Sub

Private Sub StartAblauf(ByVal vorversion As Boolean)
    Dim produkt As String, quelle As String, mappe As String, lok As String
    Dim vLok As String, vNeu As String, wb As Workbook, ereignisse As Boolean
    Dim geaendert As Long, meldung As String, vv As String, merker As String

    On Error GoTo Fehler
    produkt = UCase$(Wert("Produkt"))
    quelle = PfadAbsolut(OhneBackslash(Wert("Update-Ordner")))
    mLokal = PfadAbsolut(OhneBackslash(Wert("Programmordner lokal")))
    mUrl = UpdateUrl()
    If InStr(1, PRODUKTE, "|" & produkt & "|") = 0 Or Len(produkt) = 0 Then Abbruch "Produkt muss PDF2E, XL2E oder TXT2E sein (Blatt '" & BLATT & "')."
    If Len(mLokal) = 0 Then Abbruch "Bitte 'Programmordner lokal' eintragen."
    mappe = produkt & ".xlsm"
    lok = mLokal & "\" & mappe
    merker = mLokal & "\" & produkt & ".start"

    ' Programm schon offen: nur nach vorne holen
    If MappeOffen(mappe) Then
        Workbooks(mappe).Activate
        ThisWorkbook.Close False
        Exit Sub
    End If

    If Not OrdnerExistiert(mLokal) Then
        On Error Resume Next
        OrdnerAnlegen mLokal
        On Error GoTo Fehler
        If Not OrdnerExistiert(mLokal) Then Abbruch "Der lokale Programmordner fehlt und kann nicht angelegt werden:" & vbLf & mLokal & vbLf & _
            "Laufwerk vorhanden, Schreibrechte? Bitte 'Programmordner lokal' prüfen."
    End If
    AltSicherungUebernehmen produkt, lok
    If DateiDa(lok) Then vLok = VersionLesen(lok)

    ' Letzter Start nicht fertig geworden? Dann Vorversion anbieten
    If Not vorversion And DateiDa(merker) Then
        DateiLoeschen merker
        vv = VorversionSuchen(produkt, vLok)
        Protokoll "Letzter Start von " & produkt & " " & vLok & " wurde nicht abgeschlossen."
        If Len(vv) > 0 Then
            If MsgBox("Der letzte Start von " & produkt & " " & vLok & " wurde nicht abgeschlossen." & vbLf & vbLf & _
                      "Soll einmalig die Vorversion " & VersionAusName(vv, produkt) & " gestartet werden?" & vbLf & _
                      "(Nein = Version " & vLok & " erneut starten)", vbQuestion + vbYesNo, "Starter") = vbYes Then vorversion = True
        End If
    End If

    If vorversion Then
        vv = VorversionSuchen(produkt, vLok)
        If Len(vv) = 0 Then Abbruch "Es ist keine Vorversion vorhanden (Ordner " & mLokal & "\" & ORDNER_VORVERSIONEN & ")."
        vNeu = VersionAusName(vv, produkt)
        Application.StatusBar = "Starter: Vorversion " & vNeu & " wird geladen ..."
        Installieren vv, lok, produkt, vLok, vNeu, 0
        Protokoll "Vorversion " & vNeu & " einmalig gestartet (bisher " & IIf(Len(vLok) > 0, vLok, "keine lokale Mappe") & ")."
        meldung = produkt & " startet einmalig mit der Vorversion " & vNeu & "." & vbLf & _
                  "Beim nächsten normalen Start wird wieder die vorgegebene Version geladen."
    Else
        vNeu = UpdatePruefen(quelle, lok, produkt, vLok)
        If Len(vNeu) > 0 Then meldung = produkt & " wurde auf Version " & vNeu & " umgestellt" & _
                                        IIf(Len(vLok) > 0, " (bisher " & vLok & ").", ".")
    End If
    If Not DateiDa(lok) Then Abbruch "Keine Programmmappe gefunden:" & vbLf & lok

    ' Lokale Mappe ohne Workbook_Open öffnen, Einstellungen abgleichen
    ereignisse = Application.EnableEvents
    Application.EnableEvents = False
    Set wb = Workbooks.Open(lok, UpdateLinks:=0)
    Application.EnableEvents = ereignisse
    geaendert = EinstellungenAbgleichen(wb)
    If geaendert > 0 Then wb.Save
    Application.StatusBar = False

    ' Update auf eine höhere Version: Fenster mit den Neuerungen aus der Programmmappe
    ' (ab PDF2E 1.64.0 / XL2E 1.56.0 / TXT2E 1.36.0) statt der eigenen Meldung
    If Len(meldung) > 0 And Not vorversion And Len(vLok) > 0 And Len(vNeu) > 0 Then
        If VersionVergleich(vNeu, vLok) > 0 Then
            If NeuerungenAnzeigen(wb, vLok, vNeu) Then meldung = ""
        End If
    End If
    If Len(meldung) > 0 Then MsgBox meldung, vbInformation, "Starter"

    ' Merker: bleibt er stehen (Absturz beim Start), bietet der nächste Start die Vorversion an
    TextSchreiben merker, VersionLesenOffen(wb) & vbTab & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Application.Run "'" & wb.Name & "'!AnwendungStart"
    DateiLoeschen merker

    If Not vorversion Then StarterAktualisieren quelle
    ThisWorkbook.Close False
    Exit Sub

Fehler:
    Dim nr As Long, txt As String
    nr = Err.Number: txt = Err.Description
    Application.EnableEvents = True
    Application.StatusBar = False
    Protokoll "Fehler: " & txt
    On Error Resume Next
    ThisWorkbook.Worksheets(BLATT).Activate
    SchaltflaechenSicherstellen
    TitelSetzen
    MsgBox "Start nicht möglich:" & vbLf & txt & FehlerHinweis(nr) & vbLf & vbLf & _
           "Einstellungen im Blatt '" & BLATT & "' prüfen und 'Jetzt starten' wählen.", vbExclamation, "Starter " & STARTER_VERSION
End Sub

'------------------------------------------------------------------------------
' Update-Prüfung. Rückgabe: geladene Version, leer = nichts geändert.
' Ohne erreichbaren Update-Ordner wird mit der lokalen Mappe gestartet.
'------------------------------------------------------------------------------
Private Function UpdatePruefen(ByVal quelle As String, ByVal lok As String, ByVal produkt As String, ByVal vLok As String) As String
    Dim vd As Object, netz As String, vZiel As String, groesse As Double, vorgabe As Boolean, laden As Boolean, pruef As String

    ' 1. Web (ab 1.3.0): Vorgabe aus <URL>/<Produkt>.version.txt
    If Len(mUrl) > 0 Then
        If Len(WertOptional("Backend-Pfad")) = 0 Then
            Protokoll "Web-Update übersprungen: kein Backend-Pfad eingetragen (Stammdaten lägen in der Mappe)."
        Else
            Set vd = WebVorgabe(produkt)
            If Not vd Is Nothing Then
                vZiel = vd("Version")
                If DateiDa(lok) And VersionVergleich(vZiel, vLok) = 0 Then Exit Function    ' aktuell
                Application.StatusBar = "Starter: " & produkt & " " & vZiel & " wird aus dem Internet geladen ..."
                netz = WebDateiBereitstellen(produkt, vd, quelle, mLokal)
                If Len(netz) > 0 Then
                    Installieren netz, lok, produkt, vLok, vZiel, Val(vd("Groesse")), vd("Sha256")
                    If InStr(1, netz, "\~", vbTextCompare) > 0 Then DateiLoeschen netz            ' lokale Download-Datei
                    Protokoll produkt & " " & vZiel & " aus dem Web geladen über " & netz & " (bisher " & IIf(Len(vLok) > 0, vLok, "keine") & ")."
                    UpdatePruefen = vZiel
                    Exit Function
                End If
                Protokoll "Web-Download von " & produkt & " " & vZiel & " fehlgeschlagen: " & mWebFehler & ". Weiter mit dem Update-Ordner."
            End If
        End If
    End If

    ' 2. Update-Ordner (Netzlaufwerk)
    If Len(quelle) = 0 Then
        If Not DateiDa(lok) Then Abbruch "Es gibt noch keine lokale Programmmappe, und weder Internet noch Update-Ordner liefern eine." & _
                                         IIf(Len(mWebFehler) > 0, vbLf & "Internet: " & mWebFehler, "")
        Exit Function                                       ' keine Update-Prüfung eingestellt
    End If
    If Not OrdnerExistiert(quelle) Then
        If Not DateiDa(lok) Then Abbruch "Der Update-Ordner ist nicht erreichbar und lokal gibt es noch keine Programmmappe:" & vbLf & quelle
        Protokoll "Update-Ordner nicht erreichbar: " & quelle
        MsgBox "Der Update-Ordner ist nicht erreichbar:" & vbLf & quelle & vbLf & vbLf & _
               "Es wird ohne Update-Prüfung gestartet.", vbExclamation, "Starter"
        Exit Function
    End If

    Set vd = VersionsdateiLesen(quelle & "\" & produkt & ".version.txt")
    If Not vd Is Nothing Then
        vorgabe = True
        vZiel = vd("Version")
        netz = quelle & "\" & IIf(Len(vd("Datei")) > 0, vd("Datei"), produkt & ".xlsm")
        groesse = Val(vd("Groesse"))
        pruef = vd("Sha256")              ' nur signierte Versionsdateien (ab 1.4.0) tragen Sha256
        If Len(vZiel) = 0 Then Abbruch "In der Versionsdatei fehlt die Zeile 'Version=...':" & vbLf & quelle & "\" & produkt & ".version.txt"
        If Len(pruef) > 0 And Len(OEFFENTLICHER_SCHLUESSEL) > 0 And Not SignaturOk(produkt, vd) Then Abbruch "Die Versionsdatei im Update-Ordner ist verändert worden (Signatur passt nicht):" & vbLf & _
                                                              quelle & "\" & produkt & ".version.txt" & vbLf & "Bitte den Betreuer informieren."
    Else
        netz = quelle & "\" & produkt & ".xlsm"
    End If
    If Not DateiDa(netz) Then
        If Not DateiDa(lok) Then Abbruch "Im Update-Ordner liegt keine Programmmappe:" & vbLf & netz
        If vorgabe Then Protokoll "Mappe aus der Versionsdatei fehlt: " & netz
        Exit Function
    End If
    If Not vorgabe Then vZiel = VersionLesen(netz)

    If Not DateiDa(lok) Then
        laden = True
    ElseIf vorgabe Then
        laden = (VersionVergleich(vZiel, vLok) <> 0)      ' Vorgabe gilt, auch niedriger
    Else
        laden = (VersionVergleich(vZiel, vLok) > 0)       ' ohne Versionsdatei nur neuere
    End If
    If Not laden Then Exit Function

    Application.StatusBar = "Starter: Version " & vZiel & " wird geladen ..."
    Installieren netz, lok, produkt, vLok, vZiel, groesse, pruef
    Protokoll produkt & " " & vZiel & " geladen aus " & netz & " (bisher " & IIf(Len(vLok) > 0, vLok, "keine") & ")."
    UpdatePruefen = vZiel
End Function

'------------------------------------------------------------------------------
' Mappe "von" als lokale Programmmappe einsetzen: erst unter Temp-Namen
' kopieren und prüfen, dann die bisherige sichern und ersetzen. So bleibt bei
' einem Abbruch die bisherige lokale Mappe unverändert.
'------------------------------------------------------------------------------
Private Sub Installieren(ByVal von As String, ByVal lok As String, ByVal produkt As String, _
                         ByVal vLok As String, ByVal vZiel As String, ByVal groesse As Double, _
                         Optional ByVal pruefsumme As String = "")
    Dim fso As Object, tmp As String, vTmp As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    tmp = mLokal & "\~" & produkt & "_neu.xlsm"
    If DateiDa(tmp) Then fso.DeleteFile tmp, True
    ' FileSystemObject statt FileCopy: kopiert auch, wenn die Quelle anderswo geöffnet ist
    fso.CopyFile von, tmp, True
    If groesse > 0 Then
        If fso.GetFile(tmp).Size <> groesse Then
            fso.DeleteFile tmp, True
            Abbruch "Die Programmmappe im Update-Ordner ist unvollständig (Größe stimmt nicht mit der Versionsdatei überein):" & vbLf & von & vbLf & _
                    "Bitte später erneut starten oder den Betreuer informieren."
        End If
    End If
    If Len(pruefsumme) > 0 Then
        If StrComp(DateiSha256(tmp), pruefsumme, vbTextCompare) <> 0 Then
            fso.DeleteFile tmp, True
            Abbruch "Die Prüfsumme der Programmmappe stimmt nicht (Datei beschädigt oder verändert):" & vbLf & von & vbLf & _
                    "Bitte den Betreuer informieren."
        End If
    End If
    If Len(vZiel) > 0 Then
        vTmp = VersionLesen(tmp)
        If VersionVergleich(vTmp, vZiel) <> 0 Then
            fso.DeleteFile tmp, True
            Abbruch "Die Programmmappe hat Version " & IIf(Len(vTmp) > 0, vTmp, "(unbekannt)") & ", erwartet wird " & vZiel & ":" & vbLf & von
        End If
    End If
    If DateiDa(lok) Then
        VorversionSichern lok, produkt, vLok
        fso.DeleteFile lok, True
    End If
    fso.MoveFile tmp, lok
    VorversionenAufraeumen produkt
End Sub

'------------------------------------------------------------------------------
' Vorversionen: <lokal>\Vorversionen\<Produkt>_<Version>.xlsm
'------------------------------------------------------------------------------
Private Sub VorversionSichern(ByVal lok As String, ByVal produkt As String, ByVal v As String)
    Dim ordner As String
    ordner = mLokal & "\" & ORDNER_VORVERSIONEN
    On Error GoTo Fehler
    If Not OrdnerExistiert(ordner) Then OrdnerAnlegen ordner
    CreateObject("Scripting.FileSystemObject").CopyFile lok, ordner & "\" & produkt & "_" & IIf(Len(v) > 0, v, "0") & ".xlsm", True
    Exit Sub
Fehler:
    ' Sicherung geöffnet oder schreibgeschützt: Update trotzdem fortsetzen
    Protokoll "Sicherung der Version " & v & " übersprungen: " & Err.Description
End Sub

' Neueste Vorversion unterhalb der lokalen Version, sonst die neueste andere.
' Rückgabe: vollständiger Pfad oder leer.
Private Function VorversionSuchen(ByVal produkt As String, ByVal vLok As String) As String
    Dim f As Variant, v As String, bestUnter As String, vUnter As String, bestAnder As String, vAnder As String
    For Each f In Vorversionen(produkt)
        v = VersionAusName(CStr(f), produkt)
        If VersionVergleich(v, vLok) <> 0 Then
            If VersionVergleich(v, vLok) < 0 Then
                If Len(bestUnter) = 0 Or VersionVergleich(v, vUnter) > 0 Then bestUnter = CStr(f): vUnter = v
            Else
                If Len(bestAnder) = 0 Or VersionVergleich(v, vAnder) > 0 Then bestAnder = CStr(f): vAnder = v
            End If
        End If
    Next f
    If Len(bestUnter) > 0 Then VorversionSuchen = bestUnter Else VorversionSuchen = bestAnder
End Function

' Nur die neuesten VORVERSIONEN_BEHALTEN Versionen behalten
Private Sub VorversionenAufraeumen(ByVal produkt As String)
    Dim liste As Collection, f As Variant, i As Long, j As Long, n As Long, a() As String, t As String
    Set liste = Vorversionen(produkt)
    n = liste.Count
    If n <= VORVERSIONEN_BEHALTEN Then Exit Sub
    ReDim a(1 To n)
    For Each f In liste
        i = i + 1: a(i) = CStr(f)
    Next f
    For i = 1 To n - 1                                    ' absteigend nach Version sortieren
        For j = i + 1 To n
            If VersionVergleich(VersionAusName(a(j), produkt), VersionAusName(a(i), produkt)) > 0 Then t = a(i): a(i) = a(j): a(j) = t
        Next j
    Next i
    On Error Resume Next
    For i = VORVERSIONEN_BEHALTEN + 1 To n
        CreateObject("Scripting.FileSystemObject").DeleteFile a(i), True
    Next i
End Sub

Private Function Vorversionen(ByVal produkt As String) As Collection
    Dim fso As Object, ordner As String, f As Object
    Set Vorversionen = New Collection
    ordner = mLokal & "\" & ORDNER_VORVERSIONEN
    If Not OrdnerExistiert(ordner) Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    For Each f In fso.GetFolder(ordner).Files
        If UCase$(f.Name) Like UCase$(produkt) & "_*.XLSM" Then Vorversionen.Add f.Path
    Next f
End Function

Private Function VersionAusName(ByVal pfad As String, ByVal produkt As String) As String
    Dim n As String
    n = CreateObject("Scripting.FileSystemObject").GetBaseName(pfad)
    VersionAusName = Mid$(n, Len(produkt) + 2)
End Function

' Starter bis 1.1.x sicherten als <Produkt>_alt.xlsm im Programmordner: einmalig übernehmen
Private Sub AltSicherungUebernehmen(ByVal produkt As String, ByVal lok As String)
    Dim alt As String, v As String
    alt = mLokal & "\" & produkt & "_alt.xlsm"
    If Not DateiDa(alt) Then Exit Sub
    On Error GoTo Fehler
    v = VersionLesen(alt)
    VorversionSichern alt, produkt, v
    CreateObject("Scripting.FileSystemObject").DeleteFile alt, True
    VorversionenAufraeumen produkt
    Exit Sub
Fehler:
    Protokoll "Alte Sicherung " & alt & " nicht übernommen: " & Err.Description
End Sub

'------------------------------------------------------------------------------
' Selbst-Update des Starters: Start.version.txt und Start.xlsm im Update-Ordner.
' Läuft nach dem Programmstart; Fehler werden nur protokolliert.
'------------------------------------------------------------------------------
' Kein Selbst-Update auf einen Starter ohne Signaturprüfung (vor STARTER_MIN_VERSION)
Private Function StarterZielErlaubt(ByVal vZiel As String, ByVal wo As String) As Boolean
    StarterZielErlaubt = (VersionVergleich(vZiel, STARTER_MIN_VERSION) >= 0)
    If Not StarterZielErlaubt Then Protokoll "Starter-Rückschritt auf " & vZiel & " (Start.version.txt " & wo & ") abgelehnt: Starter vor " & _
        STARTER_MIN_VERSION & " prüfen keine Signatur. Alte Start.version.txt löschen oder durch eine neue ersetzen."
End Function

Private Sub StarterAktualisieren(ByVal quelle As String)
    Dim vd As Object, neu As String, tmp As String, ziel As String, wbNeu As Workbook, ereignisse As Boolean
    Dim fso As Object, schritt As String, vZiel As String, pruef As String, groesse As Double, webDatei As String, ausWeb As Boolean

    On Error GoTo Fehler
    schritt = "Versionsdatei lesen"
    ' Web zuerst, sonst Update-Ordner
    If Len(mUrl) > 0 Then Set vd = WebVorgabe(STARTER_NAME)
    If Not vd Is Nothing Then
        vZiel = vd("Version")
        If VersionVergleich(vZiel, STARTER_VERSION) = 0 Then Exit Sub
        If Not StarterZielErlaubt(vZiel, "im Web") Then Exit Sub
        schritt = "Laden aus dem Web"
        ausWeb = True
        neu = WebDateiBereitstellen(STARTER_NAME, vd, quelle, ThisWorkbook.Path)
        If Len(neu) = 0 Then
            Protokoll "Starter " & vZiel & " aus dem Web nicht geladen: " & mWebFehler
            Exit Sub
        End If
        If InStr(1, neu, "\~", vbTextCompare) > 0 Then webDatei = neu
    Else
        If Len(quelle) = 0 Then Exit Sub
        Set vd = VersionsdateiLesen(quelle & "\" & STARTER_NAME & ".version.txt")
        If vd Is Nothing Then Exit Sub
        vZiel = vd("Version")
        If Len(vZiel) = 0 Or VersionVergleich(vZiel, STARTER_VERSION) = 0 Then Exit Sub
        If Not StarterZielErlaubt(vZiel, "im Update-Ordner") Then Exit Sub
        If Len(vd("Sha256")) > 0 And Len(OEFFENTLICHER_SCHLUESSEL) > 0 And Not SignaturOk(STARTER_NAME, vd) Then
            Protokoll "Start.version.txt im Update-Ordner hat eine ungültige Signatur, Starter-Update übersprungen."
            Exit Sub
        End If
        neu = quelle & "\" & IIf(Len(vd("Datei")) > 0, vd("Datei"), STARTER_NAME & ".xlsm")
        If Not DateiDa(neu) Then Exit Sub
    End If
    If StrComp(neu, ThisWorkbook.FullName, vbTextCompare) = 0 Then Exit Sub    ' Master-Starter im Update-Ordner selbst
    groesse = Val(vd("Groesse"))
    pruef = vd("Sha256")

    Set fso = CreateObject("Scripting.FileSystemObject")
    ziel = ThisWorkbook.FullName
    tmp = ThisWorkbook.Path & "\~" & STARTER_NAME & "_neu.xlsm"
    schritt = "Kopieren"
    If DateiDa(tmp) Then fso.DeleteFile tmp, True
    fso.CopyFile neu, tmp, True
    If Len(webDatei) > 0 Then DateiLoeschen webDatei
    If groesse > 0 Then
        If fso.GetFile(tmp).Size <> groesse Then
            fso.DeleteFile tmp, True
            Protokoll "Starter " & vZiel & " unvollständig, nicht übernommen."
            Exit Sub
        End If
    End If
    If Len(pruef) > 0 Then
        If StrComp(DateiSha256(tmp), pruef, vbTextCompare) <> 0 Then
            fso.DeleteFile tmp, True
            Protokoll "Starter " & vZiel & ": Prüfsumme stimmt nicht, nicht übernommen."
            Exit Sub
        End If
    End If

    ' Einträge dieses Starters in die neue Mappe übernehmen
    schritt = "Einstellungen übernehmen"
    ereignisse = Application.EnableEvents
    Application.EnableEvents = False
    Set wbNeu = Workbooks.Open(tmp, UpdateLinks:=0)
    Application.EnableEvents = ereignisse
    StarterWerteUebertragen ThisWorkbook.Worksheets(BLATT), wbNeu.Worksheets(BLATT)
    wbNeu.Worksheets(BLATT).Range("A1").Value = StarterTitel(vZiel, WertOptional("Produkt"))
    wbNeu.Close True
    Set wbNeu = Nothing

    ' Diese Mappe freigeben (schreibgeschützt weiter offen) und ersetzen
    schritt = "Ersetzen"
    ThisWorkbook.ChangeFileAccess Mode:=xlReadOnly
    fso.DeleteFile ziel, True
    fso.MoveFile tmp, ziel
    Protokoll "Starter von " & STARTER_VERSION & " auf " & vZiel & " aktualisiert" & IIf(ausWeb, " (aus dem Web).", ".")
    Exit Sub

Fehler:
    Application.EnableEvents = True
    Protokoll "Starter-Update auf " & vZiel & " fehlgeschlagen (" & schritt & "): " & Err.Description
    On Error Resume Next
    If Not wbNeu Is Nothing Then wbNeu.Close False
End Sub

' Werte (Spalte B) aus dem bisherigen Blatt "Starter" in das neue übertragen.
' Bereich 1: je Eintrag mit gleichem Namen. Bereich 2: die ganze Liste.
Private Sub StarterWerteUebertragen(ByVal alt As Worksheet, ByVal neu As Worksheet)
    Dim b2Alt As Range, b2Neu As Range, z As Long, k As String, zNeu As Long

    Set b2Alt = alt.Columns(1).Find(What:=BEREICH2, LookIn:=xlValues, LookAt:=xlWhole)
    Set b2Neu = neu.Columns(1).Find(What:=BEREICH2, LookIn:=xlValues, LookAt:=xlWhole)
    If b2Alt Is Nothing Or b2Neu Is Nothing Then Err.Raise vbObjectError + 3, , "Bereich '" & BEREICH2 & "' fehlt im Blatt '" & BLATT & "'."

    ' Ab Zeile 4: Titel/Hinweis oben nicht vergleichen (Range.Find bricht bei Texten
    ' über 255 Zeichen mit Fehler 13 ab, daher eigener Vergleich je Zeile)
    For z = 4 To b2Alt.Row - 1
        k = ZellText(alt.Cells(z, 1))
        If Len(k) > 0 Then
            For zNeu = 4 To b2Neu.Row - 1
                If StrComp(ZellText(neu.Cells(zNeu, 1)), k, vbTextCompare) = 0 Then
                    neu.Cells(zNeu, 2).Value = alt.Cells(z, 2).Value
                    Exit For
                End If
            Next zNeu
        End If
    Next z

    ' Bereich 2: Liste des neuen Starters durch die bisherige ersetzen
    zNeu = b2Neu.Row + 1
    Do While Len(ZellText(neu.Cells(zNeu, 1))) > 0
        zNeu = zNeu + 1
    Loop
    If zNeu > b2Neu.Row + 1 Then neu.Range(neu.Cells(b2Neu.Row + 1, 1), neu.Cells(zNeu - 1, 3)).Delete xlShiftUp
    z = b2Alt.Row + 1
    zNeu = b2Neu.Row + 1
    Do While Len(ZellText(alt.Cells(z, 1))) > 0
        neu.Range(neu.Cells(zNeu, 1), neu.Cells(zNeu, 3)).Insert xlShiftDown
        alt.Range(alt.Cells(z, 1), alt.Cells(z, 3)).Copy neu.Cells(zNeu, 1)
        z = z + 1: zNeu = zNeu + 1
    Loop
End Sub

'------------------------------------------------------------------------------
' Schaltflächen im Blatt "Starter" (werden bei Bedarf angelegt)
'------------------------------------------------------------------------------
' Einmalig oder nach Änderungen ausführen (Alt+F8); läuft auch beim Öffnen mit Strg/Umschalt
Public Sub StarterEinrichten()
    ZeilenSicherstellen
    SchaltflaechenSicherstellen True
    TitelSetzen
    MsgBox "Starter eingerichtet: Schaltflächen angelegt, fehlende Zeilen ergänzt." & vbLf & "Bitte speichern.", vbInformation, "Starter " & STARTER_VERSION
End Sub

' Titel in A1 mit Version aus dem Code, z. B. "Starter 1.3.2 für TXT2E".
' Ändert nur bei Abweichung; war die Mappe vorher gespeichert, bleibt sie es
' (keine Speichern-Rückfrage beim Schließen nur wegen des Titels).
Private Sub TitelSetzen()
    Dim ws As Worksheet, t As String, warGespeichert As Boolean
    Set ws = ThisWorkbook.Worksheets(BLATT)
    t = StarterTitel(STARTER_VERSION, WertOptional("Produkt"))
    If ZellText(ws.Range("A1")) = t Then Exit Sub
    warGespeichert = ThisWorkbook.Saved
    ws.Range("A1").Value = t
    If warGespeichert Then ThisWorkbook.Saved = True
End Sub

Private Function StarterTitel(ByVal version As String, ByVal produkt As String) As String
    StarterTitel = "Starter " & version & IIf(Len(produkt) > 0, " für " & UCase$(produkt), "")
End Function

' Zeilen, die ältere Starter-Blätter noch nicht haben, in Bereich 1 ergänzen
' (direkt unter "Programmordner lokal"). Werte bleiben leer = Standard.
Private Sub ZeilenSicherstellen()
    Dim ws As Worksheet, b2 As Range, z As Long, zLokal As Long, zUrl As Long, hinweis As String
    Set ws = ThisWorkbook.Worksheets(BLATT)
    Set b2 = ws.Columns(1).Find(What:=BEREICH2, LookIn:=xlValues, LookAt:=xlWhole)
    If b2 Is Nothing Then Exit Sub
    hinweis = "Kanal des Kunden auf office-dev.de (Name oder vollständige Adresse, von Frank). Leer oder 'aus' = kein Internet-Update, " & _
              "nur Update-Ordner"
    For z = 4 To b2.Row - 1
        Select Case LCase$(ZellText(ws.Cells(z, 1)))
            Case "update-url": zUrl = z
            Case "programmordner lokal": zLokal = z
        End Select
    Next z
    If zUrl > 0 Then
        ' Hinweis bis 1.3.3 ("Leer = Standard ...") stimmt seit 1.4.0 nicht mehr
        If ZellText(ws.Cells(zUrl, 3)) <> hinweis Then ws.Cells(zUrl, 3).Value = hinweis
        Exit Sub
    End If
    If zLokal = 0 Then Exit Sub
    ws.Rows(zLokal + 1).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
    ws.Cells(zLokal + 1, 1).Value = "Update-URL"
    ws.Cells(zLokal + 1, 2).NumberFormat = "@"
    ws.Cells(zLokal + 1, 2).Value = ""
    ws.Cells(zLokal + 1, 3).Value = hinweis
End Sub

Private Sub SchaltflaechenSicherstellen(Optional ByVal neu As Boolean = False)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(BLATT)
    Schaltflaeche ws, "Starter_Starten", "Jetzt starten", "Starten", 0, neu
    Schaltflaeche ws, "Starter_Vorversion", "Vorversion starten", "VorversionStarten", 36, neu
End Sub

Private Sub Schaltflaeche(ByVal ws As Worksheet, ByVal shpName As String, ByVal beschriftung As String, _
                          ByVal makro As String, ByVal versatz As Single, ByVal neu As Boolean)
    Dim shp As Shape, i As Long
    For i = ws.Shapes.Count To 1 Step -1
        If ws.Shapes(i).Name = shpName Then
            If Not neu Then Exit Sub
            ws.Shapes(i).Delete
        End If
    Next i
    Set shp = ws.Shapes.AddShape(5, ws.Range("D5").Left + 8, ws.Range("D5").Top + versatz, 140, 28)    ' abgerundetes Rechteck
    With shp
        .Name = shpName
        .OnAction = makro
        .Fill.ForeColor.RGB = RGB(122, 74, 18)
        .Line.Visible = msoFalse
        .TextFrame2.TextRange.Text = beschriftung
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextFrame2.TextRange.ParagraphFormat.Alignment = 2
        .TextFrame2.VerticalAnchor = 3
    End With
End Sub

'------------------------------------------------------------------------------
' Für Frank: Versionsdatei für diesen Starter schreiben (Start.version.txt
' neben dieser Mappe). Ablauf: Starter-Mappe mit gedrückter Umschalttaste
' öffnen, Code importieren, speichern, Alt+F8 > StarterVersionsdateiSchreiben.
' Mappe und Versionsdatei dann in den Update-Ordner kopieren (Mappe als
' Start.xlsm).
'------------------------------------------------------------------------------
Public Sub StarterVersionsdateiSchreiben()
    Dim pfad As String
    ThisWorkbook.Save
    pfad = ThisWorkbook.Path & "\" & STARTER_NAME & ".version.txt"
    TextSchreiben pfad, "Version=" & STARTER_VERSION & vbCrLf & _
                        "Datei=" & STARTER_NAME & ".xlsm" & vbCrLf & _
                        "Groesse=" & FileLen(ThisWorkbook.FullName) & vbCrLf & _
                        "Stand=" & Format$(Now, "yyyy-mm-dd hh:nn")
    MsgBox "Versionsdatei geschrieben:" & vbLf & pfad & vbLf & vbLf & _
           "Diese Mappe als " & STARTER_NAME & ".xlsm zusammen mit der Versionsdatei in den Update-Ordner kopieren." & vbLf & _
           "Wird die Mappe danach noch einmal gespeichert, das Makro erneut ausführen (Größe ändert sich).", vbInformation, "Starter " & STARTER_VERSION
End Sub

Private Sub Abbruch(ByVal text As String)
    Err.Raise vbObjectError + 1, , text
End Sub

'------------------------------------------------------------------------------
' Versionsdatei lesen: Zeilen "Schlüssel=Wert", # = Kommentar.
' Rückgabe: Dictionary (Version, Datei, Groesse immer vorhanden) oder Nothing.
'------------------------------------------------------------------------------
Private Function VersionsdateiLesen(ByVal pfad As String) As Object
    Dim f As Integer, t As String
    If Not DateiDa(pfad) Then Exit Function
    f = FreeFile
    Open pfad For Input As #f
    If LOF(f) > 0 Then t = Input$(LOF(f), #f)
    Close #f
    Set VersionsdateiLesen = VersionsText(t)
End Function

' Text "Schlüssel=Wert" je Zeile, # = Kommentar. Version, Datei, Groesse,
' Sha256 und Signatur sind immer vorhanden (ggf. leer). Pruefsumme= aus
' Versionsdateien von 1.3.x (HMAC) wird ignoriert.
Private Function VersionsText(ByVal t As String) As Object
    Dim d As Object, zeile As Variant, z As String, p As Long
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1                                      ' TextCompare
    d("Version") = "": d("Datei") = "": d("Groesse") = "": d("Sha256") = "": d("Signatur") = ""
    t = Replace(t, ChrW$(&HFEFF), "")
    If Left$(t, 3) = "ï»¿" Then t = Mid$(t, 4)            ' UTF-8-BOM
    For Each zeile In Split(Replace(t, vbCr, ""), vbLf)
        z = Trim$(CStr(zeile))
        p = InStr(z, "=")
        If p > 1 And Left$(z, 1) <> "#" Then d(Trim$(Left$(z, p - 1))) = Trim$(Mid$(z, p + 1))
    Next zeile
    Set VersionsText = d
End Function

'------------------------------------------------------------------------------
' Version lesen: zuerst aus der geschlossenen Mappe (ExecuteExcel4Macro),
' sonst schreibgeschützt öffnen. Leer = unbekannt (ältere Mappe).
'------------------------------------------------------------------------------
Private Function VersionLesen(ByVal pfad As String) As String
    Dim ordner As String, datei As String, v As Variant, wb As Workbook, ereignisse As Boolean
    ordner = Left$(pfad, InStrRev(pfad, "\") - 1)
    datei = Mid$(pfad, InStrRev(pfad, "\") + 1)
    On Error Resume Next
    v = Application.ExecuteExcel4Macro("'" & ordner & "\[" & datei & "]Start'!R1C26")
    If Err.Number = 0 And Not IsError(v) Then
        If Len(CStr(v)) > 0 And CStr(v) <> "0" Then
            VersionLesen = CStr(v)
            Exit Function
        End If
    End If
    Err.Clear
    ' Rückfall
    ereignisse = Application.EnableEvents
    Application.EnableEvents = False
    Set wb = Workbooks.Open(pfad, UpdateLinks:=0, ReadOnly:=True)
    Application.EnableEvents = ereignisse
    If Not wb Is Nothing Then
        VersionLesen = Trim$(CStr(wb.Worksheets("Start").Range("Z1").Value))
        wb.Close False
    End If
End Function

Private Function VersionLesenOffen(ByVal wb As Workbook) As String
    On Error Resume Next
    VersionLesenOffen = Trim$(CStr(wb.Worksheets("Start").Range("Z1").Value))
End Function

' Neuerungen-Fenster der Programmmappe (Makro NeuerungenZeigen, ab PDF2E 1.64.0 /
' XL2E 1.56.0 / TXT2E 1.36.0). True = gezeigt. Fehlt das Makro (ältere Version)
' oder schlägt es fehl, False: dann kommt die bisherige Meldung. Ein Fehler
' hier bricht den Start nie ab, er steht nur im Starter.log.
Private Function NeuerungenAnzeigen(ByVal wb As Workbook, ByVal bisher As String, ByVal neu As String) As Boolean
    Dim erg As Variant
    On Error GoTo Fehler
    Application.StatusBar = False
    erg = Application.Run("'" & wb.Name & "'!NeuerungenZeigen", bisher, neu)
    If VarType(erg) = vbBoolean Then NeuerungenAnzeigen = erg
    If Not NeuerungenAnzeigen Then Protokoll "Neuerungen-Fenster nicht gezeigt (" & bisher & " -> " & neu & "), Meldung des Starters."
    Exit Function
Fehler:
    Protokoll "Neuerungen-Fenster nicht verfügbar (" & bisher & " -> " & neu & ", Fehler " & Err.Number & ": " & Err.Description & "), Meldung des Starters."
    NeuerungenAnzeigen = False
End Function

' > 0: a ist neuer, 0: gleich, < 0: b ist neuer. Leer gilt als ältester Stand.
Private Function VersionVergleich(ByVal a As String, ByVal b As String) As Long
    Dim ta() As String, tb() As String, i As Long, x As Long, y As Long
    If a = b Then Exit Function
    If Len(b) = 0 Then VersionVergleich = 1: Exit Function
    If Len(a) = 0 Then VersionVergleich = -1: Exit Function
    ta = Split(a, ".")
    tb = Split(b, ".")
    For i = 0 To 2
        x = 0: y = 0
        If i <= UBound(ta) Then x = CLng(Val(ta(i)))
        If i <= UBound(tb) Then y = CLng(Val(tb(i)))
        If x <> y Then VersionVergleich = Sgn(x - y): Exit Function
    Next i
End Function

'------------------------------------------------------------------------------
' Bereich 2 des Starters in das Blatt "Arbeitsplatz" der Programmmappe
' übernehmen (platzbezogene Werte, sie gehen bei einem Update der Mappe nicht
' verloren, weil der Starter sie bei jedem Start setzt). Nur abweichende Werte
' werden geschrieben, fehlende Einträge angehängt. Rückgabe: Anzahl Änderungen.
'------------------------------------------------------------------------------
Private Function EinstellungenAbgleichen(ByVal wb As Workbook) As Long
    Dim ws As Worksheet, wsE As Worksheet, start As Range, z As Long, k As String, v As String, c As Range, n As Long
    Set ws = ThisWorkbook.Worksheets(BLATT)
    Set wsE = ArbeitsplatzBlatt(wb)
    Set start = ws.Columns(1).Find(What:=BEREICH2, LookIn:=xlValues, LookAt:=xlWhole)
    If start Is Nothing Then Exit Function
    z = start.Row + 1
    Do While Len(ZellText(ws.Cells(z, 1))) > 0
        k = ZellText(ws.Cells(z, 1))
        v = ZellText(ws.Cells(z, 2))
        If InStr(1, k, "Pfad", vbTextCompare) > 0 Or InStr(1, k, "Ordner", vbTextCompare) > 0 Then v = PfadAbsolut(v)
        Set c = wsE.Columns(1).Find(What:=k, LookIn:=xlValues, LookAt:=xlWhole)
        If c Is Nothing Then
            Set c = wsE.Cells(wsE.Rows.Count, 1).End(xlUp).Offset(1, 0)
            c.Value = k
            c.Offset(0, 2).Value = "vom Starter angelegt"
        End If
        If CStr(c.Offset(0, 1).Value) <> v Then
            c.Offset(0, 1).NumberFormat = "@"
            c.Offset(0, 1).Value = v
            n = n + 1
        End If
        z = z + 1
    Loop
    EinstellungenAbgleichen = n
End Function

'------------------------------------------------------------------------------
' Web-Update (ab 1.3.0, Signatur mit Schlüsselpaar ab 1.4.0)
'
' Auf dem Webspace je Kanal (Ordner mit Zufallsnamen):
'   <Name>.version.txt   Version=, Datei= (z. B. PDF2E_1.40.0.bin), Groesse=,
'                        Sha256= (der Datei, hex),
'                        Signatur= (RSA-2048, PKCS#1 v1.5, SHA-256, hex) über
'                        "Starter-Signatur-1|<Name>|<Version>|<Groesse>|<Sha256>"
'   <Name>_<Version>.bin die Mappe (Endung .bin wegen Download-Filtern)
' Beides schreibt Veroeffentlichen.ps1 mit Franks privatem Schlüssel. Im
' Starter steht nur der öffentliche; wer den Webspace übernimmt, kann deshalb
' keine Mappe unterschieben.
'------------------------------------------------------------------------------
Private Function UpdateUrl() As String
    Dim u As String
    u = WertOptional("Update-URL")
    If Len(u) = 0 Or StrComp(u, "aus", vbTextCompare) = 0 Then Exit Function
    If InStr(1, u, "://") = 0 Then u = UPDATE_BASIS & u          ' nur Kanalname eingetragen
    ' www.office-dev.de leitet auf office-dev.de um; dieser Umleitung folgt
    ' MSXML2.XMLHTTP nicht (Status 0). Eingetragene www-Adresse daher umstellen.
    u = Replace(u, "://www.office-dev.de", "://office-dev.de", , , vbTextCompare)
    Do While Right$(u, 1) = "/"
        u = Left$(u, Len(u) - 1)
    Loop
    UpdateUrl = u
End Function

' Versionsdatei aus dem Web, nur mit gültiger Signatur. Nothing = nicht nutzbar
' (Grund in mWebFehler und im Protokoll).
Private Function WebVorgabe(ByVal name As String) As Object
    Dim b() As Byte, d As Object, st As Long
    mWebFehler = ""
    If Len(OEFFENTLICHER_SCHLUESSEL) = 0 Then
        mWebFehler = "im Starter ist kein öffentlicher Schlüssel eingetragen"
        Protokoll "Web: übersprungen, " & mWebFehler & "."
        Exit Function
    End If
    st = WebLaden(mUrl & "/" & name & ".version.txt", WEB_SEKUNDEN_VERSION, b)
    If st <> 200 Then
        If Len(mWebFehler) = 0 Then mWebFehler = "HTTP-Status " & st
        Protokoll "Web: " & name & ".version.txt nicht abrufbar (" & mWebFehler & ")."
        Exit Function
    End If
    Set d = VersionsText(StrConv(b, vbUnicode))
    If Len(d("Version")) = 0 Or Len(d("Datei")) = 0 Or Len(d("Sha256")) <> 64 Then
        mWebFehler = "Versionsdatei unvollständig oder im alten Format (ab Starter 1.4.0 mit Sha256 und Signatur neu veröffentlichen)"
    ElseIf Not SignaturOk(name, d) Then
        mWebFehler = "Signatur der Versionsdatei ungültig"
    End If
    If Len(mWebFehler) > 0 Then
        Protokoll "Web: " & name & ".version.txt abgelehnt (" & mWebFehler & ")."
        Exit Function
    End If
    Set WebVorgabe = d
End Function

' Mappe zur Web-Vorgabe bereitstellen. Rückgabe: Pfad der geprüften Mappe oder leer.
'  - liegt sie schon geprüft im Update-Ordner: diese
'  - sonst in den Update-Ordner laden (Temp-Name, prüfen, umbenennen) und dort
'    die Versionsdatei schreiben, damit die anderen Plätze von dort kopieren
'  - ohne Update-Ordner oder Schreibrechte: nach <lokalOrdner>\~<Name>_web.xlsm
Private Function WebDateiBereitstellen(ByVal name As String, ByVal d As Object, ByVal quelle As String, ByVal lokalOrdner As String) As String
    Dim basis As String, ziel As String, tmp As String, fso As Object
    On Error GoTo Fehler
    Set fso = CreateObject("Scripting.FileSystemObject")
    basis = name & "_" & d("Version") & ".xlsm"
    If Len(quelle) > 0 And OrdnerExistiert(quelle) Then
        ziel = quelle & "\" & basis
        If DateiDa(ziel) Then
            If StrComp(DateiSha256(ziel), d("Sha256"), vbTextCompare) = 0 Then
                NetzVersionsdateiSchreiben quelle, name, d, basis
                WebDateiBereitstellen = ziel
                Exit Function
            End If
            Protokoll "Web: " & ziel & " hat eine falsche Prüfsumme und wird neu geladen."
            DateiLoeschen ziel
        End If
        If OrdnerBeschreibbar(quelle) Then
            tmp = quelle & "\~" & basis & "." & Environ$("COMPUTERNAME") & ".tmp"
            If Not WebDateiLaden(d, tmp) Then Exit Function
            If DateiDa(ziel) Then
                DateiLoeschen tmp                   ' ein anderer Platz war schneller
            Else
                fso.MoveFile tmp, ziel
            End If
            NetzVersionsdateiSchreiben quelle, name, d, basis
            Protokoll "Web: " & name & " " & d("Version") & " in den Update-Ordner geladen."
            WebDateiBereitstellen = ziel
            Exit Function
        End If
        Protokoll "Web: keine Schreibrechte im Update-Ordner " & quelle & ", lade direkt auf diesen Platz."
    End If
    tmp = lokalOrdner & "\~" & name & "_web.xlsm"
    If WebDateiLaden(d, tmp) Then WebDateiBereitstellen = tmp
    Exit Function
Fehler:
    mWebFehler = Err.Description
    If Len(tmp) > 0 Then DateiLoeschen tmp
End Function

' Datei laut Versionsdatei laden, Größe und Prüfsumme prüfen, als ziel speichern
Private Function WebDateiLaden(ByVal d As Object, ByVal ziel As String) As Boolean
    Dim b() As Byte, st As Long, n As Long
    st = WebLaden(mUrl & "/" & d("Datei"), WEB_SEKUNDEN_DATEI, b)
    If st <> 200 Then
        If Len(mWebFehler) = 0 Then mWebFehler = "HTTP-Status " & st & " für " & d("Datei")
        Exit Function
    End If
    n = UBound(b) - LBound(b) + 1
    If Val(d("Groesse")) > 0 And n <> Val(d("Groesse")) Then
        mWebFehler = d("Datei") & " unvollständig (" & n & " statt " & d("Groesse") & " Byte)"
        Exit Function
    End If
    If StrComp(Sha256Hex(b), d("Sha256"), vbTextCompare) <> 0 Then
        mWebFehler = d("Datei") & ": Prüfsumme stimmt nicht"
        Exit Function
    End If
    BytesSchreiben ziel, b
    WebDateiLaden = True
End Function

' Versionsdatei im Update-Ordner wie im Web (Datei = lokaler Name), über Temp-Datei
Private Sub NetzVersionsdateiSchreiben(ByVal quelle As String, ByVal name As String, ByVal d As Object, ByVal basis As String)
    Dim pfad As String, tmp As String, alt As Object, fso As Object
    pfad = quelle & "\" & name & ".version.txt"
    Set alt = VersionsdateiLesen(pfad)
    If Not alt Is Nothing Then
        If alt("Version") = d("Version") And StrComp(alt("Datei"), basis, vbTextCompare) = 0 And alt("Sha256") = d("Sha256") Then Exit Sub
    End If
    On Error GoTo Fehler
    Set fso = CreateObject("Scripting.FileSystemObject")
    tmp = pfad & "." & Environ$("COMPUTERNAME") & ".tmp"
    TextSchreiben tmp, "# vom Starter aus dem Web übernommen" & vbCrLf & _
                       "Version=" & d("Version") & vbCrLf & _
                       "Datei=" & basis & vbCrLf & _
                       "Groesse=" & d("Groesse") & vbCrLf & _
                       "Sha256=" & d("Sha256") & vbCrLf & _
                       "Signatur=" & d("Signatur") & vbCrLf & _
                       "Stand=" & Format$(Now, "yyyy-mm-dd hh:nn")
    If DateiDa(pfad) Then fso.DeleteFile pfad, True
    fso.MoveFile tmp, pfad
    Exit Sub
Fehler:
    Protokoll "Versionsdatei im Update-Ordner nicht geschrieben: " & Err.Description
    DateiLoeschen tmp
End Sub

' HTTP-GET mit Zeitlimit. Rückgabe: HTTP-Status, 0 = keine Antwort (Grund in mWebFehler).
' Zuerst MSXML2.XMLHTTP (nutzt die Proxy-Einstellungen von Windows). Liefert es
' Status 0 ohne Zeitüberschreitung (typisch: Umleitung auf einen anderen
' Hostnamen, der es nicht folgt), einmal MSXML2.ServerXMLHTTP (WinHTTP, folgt
' Umleitungen). Eine Umleitung 301/302/303/307/308 wird selbst verfolgt (max. 3).
' Der Zusatz ?z=... verhindert, dass eine alte Datei aus dem Zwischenspeicher kommt.
Private Function WebLaden(ByVal url As String, ByVal sekunden As Double, ByRef daten() As Byte) As Long
    Dim st As Long, i As Long, ziel As String, ersterFehler As String
    For i = 1 To 3
        st = WebAbruf("MSXML2.XMLHTTP.6.0", url, sekunden, daten, ziel)
        If st = 0 And InStr(mWebFehler, "keine Antwort nach") = 0 Then
            ersterFehler = mWebFehler
            st = WebAbruf("MSXML2.ServerXMLHTTP.6.0", url, sekunden, daten, ziel)
            If st = 0 Then
                If Len(ersterFehler) > 0 And ersterFehler <> mWebFehler Then mWebFehler = ersterFehler & "; " & mWebFehler
            End If
        End If
        Select Case st
            Case 301, 302, 303, 307, 308
                If Len(ziel) = 0 Then Exit For
                Protokoll "Web: " & url & " leitet um auf " & ziel
                url = ziel
            Case Else
                Exit For
        End Select
    Next i
    If st = 0 And Len(mWebFehler) = 0 Then mWebFehler = "keine Antwort"
    If st = 0 Then mWebFehler = mWebFehler & " – Status 0 heißt: keine gültige Antwort vom Server " & _
                                "(Adresse falsch, Internet/Firewall/Proxy blockiert, Zertifikatsproblem oder Umleitung auf eine andere Adresse). Adresse: " & url
    WebLaden = st
End Function

Private Function WebAbruf(ByVal objekt As String, ByVal url As String, ByVal sekunden As Double, ByRef daten() As Byte, ByRef umleitung As String) As Long
    Dim x As Object, t0 As Double, t As Double
    On Error GoTo Fehler
    mWebFehler = ""
    umleitung = ""
    Set x = CreateObject(objekt)
    x.Open "GET", url & IIf(InStr(url, "?") > 0, "&", "?") & "z=" & Format$(Now, "yyyymmddhhnnss"), True
    x.setRequestHeader "Cache-Control", "no-cache"
    x.setRequestHeader "Pragma", "no-cache"
    x.send
    t0 = Timer
    Do While x.readyState <> 4
        DoEvents
        Sleep 20
        t = Timer
        If t < t0 Then t = t + 86400                     ' Mitternacht
        If t - t0 > sekunden Then
            x.abort
            mWebFehler = "keine Antwort nach " & sekunden & " s"
            Exit Function
        End If
    Loop
    WebAbruf = x.Status
    Select Case x.Status
        Case 200
            daten = x.responseBody
        Case 301, 302, 303, 307, 308
            On Error Resume Next
            umleitung = x.getResponseHeader("Location")
            umleitung = Split(umleitung, "?")(0)
    End Select
    Exit Function
Fehler:
    mWebFehler = "Fehler " & Err.Number & " (" & Replace(objekt, "MSXML2.", "") & "): " & Trim$(Replace(Err.Description, vbCrLf, " "))
    WebAbruf = 0
End Function

Private Function OrdnerBeschreibbar(ByVal ordner As String) As Boolean
    Dim pfad As String, f As Integer
    pfad = ordner & "\~schreibtest_" & Environ$("COMPUTERNAME") & ".tmp"
    On Error GoTo Fehler
    f = FreeFile
    Open pfad For Output As #f
    Print #f, "x"
    Close #f
    Kill pfad
    OrdnerBeschreibbar = True
    Exit Function
Fehler:
    On Error Resume Next
    Close #f
End Function

'------------------------------------------------------------------------------
' Prüfsumme (SHA-256) und Signaturprüfung (RSA) über bcrypt.dll
' (Windows-Bordmittel, ab Windows 7)
'------------------------------------------------------------------------------
' Signatur der Versionsdatei prüfen. name = PDF2E, XL2E, TXT2E oder Start.
Private Function SignaturOk(ByVal name As String, ByVal d As Object) As Boolean
    Dim t As String, b() As Byte, signatur() As Byte, schluessel() As Byte, hash() As Byte, rc As Long, algRsa As String, blobTyp As String, algHash As String
#If VBA7 Then
    Dim hAlg As LongPtr, hKey As LongPtr, padding As LongPtr
#Else
    Dim hAlg As Long, hKey As Long, padding As Long
#End If
    If Len(OEFFENTLICHER_SCHLUESSEL) = 0 Then
        mWebFehler = "im Starter ist kein öffentlicher Schlüssel eingetragen"
        Exit Function
    End If
    If Len(d("Signatur")) < 128 Or Len(d("Sha256")) <> 64 Then Exit Function
    t = SIGNATUR_PRAEFIX & UCase$(name) & "|" & d("Version") & "|" & d("Groesse") & "|" & LCase$(d("Sha256"))
    On Error GoTo Fehler
    b = StrConv(t, vbFromUnicode)
    hash = Sha256Bytes(b)
    signatur = HexBytes(d("Signatur"))
    schluessel = HexBytes(OEFFENTLICHER_SCHLUESSEL)
    algRsa = "RSA": blobTyp = "RSAPUBLICBLOB": algHash = "SHA256"
    rc = BCryptOpenAlgorithmProvider(hAlg, StrPtr(algRsa), 0, 0)
    If rc <> 0 Then GoTo Ende
    rc = BCryptImportKeyPair(hAlg, 0, StrPtr(blobTyp), hKey, VarPtr(schluessel(0)), UBound(schluessel) + 1, 0)
    If rc <> 0 Then GoTo Ende
    padding = StrPtr(algHash)                  ' BCRYPT_PKCS1_PADDING_INFO { LPCWSTR pszAlgId }
    rc = BCryptVerifySignature(hKey, VarPtr(padding), VarPtr(hash(0)), 32, VarPtr(signatur(0)), UBound(signatur) + 1, BCRYPT_PAD_PKCS1)
    SignaturOk = (rc = 0)
Ende:
    If rc <> 0 And Not SignaturOk Then Protokoll "Signaturprüfung " & name & " " & d("Version") & ": abgelehnt (bcrypt " & Hex$(rc) & ")."
    If hKey <> 0 Then BCryptDestroyKey hKey
    If hAlg <> 0 Then BCryptCloseAlgorithmProvider hAlg, 0
    Exit Function
Fehler:
    Protokoll "Signaturprüfung " & name & ": Fehler " & Err.Number & " " & Err.Description
    Resume Ende
End Function

Private Function DateiSha256(ByVal pfad As String) As String
    Dim f As Integer, b() As Byte, n As Long
    f = FreeFile
    Open pfad For Binary Access Read Shared As #f
    n = LOF(f)
    If n > 0 Then
        ReDim b(0 To n - 1)
        Get #f, 1, b
    End If
    Close #f
    DateiSha256 = Sha256Hex(b)                             ' leere Datei: b ohne Elemente
End Function

' SHA-256 als Hex-Text (klein)
Private Function Sha256Hex(ByRef daten() As Byte) As String
    Dim h() As Byte, i As Long, s As String
    h = Sha256Bytes(daten)
    For i = 0 To 31
        s = s & Right$("0" & LCase$(Hex$(h(i))), 2)
    Next i
    Sha256Hex = s
End Function

Private Function Sha256Bytes(ByRef daten() As Byte) As Byte()
    Dim aus() As Byte, n As Long, rc As Long, alg As String
#If VBA7 Then
    Dim hAlg As LongPtr, hHash As LongPtr
#Else
    Dim hAlg As Long, hHash As Long
#End If
    ReDim aus(0 To 31)
    alg = "SHA256"
    On Error Resume Next
    n = UBound(daten) - LBound(daten) + 1
    If Err.Number <> 0 Then n = 0
    On Error GoTo 0
    rc = BCryptOpenAlgorithmProvider(hAlg, StrPtr(alg), 0, 0)
    If rc <> 0 Then Err.Raise vbObjectError + 20, , "Prüfsumme: SHA256 nicht verfügbar (bcrypt " & Hex$(rc) & ")."
    rc = BCryptCreateHash(hAlg, hHash, 0, 0, 0, 0, 0)
    If rc = 0 And n > 0 Then rc = BCryptHashData(hHash, VarPtr(daten(LBound(daten))), n, 0)
    If rc = 0 Then rc = BCryptFinishHash(hHash, VarPtr(aus(0)), 32, 0)
    If hHash <> 0 Then BCryptDestroyHash hHash
    BCryptCloseAlgorithmProvider hAlg, 0
    If rc <> 0 Then Err.Raise vbObjectError + 21, , "Prüfsumme konnte nicht berechnet werden (bcrypt " & Hex$(rc) & ")."
    Sha256Bytes = aus
End Function

Private Function HexBytes(ByVal h As String) As Byte()
    Dim b() As Byte, i As Long
    ReDim b(0 To Len(h) \ 2 - 1)
    For i = 0 To UBound(b)
        b(i) = CByte("&H" & Mid$(h, i * 2 + 1, 2))
    Next i
    HexBytes = b
End Function

Private Sub BytesSchreiben(ByVal pfad As String, ByRef b() As Byte)
    Dim f As Integer
    If DateiDa(pfad) Then Kill pfad
    f = FreeFile
    Open pfad For Binary Access Write As #f
    Put #f, 1, b
    Close #f
End Sub

'------------------------------------------------------------------------------
' Hilfen
'------------------------------------------------------------------------------
Private Function ArbeitsplatzBlatt(ByVal wb As Workbook) As Worksheet
    On Error Resume Next
    Set ArbeitsplatzBlatt = wb.Worksheets("Arbeitsplatz")
    On Error GoTo 0
    If Not ArbeitsplatzBlatt Is Nothing Then Exit Function
    Set ArbeitsplatzBlatt = wb.Worksheets.Add(After:=wb.Worksheets("Einstellungen"))
    With ArbeitsplatzBlatt
        .Name = "Arbeitsplatz"
        .Range("A1:C1").Value = Array("Einstellung", "Wert", "Hinweis")
        .Range("A1:C1").Font.Bold = True
        .Columns(1).ColumnWidth = 22
        .Columns(2).ColumnWidth = 60
        .Columns(3).ColumnWidth = 60
    End With
End Function

' Wie Wert, aber leer statt Fehler, wenn der Eintrag fehlt
Private Function WertOptional(ByVal schluessel As String) As String
    Dim z As Long, ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(BLATT)
    For z = 4 To ws.UsedRange.Row + ws.UsedRange.Rows.Count
        If StrComp(ZellText(ws.Cells(z, 1)), schluessel, vbTextCompare) = 0 Then
            WertOptional = ZellText(ws.Cells(z, 2))
            Exit Function
        End If
    Next z
End Function

Private Function Wert(ByVal schluessel As String) As String
    Dim c As Range
    Set c = ThisWorkbook.Worksheets(BLATT).Columns(1).Find(What:=schluessel, LookIn:=xlValues, LookAt:=xlWhole)
    If c Is Nothing Then Err.Raise vbObjectError + 2, , "Eintrag '" & schluessel & "' fehlt im Blatt '" & BLATT & "'."
    Wert = ZellText(c.Offset(0, 1))
End Function

'------------------------------------------------------------------------------
' Relativen Pfad auf den Ordner der Starter-Mappe beziehen. Absolut ist ein
' Pfad mit Laufwerk (C:\...) oder UNC (\\SERVER\...); leer bleibt leer.
' . und .. werden aufgelöst.
'------------------------------------------------------------------------------
Private Function PfadAbsolut(ByVal pfad As String) As String
    pfad = Gesaeubert(pfad)
    If Len(pfad) = 0 Or Left$(pfad, 2) = "\\" Or Mid$(pfad, 2, 1) = ":" Then
        PfadAbsolut = pfad
        Exit Function
    End If
    ' Laufwerk oder Server mitten im Text (z. B. "Platz\ C:\Daten\..." nach einem
    ' unsichtbaren Zeichen am Anfang): nie zu "<Starter-Ordner>\..." machen
    If InStr(pfad, ":") > 0 Or InStr(pfad, "\\") > 0 Then
        Abbruch "Ungültiger Pfad im Blatt '" & BLATT & "':" & vbLf & pfad & vbLf & vbLf & _
                "Ein Laufwerk (C:) oder ein Server (\\SERVER) darf nur ganz am Anfang stehen. " & _
                "Bitte die Zelle leeren und den Pfad neu eintippen (beim Kopieren kommen manchmal unsichtbare Zeichen mit)."
    End If
    If Left$(pfad, 1) = "\" Then pfad = Mid$(pfad, 2)          ' "\Daten" wie "Daten" behandeln
    PfadAbsolut = CreateObject("Scripting.FileSystemObject").GetAbsolutePathName(ThisWorkbook.Path & "\" & pfad)
End Function

Private Function OhneBackslash(ByVal s As String) As String
    s = Gesaeubert(s)
    Do While Len(s) > 3 And Right$(s, 1) = "\"
        s = Left$(s, Len(s) - 1)
    Loop
    OhneBackslash = s
End Function

Private Function MappeOffen(ByVal mappenName As String) As Boolean
    Dim wb As Workbook
    On Error Resume Next
    Set wb = Workbooks(mappenName)
    MappeOffen = Not wb Is Nothing
End Function

Private Function OrdnerExistiert(ByVal ordner As String) As Boolean
    If Len(ordner) = 0 Then Exit Function
    On Error Resume Next
    OrdnerExistiert = CreateObject("Scripting.FileSystemObject").FolderExists(ordner)
End Function

' Legt auch fehlende übergeordnete Ordner an
Private Sub OrdnerAnlegen(ByVal ordner As String)
    Dim fso As Object, eltern As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(ordner) Then Exit Sub
    eltern = fso.GetParentFolderName(ordner)
    If Len(eltern) > 0 And Not fso.FolderExists(eltern) Then OrdnerAnlegen eltern
    fso.CreateFolder ordner
End Sub

' Datei vorhanden? Ohne Laufzeitfehler bei nicht erreichbarem Laufwerk
' Zellinhalt als Text; Fehlerwerte (#NV usw.) ergeben "" statt Fehler 13
Private Function ZellText(ByVal c As Range) As String
    If IsError(c.Value) Then Exit Function
    ZellText = Gesaeubert(CStr(c.Value))
End Function

' Eintrag säubern: Tabulator, Zeilenumbruch und geschütztes Leerzeichen werden
' zu Leerzeichen, unsichtbare Zeichen (Nullbreite, Richtungsmarken, BOM)
' entfallen, außen Leerzeichen und Anführungszeichen ("...", „...“) weg.
' Solche Zeichen kommen beim Kopieren aus Mails, PDFs oder dem Explorer mit.
Private Function Gesaeubert(ByVal s As String) As String
    Dim alt As String
    s = Replace(s, vbTab, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, ChrW$(160), " ")
    s = Replace(s, ChrW$(&H202F), " ")
    s = Replace(s, ChrW$(&H2007), " ")
    s = Replace(s, ChrW$(&H200B), "")
    s = Replace(s, ChrW$(&H200C), "")
    s = Replace(s, ChrW$(&H200D), "")
    s = Replace(s, ChrW$(&H200E), "")
    s = Replace(s, ChrW$(&H200F), "")
    s = Replace(s, ChrW$(&H202A), "")
    s = Replace(s, ChrW$(&H202C), "")
    s = Replace(s, ChrW$(&HFEFF), "")
    Do
        alt = s
        s = Trim$(s)
        If Len(s) >= 2 Then
            If InStr(1, """" & ChrW$(&H201E) & ChrW$(&H201C) & ChrW$(&H201D) & "'", Left$(s, 1)) > 0 And _
               InStr(1, """" & ChrW$(&H201C) & ChrW$(&H201D) & "'", Right$(s, 1)) > 0 Then s = Mid$(s, 2, Len(s) - 2)
        End If
    Loop Until s = alt
    Gesaeubert = s
End Function

Private Function DateiDa(ByVal pfad As String) As Boolean
    If Len(pfad) = 0 Then Exit Function
    On Error Resume Next
    DateiDa = CreateObject("Scripting.FileSystemObject").FileExists(pfad)
End Function

Private Sub DateiLoeschen(ByVal pfad As String)
    On Error Resume Next
    If DateiDa(pfad) Then CreateObject("Scripting.FileSystemObject").DeleteFile pfad, True
End Sub

Private Sub TextSchreiben(ByVal pfad As String, ByVal text As String)
    Dim f As Integer
    On Error Resume Next
    f = FreeFile
    Open pfad For Output As #f
    Print #f, text
    Close #f
End Sub

' Eine Zeile in Starter.log im lokalen Programmordner (Fehler werden ignoriert)
Private Sub Protokoll(ByVal text As String)
    Dim f As Integer
    If Len(mLokal) = 0 Or Not OrdnerExistiert(mLokal) Then Exit Sub
    On Error Resume Next
    f = FreeFile
    Open mLokal & "\" & PROTOKOLL_DATEI For Append As #f
    Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbTab & Environ$("COMPUTERNAME") & vbTab & Environ$("USERNAME") & vbTab & _
              "Starter " & STARTER_VERSION & vbTab & text
    Close #f
End Sub

Private Function FehlerHinweis(ByVal nr As Long) As String
    Select Case nr
        Case 52, 68: FehlerHinweis = vbLf & "(Fehler " & nr & ": Laufwerk bzw. Netzwerkfreigabe nicht erreichbar oder Pfad ungültig)"
        Case 53: FehlerHinweis = vbLf & "(Fehler 53: Datei nicht gefunden)"
        Case 70, 75: FehlerHinweis = vbLf & "(Fehler " & nr & ": Zugriff verweigert, Datei geöffnet oder schreibgeschützt)"
        Case 76: FehlerHinweis = vbLf & "(Fehler 76: ein Ordner im Pfad fehlt oder ist nicht erreichbar)"
    End Select
End Function
