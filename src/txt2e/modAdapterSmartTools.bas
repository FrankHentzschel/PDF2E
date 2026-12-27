Attribute VB_Name = "modAdapterSmartTools"
'==============================================================================
' Adapter für die SmartTools E-Rechnung VBA-Bibliothek (Profil EN16931)
'
' Voraussetzungen:
'   - Bibliothek installiert, Lizenzdatei "Lizenz ... xl-e-rechnung-vba.txt" in
'     %APPDATA%\SmartTools\Excel E-Rechnung VBA
'   - VBA-Editor > Extras > Verweise: "SmartTools E-Rechnung-Bibliothek" angehakt
'
' Grundlage: Musterlösung "SmartTools E-Rechnung.xlsm" (modZUGFeRD, modLizenzCheck)
' und die Online-Dokumentation (Objekt-Katalog). Die Klassen, deren Namen nur aus
' dem Namensschema abgeleitet sind, stehen gesammelt unten in "Neu...". Meldet der
' VBA-Editor dort "Benutzerdefinierter Typ nicht definiert", im Objektkatalog (F2)
' nach dem Objekt suchen und den Namen dort anpassen.
'
' Codes (Einheit, Kennungsschema, Textqualifizierung, USt-Kategorie) werden als
' Zahlen übergeben. Die Werte stammen aus Codelisten.xlsx der Bibliothek.
'==============================================================================
Option Explicit

Private Const LIZENZ_ORDNER As String = "SmartTools\Excel E-Rechnung VBA"

' Codelisten.xlsx: IdentifierCode, TextSubjectQualifierCode
Private Const ID_GLN As Long = 86             ' 0088 EAN Location Code (GLN)
Private Const ID_GTIN As Long = 156           ' 0160 Global Trade Item Number (GTIN)
Private Const TEXT_AAK As Long = 9            ' AAK Preiskonditionen
Private Const TEXT_REG As Long = 378          ' REG Regulatory information (Registerangaben)
Private Const WAEHRUNG_EUR As Long = 48
Private Const BEFREIUNG_EU_IC As Long = 57        ' VatExemptionReasonCode: Intra-community supply

Private Const REWE_AAK_STANDARD As String = _
    "Bezüglich der Entgeltminderungen verweisen wir auf die aktuellen Zahlungs- und Konditionsvereinbarungen"

Private mCore As SmartTools_Invoicing_CoreSettings

Public Sub SmartToolsEinbetten(ByVal zielPdf As String)
    Dim inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice
    Dim verstoesse() As SmartTools_Invoicing_RuleViolation
    Dim profil As String, i As Long

    profil = UCase$(EinstellungOderLeer("Profil"))
    If Len(profil) = 0 Then profil = "EN16931"
    If profil <> "EN16931" Then
        Err.Raise vbObjectError + 101, , "Profil '" & profil & "' wird noch nicht unterstützt. Bitte in den Einstellungen 'Profil' = EN16931 eintragen."
    End If

    LizenzPruefen
    Set inv = New SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice

    KopfSetzen inv
    If IstSelbstGutschrift() Then
        ' Gutschrift nach § 14 Abs. 2 Satz 2 UStG (389): Leistender ist der Empfänger
        ' der Gutschrift (Verkäufer), die Brauerei rechnet als Käuferin ab
        VerkaeuferEmpfaengerSetzen inv
        KaeuferBrauereiSetzen inv
    Else
        VerkaeuferSetzen inv
        KaeuferSetzen inv
    End If
    LieferungSetzen inv
    ZeitraumSetzen inv
    ZahlungSetzen inv
    PositionenUndSummenSetzen inv
    If Not IstSelbstGutschrift() Then RegisterangabenSetzen inv    ' Registerangaben gehören zum Verkäufer
    LieferscheineSetzen inv
    If EmpfaengerVorgabe() = "REWE" Then
        ReweVorgabenSetzen inv
    Else
        EntgeltHinweisSetzen inv
    End If
    If EmpfaengerVorgabe() = "G5" Then
        G5KennungenSetzen inv
    ElseIf Len(LeitwegId()) > 0 Then
        inv.BuyerReference = LeitwegId()                                ' BT-10 Leitweg-ID (öffentliche Auftraggeber)
    End If

    verstoesse = inv.Validate()
    If UBound(verstoesse) >= 0 Then
        For i = LBound(verstoesse) To UBound(verstoesse)
            Protokoll "Fehler", "E-Rechnung " & verstoesse(i).ID & ": " & verstoesse(i).Description & _
                                IIf(Len(verstoesse(i).Location) > 0, " (" & verstoesse(i).Location & ")", "")
        Next i
        If UCase$(EinstellungOderLeer("Prüfbericht anzeigen")) <> "NEIN" Then inv.ShowValidationReport
        Err.Raise vbObjectError + 102, , (UBound(verstoesse) - LBound(verstoesse) + 1) & _
            " Regelverletzung(en) laut Smart-Tools-Prüfung, siehe Blatt 'Protokoll'. Es wurde keine Datei erzeugt."
    End If

    inv.Save zielPdf        ' bettet factur-x.xml in die PDF-Kopie ein (PDF/A-3)
    Protokoll "Info", "Smart Tools: Profil EN16931, Prüfung ohne Fehler"
    Set inv = Nothing               ' Datei-Handle von Smart Tools freigeben, bevor die Datei nachbearbeitet wird
    PdfANachbearbeiten zielPdf      ' CMYK/Überdrucken aus dem Quell-PDF PDF/A-konform machen (modPdfA)
End Sub

'------------------------------------------------------------------------------
' Lizenz (nach modLizenzCheck der Musterlösung)
'------------------------------------------------------------------------------
' Für modEinrichtung (Aufruf über Application.Run): leer = Lizenz gültig, sonst Grund
Public Function SmartToolsEinrichtung() As String
    On Error GoTo Fehler
    LizenzPruefen
    Exit Function
Fehler:
    SmartToolsEinrichtung = Err.Description
End Function

Private Sub LizenzPruefen()
    Dim ordner As String, schluessel As String, grund As String

    If mCore Is Nothing Then
        ordner = Environ$("AppData") & "\" & LIZENZ_ORDNER
        If Not OrdnerVorhanden(ordner) Then
            Err.Raise vbObjectError + 103, , "Der Smart-Tools-Ordner mit der Lizenzdatei fehlt auf diesem Rechner/Benutzer: " & ordner & vbLf & _
                "Bitte den Ordner anlegen und die Lizenzdatei (Lizenz xl-e-rechnung-vba.txt) hineinkopieren."
        End If
        Set mCore = New SmartTools_Invoicing_CoreSettings
        mCore.Init ordner
        schluessel = LizenzSchluessel(ordner)
        If Len(schluessel) = 0 Then
            Set mCore = Nothing
            Err.Raise vbObjectError + 103, , "Smart-Tools-Lizenzdatei nicht gefunden. Erwartet: " & ordner & _
                "\Lizenz xl-e-rechnung-vba.txt (oder 'Lizenz <Nr> xl-e-rechnung-vba.txt')."
        End If
        mCore.LicenseControl.LicenseKey = schluessel
    End If

    Select Case mCore.LicenseControl.LicenseStatus
        Case LicenseStatus.LicenseStatus_Valid: Exit Sub
        Case LicenseStatus.LicenseStatus_Blocked: grund = "blockiert"
        Case LicenseStatus.LicenseStatus_Deactivated: grund = "deaktiviert"
        Case LicenseStatus.LicenseStatus_Exhausted: grund = "aufgebraucht"
        Case LicenseStatus.LicenseStatus_Expired: grund = "abgelaufen"
        Case LicenseStatus.LicenseStatus_Invalid: grund = "ungültig"
        Case Else: grund = "aus unbekannten Gründen nicht gültig"
    End Select
    Set mCore = Nothing
    Err.Raise vbObjectError + 104, , "Die Smart-Tools-Lizenz ist " & grund & "."
End Sub

Private Function LizenzSchluessel(ByVal ordner As String) As String
    Dim datei As String, st As Object, bom() As Byte, s As String

    datei = Dir$(ordner & "\Lizenz*xl-e-rechnung-vba.txt")
    If Len(datei) = 0 Then Exit Function

    Set st = CreateObject("ADODB.Stream")
    st.Type = 1                         ' binär, um die Kodierung zu erkennen
    st.Open
    st.LoadFromFile ordner & "\" & datei
    bom = st.Read(2)
    st.Position = 0
    st.Type = 2                         ' Text
    If bom(0) = &HFF And bom(1) = &HFE Then st.Charset = "Unicode" Else st.Charset = "UTF-8"
    s = st.ReadText(-1)
    st.Close
    LizenzSchluessel = Replace(Replace(s, vbCr, ""), vbLf, "")
End Function

'------------------------------------------------------------------------------
' Rechnungsdaten
'------------------------------------------------------------------------------
Private Sub KopfSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    If UCase$(Feld("f_Waehrung").Value) <> "EUR" Then
        Err.Raise vbObjectError + 105, , "Währung '" & Feld("f_Waehrung").Value & "' wird nicht unterstützt (nur EUR)."
    End If
    inv.TypeCode = CLng(Feld("f_RechArt").Value)                ' BT-3, 380 Handelsrechnung
    inv.ID = CStr(Feld("f_RechNr").Value)                       ' BT-1
    inv.IssueDate = Feld("f_RechDatum").Value                   ' BT-2
    inv.CurrencyCode = WAEHRUNG_EUR                             ' BT-5
    If NameVorhanden("f_BestellNr") Then
        If Len(CStr(Feld("f_BestellNr").Value)) > 0 Then inv.BuyerOrderId = CStr(Feld("f_BestellNr").Value)   ' BT-13
    End If
End Sub

Private Sub VerkaeuferSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    Dim gln As String, g5 As SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_GlobalIdentifier
    With inv.Seller
        .name = Stamm("Name")                                   ' BT-27
        .PostalAddress.AddressLine1 = Stamm("Straße")           ' BT-35
        .PostalAddress.PostCode = Stamm("PLZ")                  ' BT-38
        .PostalAddress.City = Stamm("Ort")                      ' BT-37
        .PostalAddress.CountryCode = LandCode(Stamm("Land"))    ' BT-40
        .VatId = UStIdBereinigt(Stamm("USt-IdNr"))              ' BT-31
        If Len(Stamm("Steuernummer")) > 0 Then .TaxRegistrationId = Stamm("Steuernummer")   ' BT-32
        If Len(Stamm("Registernummer")) > 0 Then .LegalId.Value = Stamm("Registernummer")   ' BT-30
        If Len(Stamm("E-Mail")) > 0 Then
            .ElectronicAddress.Value = Stamm("E-Mail")          ' BT-34
            .ElectronicAddress.SchemeCode = ElectronicAddressCode_EM
        End If
        If Len(Stamm("Kontakt Name")) > 0 Then .Contact.name = Stamm("Kontakt Name")        ' BT-41
        If Len(Stamm("Telefon")) > 0 Then .Contact.TelephoneNumber = Stamm("Telefon")       ' BT-42
        If Len(Stamm("E-Mail")) > 0 Then .Contact.EmailAddress = Stamm("E-Mail")            ' BT-43
        ' G5-Lieferantennummer (BT-29 ohne Schema, ram:ID) muss VOR der GLN
        ' (ram:GlobalID) angelegt werden: Smart Tools schreibt die Kennungen in
        ' der Reihenfolge von AddId, das CII-Schema verlangt ID vor GlobalID.
        If EmpfaengerVorgabe() = "G5" Then
            Set g5 = New SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_GlobalIdentifier
            g5.Value = Replace(Trim$(EinstellungOderLeer("G5 Lieferantennummer")), " ", "")
            .AddId g5                                           ' BT-29, ohne Schema
        End If
        gln = StammOderLeer("GLN")
        If Len(gln) > 0 Then .AddId NeueKennung(gln, ID_GLN)    ' BT-29, Schema 0088
    End With
End Sub

Private Sub KaeuferSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    With inv.Buyer
        .name = CStr(Feld("f_KName").Value)                     ' BT-44
        .PostalAddress.AddressLine1 = CStr(Feld("f_KStrasse").Value)   ' BT-50
        If Len(EmpfaengerZusatz()) > 0 Then AdresszusatzSetzen .PostalAddress, EmpfaengerZusatz()   ' BT-51
        .PostalAddress.PostCode = CStr(Feld("f_KPLZ").Value)    ' BT-53
        .PostalAddress.City = CStr(Feld("f_KOrt").Value)        ' BT-52
        .PostalAddress.CountryCode = LandCode(CStr(Feld("f_KLand").Value))   ' BT-55
        If EmpfaengerVorgabe() = "G5" And Len(Feld("f_KundenNr").Value) > 0 Then
            ' G5-Guideline: BuyerTradeParty/ram:ID = Debitorennummer (Pflicht). Das
            ' Profil EN16931 kennt nur eine Käuferkennung (BT-46 0..1, Smart Tools:
            ' Buyer.Id, kein AddId), daher hat die Kundennummer Vorrang vor der GLN.
            .ID.Value = CStr(Feld("f_KundenNr").Value)
            If Len(Feld("f_KGLN").Value) > 0 Then Protokoll "Info", "G5: Käuferkennung = Debitorennummer " & _
                Feld("f_KundenNr").Value & " (ram:ID). Die Käufer-GLN " & Feld("f_KGLN").Value & _
                " wird nicht übergeben, weil das Profil EN16931 nur eine Käuferkennung erlaubt."
        ElseIf Len(Feld("f_KGLN").Value) > 0 Then               ' BT-46: GLN mit Schema 0088
            .ID.Value = GlnBereinigt(Feld("f_KGLN").Value)
            .ID.SchemeCode = ID_GLN
        ElseIf Len(Feld("f_KundenNr").Value) > 0 Then           ' sonst Kundennummer ohne Schema
            .ID.Value = CStr(Feld("f_KundenNr").Value)
        End If
        If Len(Feld("f_KUstId").Value) > 0 Then .VatId = UStIdBereinigt(Feld("f_KUstId").Value)   ' BT-48
        If Len(Feld("f_KEmail").Value) > 0 Then
            .ElectronicAddress.Value = CStr(Feld("f_KEmail").Value)   ' BT-49
            .ElectronicAddress.SchemeCode = ElectronicAddressCode_EM
        End If
    End With
End Sub

' Gutschrift (389): Verkäufer = Empfänger der Gutschrift (Händler) aus dem Blatt "Rechnung"
' und dem Blatt "Empfaenger" (USt-IdNr. BT-31 oder Steuernummer BT-32, E-Mail BT-34)
Private Sub VerkaeuferEmpfaengerSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    Dim ust As String, stnr As String, kd As String, gln As String, kennung As SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_GlobalIdentifier
    ust = UStIdBereinigt(Feld("f_KUstId").Value)
    stnr = EmpfaengerStNr()
    With inv.Seller
        .name = CStr(Feld("f_KName").Value)                     ' BT-27
        .PostalAddress.AddressLine1 = CStr(Feld("f_KStrasse").Value)   ' BT-35
        If Len(EmpfaengerZusatz()) > 0 Then AdresszusatzSetzen .PostalAddress, EmpfaengerZusatz()   ' BT-36
        .PostalAddress.PostCode = CStr(Feld("f_KPLZ").Value)    ' BT-38
        .PostalAddress.City = CStr(Feld("f_KOrt").Value)        ' BT-37
        .PostalAddress.CountryCode = LandCode(CStr(Feld("f_KLand").Value))   ' BT-40
        If Len(ust) > 0 Then .VatId = ust                       ' BT-31
        If Len(stnr) > 0 Then .TaxRegistrationId = stnr         ' BT-32
        ' BR-CO-26: Der Verkäufer braucht BT-29, BT-30 oder BT-31; die Steuernummer (BT-32)
        ' zählt nicht. BT-29 = Kundennummer des Händlers bei der Brauerei (ohne Schema, so
        ' kennt die Käuferin ihren Lieferanten), danach ggf. seine GLN (ID vor GlobalID, ab 1.56.3 / 1.48.3 / 1.28.5)
        kd = Trim$(CStr(Feld("f_KundenNr").Value))
        If Len(kd) > 0 Then
            Set kennung = New SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_GlobalIdentifier
            kennung.Value = kd
            .AddId kennung                                      ' BT-29, ohne Schema (wie G5)
        End If
        gln = GlnBereinigt(Feld("f_KGLN").Value)
        If Len(gln) > 0 Then .AddId NeueKennung(gln, ID_GLN)  ' BT-29, Schema 0088
        If Len(Feld("f_KEmail").Value) > 0 Then
            .ElectronicAddress.Value = ErsteAdresse(CStr(Feld("f_KEmail").Value))   ' BT-34
            .ElectronicAddress.SchemeCode = ElectronicAddressCode_EM
        End If
    End With
End Sub

' Gutschrift (389): Käufer = Brauerei aus dem Blatt "Brauerei"
Private Sub KaeuferBrauereiSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    Dim gln As String
    With inv.Buyer
        .name = Stamm("Name")                                   ' BT-44
        .PostalAddress.AddressLine1 = Stamm("Straße")           ' BT-50
        .PostalAddress.PostCode = Stamm("PLZ")                  ' BT-53
        .PostalAddress.City = Stamm("Ort")                      ' BT-52
        .PostalAddress.CountryCode = LandCode(Stamm("Land"))    ' BT-55
        .VatId = UStIdBereinigt(Stamm("USt-IdNr"))              ' BT-48
        gln = StammOderLeer("GLN")
        If Len(gln) > 0 Then                                    ' BT-46, Schema 0088
            .ID.Value = GlnBereinigt(gln)
            .ID.SchemeCode = ID_GLN
        End If
        If Len(Stamm("E-Mail")) > 0 Then
            .ElectronicAddress.Value = Stamm("E-Mail")          ' BT-49
            .ElectronicAddress.SchemeCode = ElectronicAddressCode_EM
        End If
    End With
End Sub

' Erste von mehreren Adressen ("a@x.de; b@y.de")
Private Function ErsteAdresse(ByVal s As String) As String
    ErsteAdresse = Trim$(Split(Replace(s, ",", ";") & ";", ";")(0))
End Function

' Leistungszeitraum (BT-73/BT-74) aus dem Feld f_Zeitraum ("01.11.2026 - 30.11.2026").
' Die Eigenschaft der Bibliothek wird über späte Bindung gesucht (Name nicht
' dokumentiert); fehlt sie, bleibt das Lieferdatum (BT-72) und eine Info im Protokoll.
Private Sub ZeitraumSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    Dim t() As String, von As Date, bis As Date, n As Variant, p As Object, ok As Boolean
    If Not NameVorhanden("f_Zeitraum") Then Exit Sub
    t = Split(Replace(Trim$(CStr(Feld("f_Zeitraum").Value)), " ", ""), "-")
    If UBound(t) <> 1 Then Exit Sub
    If Not (t(0) Like "#*.#*.####" And t(1) Like "#*.#*.####") Then Exit Sub
    von = DatumDE(t(0)): bis = DatumDE(t(1))
    On Error Resume Next
    For Each n In Array("BillingPeriod", "InvoicingPeriod", "InvoicePeriod", "Period")
        Err.Clear
        Set p = Nothing
        Set p = CallByName(inv, CStr(n), VbGet)
        If Err.Number = 0 And Not p Is Nothing Then
            CallByName p, "StartDate", VbLet, von
            If Err.Number = 0 Then CallByName p, "EndDate", VbLet, bis
            If Err.Number = 0 Then ok = True: Exit For
        End If
    Next n
    On Error GoTo 0
    If ok Then
        Protokoll "Info", "Leistungszeitraum " & Format$(von, "dd.mm.yyyy") & " - " & Format$(bis, "dd.mm.yyyy") & " (BT-73/BT-74)."
    Else
        Protokoll "Info", "Leistungszeitraum " & Format$(von, "dd.mm.yyyy") & " - " & Format$(bis, "dd.mm.yyyy") & _
                          ": Smart Tools bietet dafür keine bekannte Eigenschaft, in der E-Rechnung steht das Leistungsdatum (BT-72)."
    End If
End Sub

' Adresszusatz (BT-51, z. B. Ortsteil) über späte Bindung: Fehlt die Eigenschaft
' AddressLine2 in der installierten Smart-Tools-Version, gibt es nur eine Warnung.
Private Sub AdresszusatzSetzen(ByVal adresse As Object, ByVal text As String)
    On Error Resume Next
    CallByName adresse, "AddressLine2", VbLet, text
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Protokoll "Warnung", "Adresszusatz '" & text & "' konnte nicht übergeben werden (Smart Tools: AddressLine2 nicht verfügbar)."
    End If
End Sub

Private Sub LieferungSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    With inv.Delivery
        If IsDate(Feld("f_LSDatum").Value) Then .ActualDeliveryDate = Feld("f_LSDatum").Value   ' BT-72
        If Len(Feld("f_LSNr").Value) > 0 Then .DespatchAdviceId = CStr(Feld("f_LSNr").Value)    ' BT-16
        If Len(Feld("f_LName").Value) > 0 Or Len(Feld("f_LGLN").Value) > 0 Then
            .ShipTo.name = CStr(Feld("f_LName").Value)          ' BT-70
            If Len(Feld("f_LGLN").Value) > 0 Then               ' BT-71: GLN mit Schema 0088
                .ShipTo.ID.Value = GlnBereinigt(Feld("f_LGLN").Value)
                .ShipTo.ID.SchemeCode = ID_GLN
            End If
            If Len(Feld("f_LPLZ").Value) > 0 Or Len(Feld("f_LOrt").Value) > 0 Then
                .ShipTo.PostalAddress.AddressLine1 = CStr(Feld("f_LZeile2").Value)   ' BT-75
                .ShipTo.PostalAddress.PostCode = CStr(Feld("f_LPLZ").Value)        ' BT-78
                .ShipTo.PostalAddress.City = CStr(Feld("f_LOrt").Value)            ' BT-77
                .ShipTo.PostalAddress.CountryCode = LandCode(CStr(Feld("f_LLand").Value))   ' BT-80
            End If
        End If
    End With
End Sub

Private Sub ZahlungSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    Dim konto As SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_CreditTransfer
    Dim bz As Long, text As String

    If IstSelbstGutschrift() Then GutschriftZahlungSetzen inv: Exit Sub
    text = Zahlungsbedingung()
    If Not IstLastschrift() And Not IstGutschrift() Then text = text & SkontoZeile(text)   ' #SKONTO#... (ab 1.36.0)
    If Left$(text, 1) = vbLf Then text = Mid$(text, 2)               ' ohne Zahlungstext: Skonto-Zeile ohne Leerzeile davor
    If Len(text) > 0 Then inv.PaymentTerms.Description = text           ' BT-20
    If IsDate(FaelligAm()) Then inv.PaymentTerms.DueDate = FaelligAm()  ' BT-9 (bei Lastschrift Einzugsdatum)

    ' SEPA-Lastschrift laut Rechnung oder Zahlungskondition: Zahlungsart 59, Mandat und
    ' Gläubiger-ID soweit bekannt, keine Überweisungsdaten
    If ZahlungPerLastschrift() Then
        If inv.Payment.DirectDebit Is Nothing Then
            Err.Raise vbObjectError + 111, , "Smart Tools: Objekt für die SEPA-Lastschrift (Payment.DirectDebit) fehlt."
        End If
        inv.Payment.PaymentMeansCode = PaymentMeansCode_SEPA_direct_debit                       ' BT-81 = 59
        inv.Payment.PaymentMeans = "SEPA-Lastschrift"                                            ' BT-82
        ' Ohne IBAN des Kunden schreibt Smart Tools keinen Block BG-16 (Fiedler RE 2602575, 14.12.2026)
        If Len(EmpfaengerKIBAN()) > 0 Then inv.Payment.DirectDebit.DebitedAccountId = EmpfaengerKIBAN()  ' BT-91
        If Len(Mandatsreferenz()) > 0 Then inv.Payment.DirectDebit.MandateReferenceId = Mandatsreferenz()   ' BT-89
        If Len(GlaeubigerId()) > 0 Then inv.Payment.DirectDebit.CreditorId = GlaeubigerId()                 ' BT-90
        Exit Sub
    End If

    bz = TabellenZeile("Bankkonten", CStr(Feld("f_Konto").Value))
    If bz = 0 Then Err.Raise vbObjectError + 106, , "Bankkonto '" & Feld("f_Konto").Value & "' fehlt im Blatt 'Bankkonten'."
    Set konto = New SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_CreditTransfer
    With ThisWorkbook.Worksheets("Bankkonten")
        konto.AccountId = Replace(CStr(.Cells(bz, 3).Value), " ", "")          ' BT-84 IBAN
        konto.AccountName = CStr(.Cells(bz, 2).Value)                          ' BT-85
        If Len(.Cells(bz, 4).Value) > 0 Then konto.ServiceProviderId = CStr(.Cells(bz, 4).Value)   ' BT-86 BIC
    End With
    inv.Payment.AddCreditTransfer konto
    inv.Payment.PaymentMeansCode = PaymentMeansCode_SEPA_credit_transfer      ' BT-81 = 58
End Sub

' Gutschrift (389): Die Brauerei überweist an den Empfänger der Gutschrift. Zahlungsart
' Überweisung (58) mit dessen IBAN (Blatt "Empfaenger", Spalte "Kunden-IBAN", BT-84);
' ohne IBAN nur die Zahlungsbedingung (BT-20)
Private Sub GutschriftZahlungSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    Dim konto As SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_CreditTransfer, iban As String
    inv.PaymentTerms.Description = Zahlungsbedingung()                  ' BT-20
    iban = EmpfaengerKIBAN()
    If Len(iban) = 0 Then
        ' keine IBAN = Verrechnung mit Rechnungen der Brauerei (z. B. Gessner/Markgrafen 15.12.2026):
        ' BT-81 = 97 (UNTDID 4461 "Clearing between partners"). Die Smart-Tools-Aufzählung hat dafür
        ' keinen benannten Wert; wie bei TypeCode wird die Codezahl direkt gesetzt.
        inv.Payment.PaymentMeansCode = 97
        Exit Sub
    End If
    Set konto = New SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_CreditTransfer
    konto.AccountId = iban                                              ' BT-84
    konto.AccountName = CStr(Feld("f_KName").Value)                     ' BT-85
    inv.Payment.AddCreditTransfer konto
    inv.Payment.PaymentMeansCode = PaymentMeansCode_SEPA_credit_transfer   ' BT-81 = 58
End Sub

' Positionen (Ware, Pfand), Nachlässe als Abschlag auf Belegebene,
' USt-Aufschlüsselung je Satz und Summen
Private Sub PositionenUndSummenSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    Dim ws As Worksheet, z As Long, nr As Long, typ As String, satzKey As String
    Dim pos As SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_InvoiceLine
    Dim ust As SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_InvoiceApplicableTax
    Dim positionen As Currency, nachlaesse As Currency, ustSumme As Currency, ustBetrag As Currency
    Dim basis As Object, kat As Object, k As Variant, gtin As String, vz As Currency, b As Currency

    vz = IIf(IstGutschrift(), -1, 1)        ' Gutschrift (381): alle Beträge mit umgekehrtem Vorzeichen

    Set basis = CreateObject("Scripting.Dictionary")     ' Schlüssel "Kategorie|Satz" -> Bemessungsgrundlage
    Set kat = CreateObject("Scripting.Dictionary")
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)

    For z = 2 To ws.Cells(ws.Rows.Count, SP_TYP).End(xlUp).Row
        typ = CStr(ws.Cells(z, SP_TYP).Value)
        satzKey = UCase$(Trim$(CStr(ws.Cells(z, SP_USTKAT).Value))) & "|" & CStr(ws.Cells(z, SP_USTSATZ).Value)
        b = vz * CCur(ws.Cells(z, SP_BETRAG).Value)
        basis(satzKey) = basis(satzKey) + b

        If typ = "Nachlass" Then                ' Aktion, Skonto: Abschlag auf Belegebene (BG-20)
            nachlaesse = nachlaesse - b
            inv.AddAllowance NeuerAbschlag(Abs(b), CStr(ws.Cells(z, SP_BEZ).Value), _
                                           CStr(ws.Cells(z, SP_USTKAT).Value), ws.Cells(z, SP_USTSATZ).Value)
        Else
            nr = nr + 1
            positionen = positionen + b
            Set pos = New SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_InvoiceLine
            With pos
                .ID = CStr(nr)                                                      ' BT-126
                .Item.name = CStr(ws.Cells(z, SP_BEZ).Value)                        ' BT-153
                If Len(ws.Cells(z, SP_ARTNR).Value) > 0 Then                         ' BT-155
                    If typ = "Pfand" Then
                        .Item.SellerAssignedId = PfandArtikelnummer(CStr(ws.Cells(z, SP_ARTNR).Value))
                    Else
                        .Item.SellerAssignedId = CStr(ws.Cells(z, SP_ARTNR).Value)
                    End If
                End If
                .InvoicedQuantity = vz * ws.Cells(z, SP_MENGE).Value                ' BT-129 (Rücknahme negativ)
                .InvoicedQuantityUnitCode = EinheitCode(CStr(ws.Cells(z, SP_EINHEIT).Value))   ' BT-130
                .PriceDetails.NetAmount = ws.Cells(z, SP_PREIS).Value               ' BT-146
                .Vat.Rate = ws.Cells(z, SP_USTSATZ).Value                           ' BT-152
                .Vat.CategoryCode = KategorieCode(CStr(ws.Cells(z, SP_USTKAT).Value))   ' BT-151
                .NetAmount = b                                                      ' BT-131
                If typ = "Pfand" Then                                               ' BT-160/161
                    .Item.AddAttribute NeuesMerkmal("DEPOSIT_SYSTEM", PfandArt())
                    gtin = PfandGtin(CStr(ws.Cells(z, SP_ARTNR).Value))
                    If Len(gtin) > 0 Then                                           ' BT-157, Schema 0160
                        .Item.StandardId.Value = gtin
                        .Item.StandardId.SchemeCode = ID_GTIN
                    End If
                End If
            End With
            inv.AddLine pos
        End If
    Next z

    For Each k In basis.Keys
        Set ust = New SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_InvoiceApplicableTax
        ustBetrag = RundenKfm(basis(k) * CCur(Split(k, "|")(1)) / 100)
        With ust
            .TaxableAmount = basis(k)                                   ' BT-116
            .Rate = CCur(Split(k, "|")(1))                              ' BT-119
            .CategoryCode = KategorieCode(CStr(Split(k, "|")(0)))       ' BT-118
            .Amount = ustBetrag                                         ' BT-117
            If UCase$(Split(k, "|")(0)) = "K" Then                      ' innergemeinschaftliche Lieferung
                .ExemptionReasonCode = BEFREIUNG_EU_IC                    ' BT-121
                .ExemptionReason = "Steuerfreie innergemeinschaftliche Lieferung"   ' BT-120
            End If
        End With
        inv.AddVat ust
        ustSumme = ustSumme + ustBetrag
    Next k
    If ustSumme <> vz * CCur(Feld("f_MwSt").Value) Then
        Err.Raise vbObjectError + 107, , "USt-Summe je Steuersatz (" & Format$(ustSumme, "#,##0.00") & _
            ") weicht von der MwSt der Rechnung (" & Format$(Feld("f_MwSt").Value, "#,##0.00") & ") ab."
    End If

    With inv.Totals
        .LinesNetAmount = positionen                                    ' BT-106
        If nachlaesse <> 0 Then .AllowancesAmount = nachlaesse          ' BT-107
        .NetAmount = positionen - nachlaesse                            ' BT-109
        .VatAmount = ustSumme                                           ' BT-110
        .GrossAmount = positionen - nachlaesse + ustSumme               ' BT-112
        If Rundung() <> 0 Then .RoundingAmount = vz * Rundung()         ' BT-114 (Bruttobeträge)
        .PayableAmount = positionen - nachlaesse + ustSumme + vz * Rundung()   ' BT-115
    End With
End Sub

' REWE-Zentralregulierung (Startpaket 1.7 RZF): Hinweis auf Entgeltminderungen (AAK)
' Registerangaben der Brauerei (Sitz, Handelsregister, Geschäftsführer) als Freitext
' mit Code REG (BT-21/BT-22). Validatoren wie VD-Valitool-71 erwarten das zusätzlich
' zur Registernummer in BT-30. Text aus dem Blatt "Brauerei", siehe Registerangaben().
Private Sub RegisterangabenSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    Dim text As String
    text = Registerangaben()
    If Len(text) > 0 Then inv.AddNote NeueNotiz(text, TEXT_REG)        ' BT-21 REG, BT-22
End Sub

Private Sub ReweVorgabenSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    Dim text As String
    If NameVorhanden("f_Hinweis") Then text = Trim$(CStr(Feld("f_Hinweis").Value))   ' Text der Rechnung hat Vorrang
    If Len(text) = 0 Then text = EinstellungOderLeer("REWE Hinweis AAK")
    If Len(text) = 0 Then text = REWE_AAK_STANDARD
    inv.AddNote NeueNotiz(text, TEXT_AAK)                               ' BT-21 AAK, BT-22
End Sub

' Mehrere Lieferscheine auf einer Rechnung (Feld f_Lieferscheine, ab PDF2E 1.39.0 /
' XL2E 1.29.0): BT-16 nimmt nur einen auf, daher alle mit Liefertag als Freitext
' (BT-22, ohne Code), z. B. für das Hauptzollamt (Fiedler 07.12.2026).
Private Sub LieferscheineSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    Dim text As String, n As SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_InvoiceNote
    text = LieferscheinText()
    If Len(text) = 0 Then Exit Sub
    Set n = New SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_InvoiceNote
    n.Content = text
    inv.AddNote n                                                       ' BT-22
End Sub

' Hinweis auf Entgeltminderungen von der Rechnung (Feld f_Hinweis, ab 1.36.0)
' als Freitext mit Code AAK (BT-21/BT-22). Bei REWE übernimmt ReweVorgabenSetzen.
Private Sub EntgeltHinweisSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    If Not NameVorhanden("f_Hinweis") Then Exit Sub
    If Len(Trim$(CStr(Feld("f_Hinweis").Value))) > 0 Then inv.AddNote NeueNotiz(Trim$(CStr(Feld("f_Hinweis").Value)), TEXT_AAK)
End Sub

' Skonto als strukturierte Angabe in BT-20 (Format nach XRechnung/ZUGFeRD:
' "#SKONTO#TAGE=18#PROZENT=2.00#BASISBETRAG=4851.26#", Zeile mit LF am Ende).
' Quelle: BSI-Text "Zahlungsziel: 18 Tage, 2 % Skonto", auch "Zahlungsziel: Monatsrechnung
' 30 Tage, 3 % Skonto" (ab 1.63.10) (Gessner 07.12.2026:
' Skonto gilt als Zahlungsbedingung, Tage ab Rechnungsdatum), sonst bei Vorgabe
' G5 die Einstellung "G5 Skonto" (z. B. "14 Tage, 2 %", Krug 14.12.2026).
' Basisbetrag: Rechnungsbetrag ohne Pfand (Pfand inkl. MwSt), da Pfand nicht
' skontierfähig ist.
Private Function SkontoZeile(ByVal text As String) As String
    Dim m As Object, tage As Long, prozent As Double, basis As Currency, quelle As String
    Set m = Treffer(NeuesRegex("Zahlungsziel:?\s*(?:[^\d\r\n]*?\s)?(\d{1,3})\s*Tag(?:e|en)?\s*,?\s*(\d+(?:,\d+)?)\s*%\s*Skonto"), text)
    If Not m Is Nothing Then
        tage = CLng(m.SubMatches(0))
        prozent = CDbl(Val(Replace(m.SubMatches(1), ",", ".")))
        quelle = "laut Rechnung"
    ElseIf EmpfaengerVorgabe() = "G5" Then
        If Not G5SkontoLesen(tage, prozent) Then Exit Function
        quelle = "laut Einstellung 'G5 Skonto'"
    End If
    If tage <= 0 Or prozent <= 0 Then Exit Function
    If SkontoAbgezogen() Then
        Protokoll "Info", "Skonto steht bereits als Abzug auf der Rechnung (gewährt): keine weitere Skonto-Angabe in der Zahlungsbedingung."
        Exit Function
    End If
    basis = Zahlbetrag() - PfandBrutto()
    If basis <= 0 Then Exit Function
    SkontoZeile = vbLf & "#SKONTO#TAGE=" & tage & "#PROZENT=" & Replace(Format$(prozent, "0.00"), ",", ".") & _
                  "#BASISBETRAG=" & Replace(Format$(basis, "0.00"), ",", ".") & "#" & vbLf
    Protokoll "Info", "Skonto als Zahlungsbedingung " & quelle & ": " & Format$(prozent, "0.0#") & " % bei Zahlung innerhalb " & tage & _
                      " Tagen, Basis " & Format$(basis, "#,##0.00") & " EUR (Rechnungsbetrag ohne Pfand)."
End Function

' Steht der Skonto schon als Abzugszeile auf der Rechnung ("Skonto Ges. Vergütungssor
' 224,07 EU 2,70 6,05-")? Dann ist er gewährt (Gessner 07.12.2026, Frage 3a) und
' "Zahlungsziel: 44 Tage, 2,7 % Skonto" darunter nur ein Hinweis.
Private Function SkontoAbgezogen() As Boolean
    Dim ws As Worksheet, z As Long
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    For z = 2 To ws.Cells(ws.Rows.Count, SP_TYP).End(xlUp).Row
        If ws.Cells(z, SP_TYP).Value = "Nachlass" And InStr(1, CStr(ws.Cells(z, SP_BEZ).Value), "Skonto", vbTextCompare) > 0 Then
            SkontoAbgezogen = True
            Exit Function
        End If
    Next z
End Function

' Pfand der Rechnung einschließlich MwSt (Positionen vom Typ Pfand)
Private Function PfandBrutto() As Currency
    Dim ws As Worksheet, z As Long
    Set ws = ThisWorkbook.Worksheets(BLATT_POSITIONEN)
    For z = 2 To ws.Cells(ws.Rows.Count, SP_TYP).End(xlUp).Row
        If ws.Cells(z, SP_TYP).Value = "Pfand" Then
            PfandBrutto = PfandBrutto + RundenKfm(CCur(ws.Cells(z, SP_BETRAG).Value) * (1 + CCur(Val(CStr(ws.Cells(z, SP_USTSATZ).Value2))) / 100))
        End If
    Next z
End Function

Private Function IstGutschrift() As Boolean
    IstGutschrift = (Trim$(CStr(Feld("f_RechArt").Value)) = "381")
End Function

' G5-Zentralregulierung (SGH Service, E-Rechnung-Guideline EN 16931 V1.1):
' ZR-Nummer des Händlers als Käuferreferenz. Die G5-Lieferantennummer der
' Brauerei (ram:SellerTradeParty/ram:ID) setzt VerkaeuferSetzen vor der GLN.
Private Sub G5KennungenSetzen(ByVal inv As SmartTools_Invoicing_EN16931_ZUGFeRD_ZUGFeRDEN16931Invoice)
    inv.BuyerReference = EmpfaengerZRNummer()                           ' BT-10
End Sub

'------------------------------------------------------------------------------
' Objekte, deren Klassennamen aus dem Namensschema der Bibliothek abgeleitet sind
' (Dokumentation: EN16931.GlobalIdentifier, .ItemAttribute, .InvoiceNote,
' .InvoiceAllowance). Bei einem Übersetzungsfehler hier den Namen anpassen.
'------------------------------------------------------------------------------
Private Function NeueKennung(ByVal Wert As String, ByVal schema As Long) As SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_GlobalIdentifier
    Set NeueKennung = New SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_GlobalIdentifier
    NeueKennung.Value = GlnBereinigt(Wert)
    NeueKennung.SchemeCode = schema
End Function

Private Function NeuesMerkmal(ByVal name As String, ByVal Wert As String) As SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_ItemAttribute
    Set NeuesMerkmal = New SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_ItemAttribute
    NeuesMerkmal.name = name
    NeuesMerkmal.Value = Wert
End Function

Private Function NeueNotiz(ByVal text As String, ByVal qualifizierung As Long) As SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_InvoiceNote
    Set NeueNotiz = New SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_InvoiceNote
    NeueNotiz.Content = text
    NeueNotiz.SubjectCode = qualifizierung
End Function

Private Function NeuerAbschlag(ByVal betrag As Currency, ByVal grund As String, ByVal kategorie As String, _
                               ByVal satz As Variant) As SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_InvoiceAllowance
    Set NeuerAbschlag = New SmartTools_Invoicing_EN16931_ZUGFeRD_EN16931_InvoiceAllowance
    NeuerAbschlag.Amount = betrag                                       ' BT-92
    NeuerAbschlag.Reason = grund                                        ' BT-97
    NeuerAbschlag.Vat.CategoryCode = KategorieCode(kategorie)           ' BT-95
    NeuerAbschlag.Vat.Rate = satz                                       ' BT-96
End Function

'------------------------------------------------------------------------------
' Codes
'------------------------------------------------------------------------------
' UN/ECE-Einheit (Einstellungen "Einheit Ware"/"Einheit Pfand") -> UnitCode der Bibliothek
Private Function EinheitCode(ByVal einheit As String) As Long
    Select Case UCase$(Trim$(einheit))
        Case "C62": EinheitCode = 325       ' Stück (one)
        Case "H87": EinheitCode = 895       ' Stück (piece)
        Case "XCR": EinheitCode = 1843      ' Kasten (crate)
        Case "XCS": EinheitCode = 1844      ' Kiste (case)
        Case "XBO": EinheitCode = 1814      ' Flasche
        Case "XKG": EinheitCode = 1923      ' Fass (keg)
        Case "XPX": EinheitCode = 2005      ' Palette
        Case "HLT": EinheitCode = 918       ' Hektoliter
        Case "DAY": EinheitCode = 460       ' Tag (z. B. CO2-Miete)
        Case "LTR": EinheitCode = 1267      ' Liter
        Case "KGM": EinheitCode = 1120      ' Kilogramm
        Case "TNE": EinheitCode = 1721      ' Tonne (Treber, XL2E ab 1.46.4; fehlte bis 1.53.4)
        Case "LS": EinheitCode = 1265       ' pauschal
        Case Else
            Err.Raise vbObjectError + 108, , "Die Einheit '" & einheit & "' ist unbekannt (Blatt 'Positionen', Spalte Einheit, " & _
                "bzw. Einstellungen 'Einheit Ware' / 'Einheit Pfand'). Erlaubt sind:" & EINHEITEN_ERLAUBT & _
                "(Betreuer: modAdapterSmartTools, EinheitCode; Wert aus Codelisten.xlsx, Blatt UnitCode, Spalte ID)."
    End Select
End Function

Private Function KategorieCode(ByVal kategorie As String) As Long
    Select Case UCase$(Trim$(kategorie))
        Case "S", "": KategorieCode = DutyOrTaxOrFeeCategoryCode_S   ' Normalsatz/ermäßigt
        Case "Z": KategorieCode = 1
        Case "E": KategorieCode = 2
        Case "AE": KategorieCode = 3
        Case "K": KategorieCode = 4
        Case "G": KategorieCode = 5
        Case "O": KategorieCode = 6
        Case Else: Err.Raise vbObjectError + 109, , "USt-Kategorie '" & kategorie & "' ist im Adapter nicht hinterlegt."
    End Select
End Function

Private Function LandCode(ByVal land As String) As Long
    Select Case UCase$(Trim$(land))
        Case "DE", "": LandCode = CountryCode_DE
        Case "AT": LandCode = 11            ' Werte aus Codelisten.xlsx, Blatt CountryCode
        Case "IT": LandCode = 109
        Case "CH": LandCode = 42
        Case "FR": LandCode = 74
        Case "BE": LandCode = 19
        Case "NL": LandCode = 165
        Case "LU": LandCode = 133
        Case "DK": LandCode = 58
        Case "SE": LandCode = 196
        Case "CZ": LandCode = 55
        Case "PL": LandCode = 178
        Case "HU": LandCode = 99
        Case "SI": LandCode = 199
        Case "ES": LandCode = 67
        Case "PT": LandCode = 183
        Case "LI": LandCode = 128
        Case "GB": LandCode = 76
        Case Else: Err.Raise vbObjectError + 110, , "Ländercode '" & land & "' ist im Adapter nicht hinterlegt (modAdapterSmartTools, LandCode)."
    End Select
End Function

' Mehrweg (RETURNABLE, Standard) oder Einweg (DISPOSABLE)
Private Function PfandArt() As String
    PfandArt = UCase$(EinstellungOderLeer("Pfandart"))
    If PfandArt <> "DISPOSABLE" Then PfandArt = "RETURNABLE"
End Function

Private Function GlnBereinigt(ByVal gln As Variant) As String
    Dim s As String, i As Long
    s = CStr(gln)
    For i = 1 To Len(s)
        If Mid$(s, i, 1) Like "#" Then GlnBereinigt = GlnBereinigt & Mid$(s, i, 1)
    Next i
End Function
