import sys
# Erzeugt die Vorlage PDF2E.xlsx bzw. XL2E.xlsx (Blätter, Feldnamen, Formeln, Auswahllisten).
# Aufruf: python build_xlsx.py <Zieldatei.xlsx> [pdf2e|xl2e|txt2e]   (benötigt openpyxl)
# Die Programmversion steht in src/<produkt>/modProdukt.bas.
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
import os, re
out=sys.argv[1]
PROD=(sys.argv[2] if len(sys.argv)>2 else "pdf2e").lower()
XL=PROD=="xl2e"
TXT=PROD=="txt2e"          # TXT2E: BSI-Spool-Datei, PDF entsteht wie bei XL2E aus dem Text
BRIEF=XL or TXT            # PDF mit Briefkopf/Briefpapier aus den Stammdaten
_mp=open(os.path.join(os.path.dirname(os.path.abspath(__file__)),"..","src",PROD,"modProdukt.bas"),encoding="cp1252").read()
VERSION=re.search(r'TOOL_VERSION As String = "([^"]+)"',_mp)[1]
NAME={"xl2e":"XL2E","txt2e":"TXT2E"}.get(PROD,"PDF2E")
UNTERTITEL=re.search(r'TOOL_UNTERTITEL As String = "([^"]+)"',_mp)[1]
LAUT="laut Rechnung" if BRIEF else "laut PDF"
wb=Workbook()
H=Font(bold=True,color="FFFFFF"); HF=PatternFill("solid",fgColor="7A4A12")
SEC=Font(bold=True,size=12,color="7A4A12")
INP=PatternFill("solid",fgColor="FFF8E1"); CALC=PatternFill("solid",fgColor="E8F0E8"); PDF=PatternFill("solid",fgColor="EEEEEE")
def header(ws,cols,widths):
    for i,(c,w) in enumerate(zip(cols,widths),1):
        x=ws.cell(1,i,c); x.font=H; x.fill=HF
        ws.column_dimensions[x.column_letter].width=w
    ws.freeze_panes="A2"
def name(n,ref): wb.defined_names[n]=DefinedName(n,attr_text=ref)

# Start
ws=wb.active; ws.title="Start"
ws.column_dimensions['A'].width=4; ws.column_dimensions['B'].width=26; ws.column_dimensions['C'].width=100
lines=[(NAME,Font(bold=True,size=22,color="7A4A12")),
(f"{UNTERTITEL}  |  Version {VERSION}",Font(size=11,color="555555")),
("",None),
("Ablauf",SEC),
(("1. 'Excel einlesen' und die BSI-Excel-Rechnung auswählen (z. B. Blatt PA400_00)." if XL else "1. 'Spool einlesen' und die BSI-Druckdatei auswählen (z. B. L400_...). Enthält sie mehrere Rechnungen, öffnet sich das Stapelfenster: dort mit 'Nächste Rechnung' eine nach der anderen bearbeiten." if TXT else "1. 'PDF einlesen' und die BSI-PDF auswählen."),None),
("2. Blatt 'Rechnung' und 'Positionen' prüfen, gelb hinterlegte Felder bei Bedarf ergänzen (Zahlungskondition, Bankkonto).",None),
("3. Status im Blatt 'Rechnung' muss 'OK' zeigen. Bei Fehlern das Blatt 'Protokoll' ansehen; nach Korrekturen 'RechnungPruefen' erneut ausführen.",None),
(("4. 'E-Rechnung erzeugen': TXT2E macht aus dem Rechnungstext ein PDF auf dem Briefpapier (oder mit Briefkopf aus den Stammdaten) und bettet die E-Rechnung ein. Die Spool-Datei bleibt unverändert." if TXT else "4. 'E-Rechnung erzeugen': XL2E macht aus der Excel-Rechnung ein PDF mit Briefkopf aus den Stammdaten und bettet die E-Rechnung ein. Das Original bleibt unverändert." if XL else "4. 'E-Rechnung erzeugen'. Die ZUGFeRD-PDF landet im Ausgabeordner, das Original bleibt unverändert."),None),
("   Solange in 'Einstellungen' der Adapter STUB eingestellt ist, entsteht nur ein PDF ohne E-Rechnung plus Datei *.daten.xml zur Kontrolle.",Font(bold=True,color="B00000")),
("5. 'E-Mail erstellen': Outlook öffnet einen Entwurf mit der E-Rechnung als Anhang. Prüfen, ggf. ergänzen und selbst senden. Betreff und Text im Blatt 'Mailvorlage' pflegen.",None),
("",None),
("Einrichtung (einmalig)",SEC),
(("- Blatt 'Einstellungen': Eingangs- und Ausgabeordner, Briefpapier-Vorlage oder Briefkopf-Logo, Sammelkundennummern." if TXT else "- Blatt 'Einstellungen': Eingangs- und Ausgabeordner, Briefkopf-Logo, Sammelkundennummern." if XL else "- Blatt 'Einstellungen': Pfad zu pdftotext.exe, Eingangs- und Ausgabeordner."),None),
("- Blätter 'Brauerei', 'Bankkonten', 'Zahlungskonditionen' pflegen; Standard-Einträge mit 'x' markieren.",None),
("- Blatt 'Empfaenger': neue Kunden werden beim Einlesen automatisch angelegt. Nur abweichendes Konto, Kondition oder E-Mail eintragen (leer = Standard).",None),
(f"- Schaltflächen: einmalig das Makro '{NAME}_Einrichten' ausführen (Alt+F8). Es legt die Schaltflächen hier und im Blatt 'Rechnung' an.",None),
("",None),
(f"Farben: gelb = Eingabe/änderbar, grün = berechnet, grau = Wert {LAUT} (zum Abgleich).",Font(italic=True))]
for i,(t,f) in enumerate(lines,1):
    c=ws.cell(i,3,t); c.alignment=Alignment(wrap_text=True)
    if f: c.font=f

# Rechnung
ws=wb.create_sheet("Rechnung")
ws.column_dimensions['A'].width=30; ws.column_dimensions['B'].width=45; ws.column_dimensions['C'].width=55
rows=[
("Status",None),
("Prüfstatus","f_Status","calc",""),
("Quelldatei","f_Quelldatei","pdf",""),
("Ausgabedatei","f_Ausgabedatei","calc",""),
("Rechnung",None),
("Rechnungsnummer","f_RechNr","inp","BT-1"),
("Rechnungsdatum","f_RechDatum","inp","BT-2"),
("Rechnungsart","f_RechArt","inp","BT-3: 380 = Rechnung, 381 = Gutschrift"),
("Währung","f_Waehrung","inp","BT-5"),
("Lieferschein-Nr.","f_LSNr","inp","BT-16"),
("Leistungsdatum","f_LSDatum","inp","BT-72 (Lieferscheindatum)"),
("Zahlungskondition","f_Kondition","inp","Auswahl aus Blatt 'Zahlungskonditionen'"),
("Fälligkeitsdatum","f_Faellig","calc","BT-9 = Rechnungsdatum + Zahlungsziel"),
("Bankkonto","f_Konto","inp","Auswahl aus Blatt 'Bankkonten'"),
("Rechnungsempfänger",None),
("Kundennummer","f_KundenNr","inp","BT-46"),
("GLN Rechnungsempfänger","f_KGLN","inp","BT-46 mit Schema 0088 (z. B. RE-GLN bei REWE)"),
("Name","f_KName","inp","BT-44"),
("Straße","f_KStrasse","inp","BT-50"),
("PLZ","f_KPLZ","inp","BT-53"),
("Ort","f_KOrt","inp","BT-52"),
("Land","f_KLand","inp","BT-55"),
("E-Mail","f_KEmail","inp","BT-49, später auch Versandadresse"),
("USt-IdNr.","f_KUstId","inp","BT-48 (optional)"),
("Lieferort",None),
("Name","f_LName","inp","BT-70"),
("Zusatz/Straße","f_LZeile2","inp","BT-75"),
("PLZ","f_LPLZ","inp","BT-78"),
("Ort","f_LOrt","inp","BT-77"),
("Land","f_LLand","inp","BT-80"),
("GLN (ILN)","f_LGLN","inp","BT-71, Schema 0088"),
("Marktnummer","f_Marktnr","inp","nur Information"),
("Summen",None),
("Nettosumme (berechnet)","f_Netto","calc","Summe Positionen inkl. Pfand und Aktionen"),
("MwSt (berechnet)","f_MwSt","calc",""),
("Rechnungsbetrag (berechnet)","f_Brutto","calc",""),
(f"Warenwert {LAUT}","f_PDF_Warenwert","pdf",""),
(f"Pfand {LAUT}","f_PDF_Pfand","pdf",""),
(f"Zwischensumme {LAUT}","f_PDF_Netto","pdf",""),
(f"MwSt {LAUT}","f_PDF_MwSt","pdf",""),
(f"Rechnungsbetrag {LAUT}","f_PDF_Brutto","pdf",""),
("Rundungsbetrag","f_Rundung","pdf","BT-114, nur bei Bruttobeträgen (ENTHALTENE MWSt.)"),
("SEPA-Lastschrift",None),
("Mandatsreferenz","f_Mandat","pdf","BT-89, aus der Rechnung"),
("Gläubiger-ID","f_GlaeubigerId","pdf","BT-90, aus der Rechnung"),
("Einzugsdatum","f_Einzug","pdf","BT-9 bei Lastschrift (statt Fälligkeitsdatum)"),
("Adresszusatz Empfänger","f_KZusatz","pdf","BT-51, z. B. Ortsteil (OT ...), nicht Teil des Namens"),
("Bestellnummer","f_BestellNr","pdf","BT-13, Bestellnummer des Kunden (z. B. Be.Nr. auf der Rechnung)"),
("Hinweis Entgeltminderung","f_Hinweis","pdf","BT-22 mit Code AAK, Text von der Rechnung"),
]
r=1; cells={}
for row in rows:
    if row[1] is None:
        r+=1 if r>1 else 0
        ws.cell(r,1,row[0]).font=SEC; r+=1; continue
    lab,nm,kind,hint=row
    ws.cell(r,1,lab); c=ws.cell(r,2); ws.cell(r,3,hint).font=Font(italic=True,color="777777")
    c.fill={"inp":INP,"calc":CALC,"pdf":PDF}[kind]
    name(nm,f"Rechnung!$B${r}"); cells[nm]=f"B{r}"; r+=1
for nm in ["f_RechDatum","f_LSDatum","f_Faellig","f_Einzug"]: ws[cells[nm]].number_format="DD.MM.YYYY"
for nm in ["f_Netto","f_MwSt","f_Brutto","f_PDF_Warenwert","f_PDF_Pfand","f_PDF_Netto","f_PDF_MwSt","f_PDF_Brutto","f_Rundung"]:
    ws[cells[nm]].number_format='#,##0.00'
for nm in ["f_RechNr","f_KundenNr","f_KGLN","f_KPLZ","f_LPLZ","f_LGLN","f_Marktnr","f_LSNr","f_RechArt","f_Mandat","f_GlaeubigerId","f_BestellNr","f_Hinweis"]: ws[cells[nm]].number_format='@'
ws[cells["f_RechArt"]]="380"; ws[cells["f_Waehrung"]]="EUR"; ws[cells["f_KLand"]]="DE"; ws[cells["f_LLand"]]="DE"
ws[cells["f_Faellig"]]='=IF(f_RechDatum="","",f_RechDatum+IFERROR(VLOOKUP(f_Kondition,Zahlungskonditionen!$A$2:$C$50,3,FALSE),0))'
ws[cells["f_Netto"]]="=SUM(Positionen!$G$2:$G$1000)"
ws[cells["f_MwSt"]]="=ROUND(SUMPRODUCT(Positionen!$G$2:$G$1000,Positionen!$H$2:$H$1000)/100,2)"
ws[cells["f_Brutto"]]="=f_Netto+f_MwSt"
ws[cells["f_Status"]].font=Font(bold=True)
dv=DataValidation(type="list",formula1="=Zahlungskonditionen!$A$2:$A$50",allow_blank=True); ws.add_data_validation(dv); dv.add(cells["f_Kondition"])
dv=DataValidation(type="list",formula1="=Bankkonten!$A$2:$A$20",allow_blank=True); ws.add_data_validation(dv); dv.add(cells["f_Konto"])

# Positionen
ws=wb.create_sheet("Positionen")
header(ws,["Typ","Art.-Nr.","Bezeichnung","Menge","Einheit","Einzelpreis","Betrag netto","USt-Satz %","USt-Kat.","Info (Hl./Fl.)"],[10,10,40,9,9,12,13,11,9,14])
for col in "FG": 
    for i in range(2,301): ws[f"{col}{i}"].number_format='#,##0.00##' if col=="F" else '#,##0.00'
dv=DataValidation(type="list",formula1='"Ware,Pfand,Nachlass"',allow_blank=True); ws.add_data_validation(dv); dv.add("A2:A1000")

# Protokoll
ws=wb.create_sheet("Protokoll")
header(ws,["Zeit","Art","Meldung"],[18,10,110])
for i in range(2,501): ws[f"A{i}"].number_format="DD.MM.YYYY hh:mm:ss"

# Brauerei
ws=wb.create_sheet("Brauerei")
header(ws,["Angabe","Wert","Hinweis"],[22,45,45])
# Kundenneutral (ab PDF2E 1.27.0 / XL2E 1.15.0): Werte leer, beim ersten Start beim Kunden eintragen
data=[("Name","","BT-27"),("Straße","","BT-35"),("PLZ","","BT-38"),("Ort","","BT-37"),("Land","DE","BT-40"),
("USt-IdNr","","BT-31"),("Steuernummer","","BT-32"),("Registernummer","","BT-30, z. B. HRB 1234, Amtsgericht Musterstadt"),
("Geschäftsführer","","für Registerangaben (BT-22, Code REG)"),("Sitz","","Sitz der Gesellschaft, leer = Ort"),("Registerangaben","","optional: ganzer Text für BT-22 REG, leer = aus Name, Sitz, Registernummer, Geschäftsführer"),("Kontakt Name","","BT-41"),("Telefon","","BT-42"),("E-Mail","","BT-43"),
("Internet","","nur Briefkopf"),("GLN","","BT-29, Schema 0088; leer = keine")] if BRIEF else [("Name","","BT-27"),("Straße","","BT-35"),("PLZ","","BT-38"),("Ort","","BT-37"),("Land","DE","BT-40"),
("USt-IdNr","","BT-31"),("Steuernummer","","BT-32"),("Registernummer","","BT-30, z. B. HRB 1234, Amtsgericht Musterstadt"),
("Geschäftsführer","","für Registerangaben (BT-22, Code REG)"),("Sitz","","Sitz der Gesellschaft, leer = Ort"),("Registerangaben","","optional: ganzer Text für BT-22 REG, leer = aus Name, Sitz, Registernummer, Geschäftsführer"),("GLN","","BT-29, Schema 0088; eigene GLN der Brauerei (z. B. von REWE und Getränke Hoffmann verlangt), leer = keine"),("Kontakt Name","","BT-41"),("Telefon","","BT-42"),("E-Mail","","BT-43")]

for i,(a,b,c) in enumerate(data,2):
    ws.cell(i,1,a); x=ws.cell(i,2,b); x.fill=INP; x.number_format='@'; ws.cell(i,3,c).font=Font(italic=True,color="777777")

# Bankkonten
ws=wb.create_sheet("Bankkonten")
header(ws,["Bezeichnung","Kontoinhaber","IBAN","BIC","Standard (x)"],[24,40,28,16,13])
for i,row in enumerate([],2):   # kundenneutral: Bankkonten beim Kunden eintragen
    for j,v in enumerate(row,1): ws.cell(i,j,v).fill=INP

# Zahlungskonditionen
ws=wb.create_sheet("Zahlungskonditionen")
header(ws,["Bezeichnung","Text auf der E-Rechnung (BT-20)","Zahlungsziel Tage","Standard (x)"],[24,60,17,13])
for i,row in enumerate([("Sofort","Zahlbar sofort ohne Abzug.",0,"x"),("14 Tage netto","Zahlbar innerhalb von 14 Tagen ohne Abzug.",14,""),("30 Tage netto","Zahlbar innerhalb von 30 Tagen ohne Abzug.",30,"")],2):
    for j,v in enumerate(row,1): ws.cell(i,j,v).fill=INP

# Empfaenger
from openpyxl.comments import Comment
ws=wb.create_sheet("Empfaenger")
header(ws,["Kundennr.","Name","E-Mail Rechnung","USt-IdNr.","Vorgabe Bankkonto","Vorgabe Zahlungskondition","Bemerkung","Vorgaben","ZR-Nummer","Warenempfänger-GLN","Käufer-GLN","Kunden-IBAN","Steuernummer","E-Mail Gutschrift"],[11,36,30,16,26,26,30,14,12,18,16,26,16,30])
for i in range(2,501):
    for sp in "IJKLM": ws[f"{sp}{i}"].number_format='@'
ws["H1"].comment=Comment("Sondervorgaben des Empfängers: REWE, EDEKA, G5 (G5-Zentralregulierung: ZR-Nummer, G5-Lieferantennummer, zentrale E-Mail-Adresse) oder GLN (Kunde verlangt GLNs, z. B. Getränke Hoffmann: Lieferorte werden angelegt, Hinweise bei fehlender GLN).","PDF2E")
ws["I1"].comment=Comment("Nur bei Vorgaben = G5: ZR-Nummer (Mitgliedsnummer) des Händlers bei der G5, 7 Ziffern, beginnt mit 27. Wird als Käuferreferenz (BT-10) übergeben.","PDF2E")
ws["J1"].comment=Comment("Optional: GLN des Warenempfängers für alle Lieferungen an diesen Kunden (BT-71). Eine GLN im Blatt 'Lieferorte' für den einzelnen Lieferort hat Vorrang.","PDF2E")
ws["K1"].comment=Comment("Optional: GLN des Rechnungsempfängers (Käufer, BT-46, Schema 0088), wenn sie nicht auf der Rechnung steht, z. B. Getränke Hoffmann. Eine RE-GLN auf der Rechnung hat Vorrang.","PDF2E")
ws["L1"].comment=Comment("Nur bei SEPA-Lastschrift: IBAN, von der abgebucht wird (BT-91). Damit steht die Zahlungsart Lastschrift (Code 59) vollständig in der E-Rechnung.","PDF2E")
ws["M1"].comment=Comment("Nur bei Gutschriften nach § 14 Abs. 2 Satz 2 UStG (Typ 389, z. B. Treueaktion): Steuernummer des Empfängers, der hier der Leistende ist (BT-32). Seine IBAN gehört in die Spalte 'Kunden-IBAN'.","PDF2E")
ws["N1"].comment=Comment("Optional: Adresse für Gutschriften an diesen Empfänger (z. B. Treueaktion). Leer = Gutschriften gehen an 'E-Mail Rechnung'. Mehrere Adressen mit ; trennen.","PDF2E")
for j,v in enumerate([],1):   # kundenneutral: keine Beispiel-Empfänger
    c=ws.cell(2,j,v); c.fill=INP
ws["A2"].number_format='@'
dv=DataValidation(type="list",formula1="=Bankkonten!$A$2:$A$20",allow_blank=True); ws.add_data_validation(dv); dv.add("E2:E500")
dv=DataValidation(type="list",formula1="=Zahlungskonditionen!$A$2:$A$50",allow_blank=True); ws.add_data_validation(dv); dv.add("F2:F500")

# Einstellungen
ws=wb.create_sheet("Einstellungen")
header(ws,["Einstellung","Wert","Hinweis","Arbeitsplatz"],[22,50,60,16])
from openpyxl.comments import Comment
ws["D1"].comment=Comment("Leer = gilt für alle Plätze. Computername eintragen (siehe Info-Fenster), wenn ein Platz einen abweichenden Wert braucht: dann dieselbe Einstellung in einer weiteren Zeile mit dem Computernamen.","PDF2E")
EINST=[("pdftotext-Pfad",r"C:\PDF2E\xpdf\pdftotext.exe","Xpdf command line tools, 64-Bit-Version"),
("Eingangsordner",r"C:\Rechnungen\BSI","Ordner mit den BSI-PDFs"),
("Ausgabeordner",r"C:\Rechnungen\ZUGFeRD","Hier werden die ZUGFeRD-PDFs abgelegt"),
("Dateinamenszusatz","_ZUGFeRD","Dateiname = Rechnungsnummer + Zusatz + .pdf"),
("Layout","BSI","Einlese-Vorlage: BSI = Rechnungen aus der BSI-Software"),
("Layout-Variante","STANDARD","Abweichungen je Kunde innerhalb des BSI-Layouts; STANDARD passt für die bisher bekannten BSI-Layouts"),
("Einheit Ware","C62","UN/ECE-Code; C62 = Stück (Kasten/Fass)"),
("Einheit Pfand","C62","UN/ECE-Code der Pfandpositionen; C62 = Stück (Kasten/Fass)"),
("Pfand aufteilen","Ja","Ja = Leergut-Lieferung und -Rücknahme als getrennte Positionen (REWE-Pflicht), Nein = nur die Differenz"),
("Pfandart","RETURNABLE","Kennzeichnung der Pfandpositionen: RETURNABLE (Mehrweg) oder DISPOSABLE (Einweg)"),
("Profil","EN16931","ZUGFeRD-Profil (derzeit nur EN16931)"),
("Prüfbericht anzeigen","Ja","Ja = bei Regelverletzungen den Prüfbericht von Smart Tools anzeigen"),
("PDF/A-Korrektur","Ja","Ja = nach dem Speichern CMYK-Farben und Überdrucken aus dem Quell-PDF PDF/A-konform machen (modPdfA), Nein = aus"),
("G5 Lieferantennummer","","Eigene Lieferantennummer der Brauerei bei der G5 (7 Ziffern, beginnt mit 27, endet auf 0). Pflicht für Empfänger mit Vorgaben = G5 (BT-29)"),
("G5 E-Mail","g5.e-invoice@documents.sgh-net.de","Zentrale Adresse der G5-Zentralregulierung (SGH Service) für alle Empfänger mit Vorgaben = G5"),
("G5 Skonto","","Skonto für Empfänger mit Vorgaben = G5, z. B. 14 Tage, 2 % (kein = ohne). Geht als #SKONTO#TAGE=..#PROZENT=..# in die Zahlungsbedingung (BT-20), Basis ohne Pfand"),
("REWE Kreditorennummer","","Kreditorennummer (Lieferantennummer) der Brauerei bei REWE, von der REWE-Zentralfinanz mitgeteilt. Steht im Betreff der Mails an REWE (ZR-Buchungsbelege;<Nummer>;), wird auf 10 Stellen mit Nullen aufgefüllt"),
("Pfand-Artikelnummer Basis","","Nur wenn ein Empfänger (z. B. REWE) Pfand über die lange BSI-Artikelnummer zuordnet: Basis, die zur Leergut-Nr. aus dem Leergut-Konto addiert wird (z. B. 99000: 22 -> 99022). Leer = Leergut-Nr. unverändert"),
("REWE Hinweis AAK","Bezüglich der Entgeltminderungen verweisen wir auf die aktuellen Zahlungs- und Konditionsvereinbarungen","Pflichttext für Empfänger mit Vorgaben = REWE (BT-22, Code AAK)"),
("Quellcode-Ordner","","Nur Entwicklung: Zielordner für "+PROD.upper()+"_Exportieren (leer = Unterordner src neben der Mappe)"),
("Textdatei behalten","Nein","Ja = pdftotext-Ausgabe im TEMP-Ordner behalten (Fehlersuche), Pfad steht im Protokoll"),
("Anwendungslogo","","Logo von "+PROD.upper()+" oben im Info-Fenster (BMP, JPG oder GIF, kein PNG), z. B. C:\\"+PROD.upper()+"\\"+PROD+"_logo.jpg"),
("Firmenlogo","","Logo des Entwicklers unten im Info-Fenster (BMP, JPG oder GIF, kein PNG)"),
("Firmenlogo-Position","LINKS","LINKS (Standard) oder RECHTS neben den Entwicklerangaben"),
("E-Rechnung-Adapter","STUB","STUB = Testlauf ohne Smart Tools (keine gültige E-Rechnung), SMARTTOOLS = echte Erzeugung"),
("Kundennummern ohne E-Rechnung","","Interne Belege ohne Käufer (Abfüllung, Haustrunk, Vernichtung, Barverkauf-Tagesbeleg): Kundennummern oder Bereiche, z. B. 1-5; 10000. Keine E-Rechnung, keine E-Mail, im Stapel erledigt"),
("Sammelkundennummern","","Kundennummern, unter denen viele Kunden abgerechnet werden (z. B. Festlichkeiten), durch Komma getrennt. Empfänger = Kundennr. / Name / PLZ"),
("Backup-Ordner","","Tägliche Kopie des Backends (beim ersten Start des Tages) mit Datum und Uhrzeit, darf auf einem anderen Rechner liegen. Leer = keine Tagessicherung"),
("Backup behalten","30","Anzahl Tagessicherungen, ältere werden gelöscht"),
("MwSt-Satz Nullbeleg","","Steuersatz für Belege ohne Betrag und ohne MwSt-Zeile (Gratisware, Umtausch mit Summe 0,00). Leer = 19"),
("Rückfrage bei erzeugter Rechnung","","Leer oder Nein = keine Rückfrage, wenn eine Rechnung schon erzeugt wurde (nur Info im Protokoll, vorhandene E-Rechnung wird ersetzt); Ja = immer fragen; Andere Plätze = nur fragen, wenn sie an einem anderen Rechner erzeugt wurde"),
("Einrichtung beim Start prüfen","Ja","Ja = beim Start still prüfen (Ordner, Backend, Verweise, Lizenz, Stammdaten), Meldung nur bei Fehlern; Nein = nur über die Schaltfläche Einrichtung prüfen"),
("Musterrechnungen-Ordner","","Nur Betreuung: Ordner mit Musterrechnungen für den Selbsttest (Makro <Produkt>_Selbsttest), Ergebnis im Blatt Selbsttest, Erwartung.csv im selben Ordner"),
("Mandatsreferenz aus Kundennummer","","Ja = bei Lastschrift-Kondition ohne Mandat auf der Rechnung ist die Kundennummer die Mandatsreferenz (BT-89), Einzugsdatum wird berechnet. Leer/Nein = aus"),
("Lastschrift Einzug nach (Tagen)","","Einzugsdatum = Rechnungsdatum + Tage (nur mit Mandatsreferenz aus Kundennummer). Leer = 5; ein längeres Zahlungsziel der Kondition hat Vorrang"),
("Kunden-IBAN bei Lastschrift","","Meldung, wenn bei einem Lastschrift-Kunden die Kunden-IBAN (Blatt Empfaenger) fehlt: leer oder Info = nur Info im Protokoll (E-Rechnung bleibt gültig), Warnung = Warnung")]
EINST+=[("Empfänger sortieren nach","Kundennummer","Reihenfolge im Blatt Empfaenger beim Laden aus der Datenbank. Kundennummer (Standard) = nach Kundennummer, reine Ziffern als Zahl (9999 vor 12031); Name = nach Name, bei gleichem Namen nach Kundennummer; Eingabe = Reihenfolge der Erfassung"),
       ("Pfandartikel sortieren nach","Leergutnummer","Reihenfolge im Blatt Pfandartikel beim Laden aus der Datenbank. Leergutnummer (Standard) = nach Leergut-Nr., reine Ziffern als Zahl; Bezeichnung = nach Bezeichnung, bei gleicher Bezeichnung nach Leergut-Nr.; Eingabe = Reihenfolge der Erfassung"),
       ("Zahlungskonditionen sortieren nach","Zahlungsziel","Reihenfolge im Blatt Zahlungskonditionen beim Laden aus der Datenbank. Zahlungsziel (Standard) = nach Zahlungsziel in Tagen, bei gleichem Ziel nach Bezeichnung; Bezeichnung = nach Bezeichnung; Eingabe = Reihenfolge der Erfassung"),
       ("Einstellungen sortieren nach","Einstellung","Reihenfolge im Blatt Einstellungen beim Laden aus der Datenbank. Einstellung (Standard) = alphabetisch nach Einstellung, bei gleichem Namen zuerst die Zeile für alle Plätze, dann nach Arbeitsplatz; Eingabe = Reihenfolge der Erfassung")]
EINST+=[("Meldung nach E-Rechnung erzeugen","","Ja = nach jeder erzeugten E-Rechnung eine Meldung (OK klicken). Leer/Nein = keine Meldung, nur Statusleiste und Protokoll")]
EINST+=[("Stapel max. Rechnungen","","Höchstzahl Rechnungen (Zeilen im Stapelfenster) ohne Rückfrage, egal ob aus mehreren abgelegten Dateien, einer Sammeldatei (XL2E) oder einer Spool-Datei (TXT2E). Bei mehr fragt das Programm, ob alle übernommen werden (nie abgeschnitten). Leer = Wert der alten Zeile 'Stapel max. Dateien', sonst 50")]
EINST+=[("Stapel anhängen bis","5","Bei offenem Stapelfenster wird eine einzelne Datei angehängt; eine Datei mit mehreren Rechnungen (Spool-Datei TXT2E, Sammeldatei XL2E) nur, wenn sie höchstens so viele Rechnungen enthält, sonst neuer Stapel. 0 = nur Dateien mit einer Rechnung anhängen. Leer = 5")]
if BRIEF:
    EINST=[e for e in EINST if e[0] not in ("pdftotext-Pfad","Layout","Layout-Variante","Textdatei behalten")]
    EINST=[(a,{"Eingangsordner":r"C:\Rechnungen\BSI-Spool" if TXT else r"C:\Rechnungen\BSI-Excel"}.get(a,b),
            {"Eingangsordner":"Ordner mit den BSI-Druckdateien (Spool, z. B. L400_...)" if TXT else "Ordner mit den BSI-Excel-Rechnungen"}.get(a,c)) for a,b,c in EINST]
    if XL:
        EINST+=[("Quellblatt","PA400_00","Blatt der Excel-Rechnung; fehlt es, gilt das erste Blatt"),
                ("Rechnungshinweise","","Text unter der Rechnung im PDF, z. B. Eigentumsvorbehalt. | trennt Zeilen, **Wort** = fett. Leer = keiner")]
    EINST+=[
            ("Briefkopf","Ja","Ja = Absender, Logo, Register und Bank aus den Stammdaten in Kopf- und Fußzeile des PDF"),
            ("Briefkopf-Logo","","Logo für die Kopfzeile, z. B. C:\\XL2E\\logo_hoch.png (PNG oder JPG)"),
            ("Briefpapier-Vorlage","","Excel-Vorlage (.xltx) mit dem Briefpapier als Kopfzeilen-Grafik (Seite 1 / Folgeseiten), z. B. \\\\server\\XL2E\\Briefpapier_Brauerei.xltx. Gesetzt = PDF nach dieser Vorlage, Briefkopf und Briefkopf-Logo werden dann nicht genutzt"),
            ("Briefpapier-Ränder (mm)","","links;rechts;oben;unten in mm für die Rechnung auf dem Briefpapier, leer = "+("14;20;30;45" if TXT else "25;20;30;29")),
            ("Briefpapier-Anschrift ab (mm)","","Oberkante der ersten Anschriftzeile auf Seite 1 in mm, leer = "+("55" if TXT else "57"))]
    if TXT or XL:
        EINST+=[("Briefpapier Seite 1 (PDF)","","Briefpapier als PDF (A4, RGB) für die erste Seite, z. B. \\\\server\\"+("TXT2E" if TXT else "XL2E")+"\\Programm\\Briefpapier_Seite1.pdf. Gesetzt = Excel erzeugt die Rechnung ohne Briefpapier, qpdf legt das Briefpapier darunter (Vorrang vor Briefpapier-Vorlage)"),
                ("Briefpapier Folgeseiten (PDF)","","Briefpapier als PDF für Seite 2 und folgende; leer = Folgeseiten ohne Briefpapier"),
                ("qpdf-Pfad","","Pfad zu qpdf.exe; leer = Ordner qpdf\\bin neben der Programmmappe")]
    if TXT:
        EINST+=[("Vermerk PDF per Mail ausblenden","","Leer oder Ja = BSI-Vermerk \"!!! PDF-Format per mail !!!\" erscheint nicht im PDF, Nein = Vermerk bleibt sichtbar")]
for i,(a,b,c) in enumerate(EINST,2):
    ws.cell(i,1,a); x=ws.cell(i,2,b); x.fill=INP; ws.cell(i,3,c).font=Font(italic=True,color="777777")
# Arbeitsplatz: platzbezogene Werte, setzt die Starter-Mappe bei jedem Start
ws=wb.create_sheet("Arbeitsplatz")
header(ws,["Einstellung","Wert","Hinweis"],[22,60,70])
for i,(a,b,c) in enumerate([("Backend-Pfad","",f"Access-Datei mit Einstellungen, Stammdaten und Verarbeitungsprotokoll (wird beim ersten Start angelegt), z. B. \\\\SERVER\\{NAME}\\Daten\\{NAME}_Daten.accdb. Nur ein Ordner = {NAME}_Daten.accdb darin. Leer = ohne Backend, alles nur in dieser Mappe"),
                            ("pdftotext-Pfad" if not BRIEF else "","","Nur wenn auf diesem Platz abweichend; leer = Wert aus 'Einstellungen'" if not BRIEF else "")],2):
    if not a: continue
    ws.cell(i,1,a); x=ws.cell(i,2,b); x.fill=INP; x.number_format='@'; ws.cell(i,3,c).font=Font(italic=True,color="777777")
ws.cell(5,1,"Diese Werte setzt die Starter-Mappe bei jedem Start (Bereich 'Einstellung für die Programmmappe'). Sie haben Vorrang vor dem Blatt 'Einstellungen'.").font=Font(italic=True,color="777777")

ws=wb.create_sheet("Versionshistorie")
header(ws,["Version","Datum","Art","Änderung"],[10,12,16,100])
# Versionshistorie aus src/<produkt>/modProdukt.bas (Funktion Versionen), damit sie nur an einer Stelle steht
# lange Texte stehen mit Zeilenfortsetzung (" & _) im Code (VBA erlaubt max. 1023 Zeichen je Zeile)
_mp=re.sub(r'" & _\r?\n\s*"','',_mp)
HIST=[tuple(x.replace('""','"') for x in t) for t in re.findall(r'c\.Add Array\("((?:[^"]|"")*)", "((?:[^"]|"")*)", "((?:[^"]|"")*)", "((?:[^"]|"")*)"\)',_mp)]
import datetime
for i,row in enumerate(HIST,2):
    ws.cell(i,1,row[0]).number_format='@'
    tag,_,zeit=row[1].strip().partition(" ")   # ab PDF2E 1.64.2 auch mit Uhrzeit ("27.12.2026 22:40")
    d,mo,y=map(int,tag.split("."))
    if zeit:
        hh,mm=map(int,zeit.split(":")); c=ws.cell(i,2,datetime.datetime(y,mo,d,hh,mm)); c.number_format="DD.MM.YYYY HH:MM"
    else:
        c=ws.cell(i,2,datetime.date(y,mo,d)); c.number_format="DD.MM.YYYY"
    ws.cell(i,3,row[2]); ws.cell(i,4,row[3])
wb.save(out)
