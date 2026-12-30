# XL2E 1.56.18 – Excel-Rechnungen als E-Rechnung (ZUGFeRD)

> Hinweis: Die Einrichtung beim Kunden (Ordner, Starter, Backend, erster Start) beschreibt `doku/installation.md` im Repo; für XL2E gilt sie sinngemäß mit `XL2E.xlsm`, `Start.xlsm` (Produkt XL2E) und `XL2E_Daten.accdb`. Teile dieser Anleitung stammen aus 1.6.7; Briefpapier aktuell: Fiedler v6.

## Ablagefenster (ab 1.16.0)

Wie in PDF2E: Excel-Rechnung aus dem Explorer in das schwebende Fenster **„XL2E - Excel ablegen“** ziehen (erscheint nur beim Blatt Rechnung). Einmalig nötig: Verweis **Microsoft Windows Common Controls 6.0 (SP6)** (*Extras > Verweise*). Abschalten: Einstellung **Excel-Ablagefeld** = `Nein`. Fehlt das Fenster: Alt+F8 > `XL2E_AblageDiagnose` und Blatt Protokoll („Ablagefeld: …“).

Stand 17.11.2026. XL2E ist das Gegenstück zu PDF2E für Brauereien, deren BSI-Software die Rechnung als Excel-Datei ausgibt (Blatt `PA400_00`). Erster Kunde ist die Privatbrauerei Fiedler. Der Ablauf ist derselbe wie bei PDF2E: Rechnung einlesen, prüfen, E-Rechnung erzeugen, E-Mail-Entwurf.

Die Excel-Rechnung hat keinen Briefkopf, weil sie für vorgedrucktes Papier gedacht ist. XL2E erzeugt deshalb selbst ein PDF aus einer Kopie des Rechnungsblatts. Absender, Logo, Registerangaben, Steuernummer und Bankverbindung kommen aus den Stammdaten in Kopf- und Fußzeile. In dieses PDF bettet Smart Tools die E-Rechnung ein. Die Excel-Originaldatei bleibt unverändert.

## Inhalt

| Datei | Zweck |
| --- | --- |
| `XL2E.xlsx` | Arbeitsmappe ohne Makros, mit Platzhaltern in den Stammdaten |
| `src/modProdukt.bas` | **nur XL2E:** Name, Version, Dateiauswahl, PDF mit Briefkopf erzeugen |
| `src/modParserXL.bas` | **nur XL2E:** Einlese-Vorlage für das Blatt `PA400_00` |
| übrige Dateien in `src/` | gemeinsame Module, identisch mit PDF2E (Einlesen, Prüfen, Smart Tools, E-Mail, Info-Fenster `frmInfo.frm`/`.frx`, `DieseArbeitsmappe.doccls`) |
| `logo/` | Logo der Brauerei für den Briefkopf, Entwicklerlogo für das Info-Fenster |

## Diagnose und Selbsttest (ab 1.23.0)

**Diagnose exportieren** (Schaltfläche im Blatt Start, wird bei älteren Mappen beim Start ergänzt; Makro `XL2E_DiagnoseExportieren`): schreibt eine Textdatei mit Version, Excel, Bitness, Rechner, Benutzer, Ergebnis von „Einrichtung prüfen“, Einstellungen, VBA-Verweisen, Kopfdaten der letzten Rechnung und den letzten 300 Protokolleinträgen. Ohne Bank- und Kundenstammdaten. Der Kunde schickt sie per Mail.

**Selbsttest** (nur Betreuung, Makro `XL2E_Selbsttest`, keine Schaltfläche):
1. Ordner anlegen, z. B. `Musterrechnungen` im Kundenordner, und dort alle Rechnungen ablegen, an denen etwas behoben oder eingebaut wurde (BSI-Excel-Dateien).
2. Im Blatt Einstellungen die Zeile **Musterrechnungen-Ordner** mit dem Pfad füllen (fehlt sie, in Spalte A `Musterrechnungen-Ordner` und in Spalte B den Pfad eintragen).
3. Alt+F8 > `XL2E_Selbsttest`. Jede Datei wird mit dem echten Code eingelesen und geprüft (Summenabgleich mit der Rechnung), **ohne** E-Rechnung zu erzeugen. Ergebnis im Blatt **Selbsttest**.
4. Beim ersten Lauf fragt das Makro, ob die Ergebnisse als `Erwartung.csv` (im selben Ordner) gespeichert werden sollen. Nur mit Ja antworten, wenn alle Zeilen „OK“ sind. Ab dann meldet jeder Lauf Abweichungen bei RechNr, Netto, MwSt, Brutto, Positionenzahl und Prüfergebnis. Neue Dateien werden beim nächsten Lauf angehängt. Zum Neuaufbau `Erwartung.csv` löschen.

Wie beim normalen Einlesen legt der Selbsttest neue Empfänger, Pfandartikel und Zahlungskonditionen an (bei Mehrplatz im Backend). Deshalb nur Musterrechnungen desselben Kunden verwenden.

**Einrichtung prüfen** meldet außerdem eine Internet-Markierung (Mark of the Web) der Mappe und der eingestellten Dateien, z. B. nach Kopie per TeamViewer. Ein von Access gesperrtes Backend wird mit klarer Meldung benannt (DAO-Fehler 3006, 3045, 3050, 3051, 3734 usw.). Unsicher: Ob VBA den Datenstrom `Zone.Identifier` auf jedem System lesen kann, ist nicht in Excel getestet; geht es nicht, entfällt der Hinweis still.

## Anwenderhilfe (ab 1.8.1)

Im ZIP liegt `Anwenderhilfe_XL2E_<Version>.pdf` für die Sachbearbeiter: welche Blätter und Spalten wofür auszufüllen sind und welche Angaben REWE, EDEKA, G5-Händler, Getränke Hoffmann und Getränke Ziegler verlangen. Update auf 1.8.1 bzw. 1.8.2: nur VbaSync „Alle importieren“ (neue Versionsnummer), sonst nichts.

## Update auf 1.6.x (PDF/A-Korrektur, Registerangaben)

1. VbaSync „Alle importieren“ aus `src`. **Neu ist das Modul `modPdfA.bas`.** Kompilieren.
2. Blatt „Brauerei“: Zeilen **Registernummer** und **Geschäftsführer** füllen. Optional neue Zeilen **Sitz** (leer = Ort) und **Registerangaben** (ersetzt den ganzen Text). Daraus entsteht der Freitext mit Code REG (BT-22) in der E-Rechnung.
3. Die PDF/A-Korrektur nach dem Speichern ist automatisch an (Einstellung **PDF/A-Korrektur** = `Nein` schaltet sie ab). Einzelheiten in der PDF2E-Anleitung.

## Einrichtung (ca. 15 Minuten)

1. **Mappe vorbereiten:** `XL2E.xlsx` öffnen und als **Excel-Arbeitsmappe mit Makros (.xlsm)** speichern.
2. **Smart-Tools-Verweis:** VBA-Editor (Alt+F11) > *Extras > Verweise* > **SmartTools E-Rechnung-Bibliothek** anhaken. Ohne diesen Verweis lässt sich das Projekt nicht kompilieren.
3. **Module importieren:** Mit VbaSync „Alle importieren“ aus dem Ordner `src`. Das übernimmt alle `.bas`-Module, das Info-Fenster `frmInfo.frm` (mit `.frx`) und den Code für *DieseArbeitsmappe*.
4. Ohne VbaSync: *Datei > Datei importieren* für alle `.bas` und `frmInfo.frm`; den Inhalt von `DieseArbeitsmappe.doccls` per Doppelklick auf *DieseArbeitsmappe* einfügen.
5. Blatt **Pfandartikel**: entsteht beim ersten Einlesen. Dort die GTIN der Leergutartikel eintragen, wenn ein Empfänger sie verlangt (z. B. EDEKA).
6. *Debuggen > Kompilieren VBAProject*. Es dürfen keine Fehler erscheinen.
7. **Stammdaten** pflegen. Alle mit PLATZHALTER markierten Werte durch die echten ersetzen:
   - Blatt „Brauerei“: USt-IdNr., Steuernummer, Registernummer, GLN falls vorhanden
   - Blatt „Bankkonten“: echte IBAN und BIC, Standardkonto mit `x`
   - Blatt „Zahlungskonditionen“: Standard mit `x`
8. **Einstellungen:**
   - Eingangsordner (Excel-Rechnungen) und Ausgabeordner
   - **Briefkopf-Logo**: Pfad zum Logo, z. B. `C:\XL2E\fiedler_logo_hoch.png`
   - **Briefpapier-Vorlage** (ab 1.7.0, empfohlen): Pfad zur Excel-Vorlage mit dem Briefpapier, siehe „Briefpapier als Excel-Vorlage“
   - **Sammelkundennummern**: vorbelegt mit `12100`
   - E-Rechnung-Adapter: `SMARTTOOLS` (oder `STUB` für einen Testlauf ohne E-Rechnung)
   - Firma, Kontakt und Logos für das Info-Fenster wie bei PDF2E
9. Alt+F8 > `XL2E_Einrichten` einmal ausführen. Es legt die Schaltflächen *Excel einlesen*, *Prüfen*, *E-Rechnung erzeugen*, *E-Mail erstellen* und *Info* an.
10. Speichern, schließen, neu öffnen.

Solange Platzhalter in den Stammdaten stehen, bricht die Prüfung mit Smart Tools ab. Im Testmodus STUB erscheint nur eine Warnung.

## Was XL2E aus der Excel-Rechnung liest

| Angabe | Quelle im Blatt `PA400_00` |
| --- | --- |
| Kundennummer, Rechnungsnummer, Datum | Zeile unter „Kun-Nr.“ (Spalten I und K) |
| Anschrift | Spalte D oberhalb der Kopfzeile |
| Lieferschein und Datum | Zeile „Lieferschein: … vom …“ |
| Lieferort | Zeile „Lieferort: …“, falls vorhanden |
| Positionen | ab „Art-Nr“: Art-Nr., Bezeichnung, Ka/Fa, Liter, Preis, Betrag |
| Pfand | „LEERGUT-KONTO“: geliefert und zurück je Gebinde, mit Pfandsatz |
| Summen zum Abgleich | Warenwert, Zwischensumme inkl. Pfand, MwSt-Satz und -Betrag, Rechnungsbetrag |

Besonderheiten:

- **Fassbier** wird je Hektoliter berechnet. XL2E erkennt das am Betrag (Liter / 100 × Preis) und übergibt die Menge in hl (Einheit HLT), z. B. 0,3 hl bei einem 30-Liter-Fass.
- **Pfand** steht wie von REWE verlangt getrennt: Lieferung mit positiver, Rücknahme mit negativer Menge. Einstellung „Pfand aufteilen“ = Nein fasst sie zur Differenz zusammen.
- **Zeilen „Leergutrückgabe:“** im Positionsteil sind nur Hinweise. Das Pfand kommt ausschließlich aus dem Leergutkonto.
- **Nachlässe** (negativer Betrag ohne Artikelnummer) werden als Abschlag übernommen.

## Interne Belege, Sofortrechnungen, Behörden (ab 1.42.0, Fiedler)

- **Interne Belege** (Abfüllung, Untergang, Vernichtung, Haustrunk, eigene Halle, Barverkauf-Tagesbeleg „nicht versenden“): Kundennummern im Blatt „Einstellungen“ unter **Kundennummern ohne E-Rechnung** eintragen, Fiedler: `1-5; 10000`. Einlesen klappt auch ohne Anschrift mit PLZ, Prüfen meldet „keine E-Rechnung nötig (interner Beleg)“, keine Datei, keine Mail.
- **Sofortrechnungen** (Programm 200): Steht in Spalte B eine andere Nummer als die Lieferscheinnummer, ist es die Auftragsnummer. Sie geht als Freitext in die E-Rechnung („Lieferschein: 523 vom 30.11.2026 (Auftrag 16121)“).
- **SEPA-Basislastschrift nach n Tagen**: Zahlungsziel und Einzugsdatum = Rechnungsdatum + n.
- **Behörden**: Leitweg-ID im Blatt „Empfaenger“ in die Spalte **ZR-Nummer** (z. B. Landratsamt Annaberg-Buchholz `14521-LK01-48`). Die Prüfziffer wird geprüft; die ID geht als Käuferreferenz (BT-10) in die ZUGFeRD-Datei. Im Blatt „Brauerei“ Kontakt Name, Telefon und E-Mail füllen.

## Lieferort im Text, Transportkosten, Sonderpositionen (ab 1.43.0, Fiedler)

- **Lieferort als Textzeile** unter der Rechnung wird erkannt in den Formen `Name, Straße`, `Name PLZ Ort, Straße`, `Name Straße` (ohne Komma, Straße endet auf „Str.“, „straße“, „platz“, „weg“ …) und `GLN … Straße PLZ Ort`. Eine GLN oder ILN in der Zeile (13 Ziffern, auch mit Leerzeichen) wird zur Warenempfänger-GLN (BT-71) und hat Vorrang vor dem Blatt „Lieferorte“. Fehlt der Name, gilt der Kundenname. Ohne PLZ ist das letzte Wort des Namens der Ort.
- **Transportkosten / Kasten** (Spalte J „Ka“): Menge × Satz je Kasten, als eigene Position.
- **Zusatz in Spalte F** (z. B. „Vergütungssortiment“) steht nur noch im Protokoll, nicht in der Bezeichnung der E-Rechnung.
- **Menge in Spalte Liter** mit Preis je Einheit (Lauge, Treber) und **Menge in Spalte Flaschen** (Glas-Bruch) werden ohne Warnung übernommen. Einheit Liter, wenn die Bezeichnung „Liter“/„Ltr“ enthält, sonst Stück; Glas-Bruch in Flaschen.

## Sammeldatei (mehrere Rechnungen in einer Excel-Datei)

Ab XL2E 1.51.0. Die BSI-Software kann mehrere Rechnungen in eine Excel-Datei schreiben (Zeitraum oder Bereich von Rechnungsnummern). XL2E erkennt das beim Einlesen oder Ablegen am Kopf „Kun-Nr. RechNr“, teilt die Datei in `%TEMP%\XL2E\<Dateiname>\RE_<Nr>.xlsx` auf (Kopie des Blatts, Zeilen der anderen Rechnungen gelöscht) und öffnet das Stapelfenster. Code: `modSammel`, Python-Nachbau `tests/xl_sammel_test.py`.

- Neue Rechnung: neuer Kopf nach einer Summenzeile (RECHNUNGSBETRAG, MINUS-RECHNUNGSBETRAG, GUTSCHRIFT) oder Wechsel der Rechnungsnummer. Sonst Folgeseite (ÜBERTRAG).
- Kopien werden übersprungen: Vermerk „Duplikat“/„Kopie“ im Kopf oder gleiche Nummer mit gleichem Inhalt. Rechnungen/Gutschriften ohne Nummer bleiben (Frank, 16.12.2026).
- Grenze: Einstellung „Stapel max. Rechnungen“ (leer = alte Zeile „Stapel max. Dateien“, sonst 50); darüber Rückfrage, nie Abschneiden.

## Sammelkundennummern

Unter der Kundennummer 12100 rechnet die Brauerei viele verschiedene Kunden ab. Bei Nummern aus der Einstellung **Sammelkundennummern** legt XL2E im Blatt „Empfaenger“ je Kunde einen eigenen Eintrag an. Der Schlüssel lautet `Kundennr. / Name / PLZ`. E-Mail-Adresse, Bankkonto und Zahlungskondition lassen sich so je Kunde hinterlegen.

## E-Mail-Versand

Wie bei PDF2E (siehe dort): Outlook-Entwurf mit der E-Rechnung als Anhang, Texte im Blatt „Mailvorlage“. Der Absender ist im Feld **Absenderkonto** wählbar, auch ein gemeinsames Postfach wie `rechnung@firma.de` (Recht „Senden als“ nötig).

## Briefkopf im PDF

| Bereich | Inhalt |
| --- | --- |
| Kopfzeile links | Name (fett), Straße, PLZ Ort, Telefon, E-Mail, Internet |
| Kopfzeile rechts | Briefkopf-Logo, 2,2 cm hoch |
| Fußzeile links | Name, Geschäftsführer, Registernummer |
| Fußzeile Mitte | USt-IdNr., Steuernummer, Seitenzahl |
| Fußzeile rechts | Bankverbindung der Rechnung (Bezeichnung, IBAN, BIC) |

Einstellung „Briefkopf“ = Nein lässt Kopf- und Fußzeile so, wie sie in der Excel-Datei eingestellt sind. Die Ränder sind auf oben 3,6 cm und unten 2,4 cm gesetzt, die Breite wird auf eine Seite angepasst.

## Briefpapier als Excel-Vorlage (ab 1.7.0)

Ist die Einstellung **Briefpapier-Vorlage** gesetzt, erzeugt XL2E das PDF aus einer neuen Mappe nach dieser Vorlage. Die Mappe bekommt den Inhalt der BSI-Rechnung: Werte, Formate, Spaltenbreiten, Zeilenhöhen, Druckbereich und manuelle Seitenumbrüche. Das Briefpapier kommt aus der Vorlage. Ab 1.21.0 richtet XL2E die Rechnung selbst auf dem Briefpapier aus: Ränder, Anschrift im Fensterbereich, Verkleinerung auf die Breite zwischen den Rändern (Euro-Spalte eingeschlossen). Die Ränder der Vorlage spielen keine Rolle mehr. Briefkopf und Briefkopf-Logo werden dann nicht genutzt. Fehlt die Datei, setzt XL2E den Briefkopf wie bisher als Text und schreibt eine Warnung ins Protokoll.

**Vorlage einmalig von Hand anlegen.** Excel übernimmt das Bild der ersten Seite per VBA nicht (Test 27.11.2026), von Hand eingefügt aber schon.

1. Neue leere Mappe, *Seitenlayout* → *Seite einrichten* → *Ränder*: **Kopfzeile 0**. Die übrigen Ränder setzt XL2E. In A1 und A100 ein x eintragen, damit es zwei Seiten gibt (am Ende wieder löschen).
2. In die Kopfzeile klicken, im Register *Kopf- und Fußzeile* **Erste Seite anders** anhaken.
3. Seite 1, mittlere Kopfzeile: *Grafik* → `Briefpapier_Fiedler_Seite1_v6.png`. *Grafik formatieren*: Seitenverhältnis sperren aus, Höhe 29,7 cm, Breite 21 cm (bei Zoll: 11,69 × 8,27), Skalierung danach prüfen. Ein zu großes Bild ragt über die Seite, die untere Zeile der Fußzeile fehlt dann.
4. Seite mit Zeile 100, mittlere Kopfzeile: *Grafik* → `Briefpapier_Fiedler_Folgeseite_v6.png`. Die Größe dieses Bildes setzt XL2E beim Erzeugen selbst auf A4.
5. *Speichern unter* → Dateityp **Excel-Vorlage (*.xltx)**, z. B. `Briefpapier_Fiedler.xltx`, bei mehreren Plätzen im Netzlaufwerk neben dem Backend.
6. Im Blatt „Einstellungen“ die Zeile **Briefpapier-Vorlage** mit dem Pfad füllen. Fehlt die Zeile (Mappe aus einer Version vor 1.7.0), in Spalte A `Briefpapier-Vorlage` und in Spalte B den Pfad eintragen.

**Lage der Rechnung (ab 1.21.0).** Zwei optionale Zeilen im Blatt „Einstellungen“, leer = Vorgabe für das Briefpapier-Muster:

| Einstellung | Vorgabe | Bedeutung |
| --- | --- | --- |
| Briefpapier-Ränder (mm) | `25;20;30;29` | links;rechts;oben;unten. Links = Textkante des Briefpapiers (leere Spalte A ragt in den Rand), unten = über der Fußzeilenlinie (im PDF bei 271 mm), oben = Beginn auf Folgeseiten unter deren Kopflinie |
| Briefpapier-Anschrift ab (mm) | `57` | Oberkante der ersten Anschriftzeile auf Seite 1, unter der Rücksendezeile (Excel setzt das Bild rund 4 mm tiefer als entworfen). XL2E setzt dafür die Höhe von Zeile 1 und rückt die Anschrift an den linken Textrand |

Fehlen die Zeilen, gelten die Vorgaben. **Mehrseitige Rechnungen (ab 1.22.0):** Die Seitenumbrüche der BSI-Datei bleiben (ÜBERTRAG am Seitenende und -anfang). Jede BSI-Seite wird so weit verkleinert, dass sie auf eine Briefpapier-Seite passt; alle Seiten haben dieselbe Größe. Die auf Folgeseiten wiederholte Anschrift und „RECHNUNG“ blendet XL2E aus, „Blatt“, Kun-Nr-Kasten und Spaltenköpfe bleiben. Ist die Rechnung breiter als der Platz zwischen den Rändern, verkleinert XL2E sie (Info im Protokoll), vergrößert aber nie. Die Bildgröße der Folgeseiten setzt XL2E auf A4; das Bild skaliert nicht mehr mit der Rechnung mit.

## Test mit den Mustern

Die Auswertungslogik ist an drei Musterrechnungen gegengeprüft (Python-Nachbau `tests/xl_parser_test.py`). Warenwert, Pfand, Zwischensumme, MwSt und Rechnungsbetrag stimmen jeweils überein:

| Rechnung | Kundennr. | Besonderheit |
| --- | --- | --- |
| 2602271 | 11104 | Lieferort Reichenbrand, 1,5 hl Fassbier |
| 2602256 | 12100 (Sammelkunde) | Kasten, Fass und Einzelflaschen gemischt |
| 2602274 | 12100 (Sammelkunde) | drei Fassgrößen (20, 30, 50 Liter) |

Vorschlag für den ersten Test in Excel: Adapter `STUB`, Muster 2602271 einlesen, prüfen, *E-Rechnung erzeugen*. Dann das PDF ansehen (Briefkopf, Seitenumbruch) und die Datei `.daten.xml` kontrollieren. Danach die Platzhalter ersetzen, Adapter `SMARTTOOLS`, erneut erzeugen.

## Noch nicht getestet

- Der VBA-Code von XL2E ist noch nicht in Excel gelaufen. Gegengeprüft ist nur die Einleselogik, mit dem Python-Nachbau.
- Das Aussehen des Briefkopfs ist ungeprüft: Länge der Kopf- und Fußzeilentexte (Excel erlaubt rund 255 Zeichen je Abschnitt), Logogröße, Abstand zum Rechnungsinhalt.
- Ein `&` in Name oder Bankbezeichnung wird in Kopf- und Fußzeile als Steuerzeichen gelesen. Falls nötig, in den Stammdaten `&&` schreiben.

## G5-Empfänger (ab 1.2.0)

Wie in PDF2E (siehe dort „G5-Empfänger“): `G5` in der Spalte Vorgaben, ZR-Nummer in der Spalte ZR-Nummer des Blatts „Empfaenger“, G5-Lieferantennummer im Blatt „Einstellungen“. Beim ersten Start stellt das Programm das Backend auf Schema-Version 2 um; dabei dürfen keine anderen Plätze geöffnet sein.

## GLN von Brauerei und Lieferort (ab 1.4.0)

Wie in PDF2E: eigene GLN im Blatt „Brauerei“ (Zeile GLN), GLN je Lieferort im Blatt „Lieferorte“, das beim Einlesen automatisch gefüllt wird. Ab 1.5.0 zusätzlich eine Standard-Warenempfänger-GLN je Kunde im Blatt „Empfaenger“ (Spalte Warenempfänger-GLN); die GLN im Blatt „Lieferorte“ hat Vorrang. Backend Schema-Version 4. Ab 1.8.0 zusätzlich Käufer-GLN je Kunde (Blatt „Empfaenger“, Spalte Käufer-GLN, BT-46), Name des Warenempfängers aus dem Blatt „Lieferorte“ (Spalte Name) und Ortsteil-Zeile („OT …“) als Adresszusatz statt im Namen; Backend Schema-Version 5 (vorher alle Plätze schließen).

## Bekannte Grenzen

- Ein MwSt-Satz je Rechnung. Bei mehreren Sätzen muss der Satz je Position von Hand eingetragen werden.
- Nur ein Lieferschein je Rechnung wird übernommen.
- Bestellnummer, Kostenstelle und Konditionsschlüssel für REWE stehen nicht in der Excel-Rechnung und werden noch nicht übergeben.
