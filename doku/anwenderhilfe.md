<!--
Quelle der Anwenderhilfe (PDF) für PDF2E, XL2E und TXT2E.
Daraus erzeugt doku/anwenderhilfe_pdf.py je Produkt Anwenderhilfe_<PRODUKT>_<VERSION>.pdf;
vorlage/pakete.py legt sie in jedes ZIP. tests/anwenderhilfe_test.py prüft, dass alle
Blätter, Spalten, Vorgaben und Felder aus dem Code hier vorkommen.

Erlaubt: # / ## / ### Überschriften, Absätze, "- " Aufzählungen, "1. " Nummern,
Pipe-Tabellen, **fett**, `Code`. {PRODUKT}, {VERSION}, {STAND} werden ersetzt.
Abschnitte nur für ein Produkt: Zeile "<!-- nur pdf2e -->", "<!-- nur xl2e -->" bzw. "<!-- nur txt2e -->" bis "<!-- ende -->";
für mehrere Produkte die Namen hintereinander, z. B. "<!-- nur xl2e txt2e -->".
Bei jeder neuen Funktion, die Anwender betrifft, hier mitpflegen.
-->
# Anwenderhilfe {PRODUKT}

## Was trage ich wo ein?

Die meisten Angaben kommen aus der Rechnung selbst. Von Hand gepflegt werden nur Stammdaten, die nicht auf der BSI-Rechnung stehen: einmal für die Brauerei und einmal je Kunde mit besonderen Vorgaben (Getränke Hoffmann, REWE, EDEKA, G5-Händler).

Konkrete Nummern in den Beispielen stammen von der Krug-Bräu.

> **Wichtig bei SEPA-Lastschrift:** Für jeden Kunden, bei dem die Brauerei abbucht, im Blatt Empfaenger die **Kunden-IBAN** eintragen (einmalig, gesammelt auch per Empfänger-Import). Ohne sie fehlt in der E-Rechnung die maschinenlesbare Zahlungsart Lastschrift (BG-16). Die E-Rechnung bleibt trotzdem gültig (ZUGFeRD EN16931); „Prüfen“ schreibt einen Hinweis (Info) ins Protokoll. Wer die IBAN verbindlich pflegen will, stellt im Blatt Einstellungen „Kunden-IBAN bei Lastschrift“ auf `Warnung`; dann wird die Rechnung im Stapel orange markiert.

Fasst eine Rechnung mehrere Lieferscheine zusammen, stehen alle mit Nummer und Liefertag im Feld **Lieferscheine** des Blatts Rechnung und als Freitext in der E-Rechnung (z. B. für das Hauptzollamt). Das ist normal und keine Warnung, das Protokoll vermerkt es nur als Info.

<!-- nur xl2e -->
Der Satz „Es bestehen Vereinbarungen, aus denen sich nachträgliche Minderungen des Entgeltes ergeben können.“ geht als Hinweis zu Entgeltminderungen in die E-Rechnung (Feld **Hinweis Entgeltminderung**).
<!-- ende -->

## Ablauf einer Rechnung

<!-- nur pdf2e -->
1. **PDF einlesen** und die BSI-PDF auswählen. Schneller: die PDF aus dem Explorer in das kleine Fenster **„PDF2E - PDF ablegen“** ziehen, das über dem Blatt Rechnung schwebt (verschiebbar). Dann liest PDF2E sie genauso ein und prüft sie. Mehrere PDFs auf einmal ablegen: PDF2E prüft alle vorab und öffnet das **Stapelfenster** (siehe unten); im Blatt Rechnung steht dann die erste. Fehlt das Fenster, geht es nur über die Schaltfläche (auf diesem PC nicht verfügbar). Die Dateiauswahl öffnet den Ordner, aus dem zuletzt eine Datei gewählt wurde (je PC und Windows-Benutzer). Nur beim ersten Mal oder wenn es diesen Ordner nicht mehr gibt, startet sie im Eingangsordner aus den Einstellungen.
<!-- ende -->
<!-- nur xl2e -->
1. **Excel einlesen** und die BSI-Excel-Rechnung auswählen. Schneller: die Excel-Datei aus dem Explorer in das kleine Fenster **„XL2E - Excel ablegen“** ziehen, das über dem Blatt Rechnung schwebt (verschiebbar). Dann liest XL2E sie genauso ein und prüft sie. Mehrere Excel-Dateien auf einmal ablegen: XL2E prüft alle vorab und öffnet das **Stapelfenster** (siehe unten); im Blatt Rechnung steht dann die erste. Enthält eine Excel-Datei mehrere Rechnungen (**Sammeldatei**), teilt XL2E sie auf und öffnet ebenfalls das Stapelfenster (siehe Sammeldatei). Fehlt das Fenster, geht es nur über die Schaltfläche (auf diesem PC nicht verfügbar). Die Dateiauswahl öffnet den Ordner, aus dem zuletzt eine Datei gewählt wurde (je PC und Windows-Benutzer). Nur beim ersten Mal oder wenn es diesen Ordner nicht mehr gibt, startet sie im Eingangsordner aus den Einstellungen.
<!-- ende -->
<!-- nur txt2e -->
1. **Spool einlesen** und die BSI-Druckdatei auswählen (Dateiname z. B. `L400_…`, meist ohne Endung). Schneller: die Datei aus dem Explorer in das kleine Fenster **„TXT2E - Spool ablegen“** ziehen. Enthält die Datei nur eine Rechnung, geht es wie gewohnt weiter. Enthält sie mehrere, prüft TXT2E alle vorab und öffnet das **Stapelfenster** (siehe unten); im Blatt Rechnung steht dann die erste Rechnung. Sind es mehr Rechnungen, als die Einstellung **Stapel max. Rechnungen** erlaubt (leer = 50), fragt TXT2E vorher, ob alle übernommen werden. Ist das Stapelfenster schon offen und enthält die Datei höchstens so viele Rechnungen wie die Einstellung **Stapel anhängen bis** (leer = 5), werden sie an den Stapel angehängt; sonst ersetzt die Datei den Stapel. Die Dateiauswahl öffnet den Ordner, aus dem zuletzt eine Datei gewählt wurde (je PC und Windows-Benutzer). Nur beim ersten Mal oder wenn es diesen Ordner nicht mehr gibt, startet sie im Eingangsordner aus den Einstellungen.
<!-- ende -->
2. Blätter Rechnung und Positionen ansehen. Ein Doppelklick auf **Quelldatei** oder **Ausgabedatei** öffnet die Datei. Gelb hinterlegte Felder lassen sich ändern (z. B. Zahlungskondition, Bankkonto).
3. **Prüfen** drücken. Der Status im Blatt Rechnung muss „OK“ zeigen. Warnungen und Fehler stehen im Blatt Protokoll, jeweils mit dem Hinweis, wo etwas nachzutragen ist.
4. **E-Rechnung erzeugen.** Die E-Rechnung (PDF mit eingebettetem XML) liegt danach im Ausgabeordner.
   Mit **E-Rechnung anzeigen** öffnet sich die erzeugte Datei im PDF-Programm.
5. **E-Mail erstellen.** Outlook öffnet einen Entwurf mit der E-Rechnung als Anhang. Fehlt beim Kunden eine gültige E-Mail-Adresse, kommt vorher ein Hinweis (im Blatt Empfaenger eintragen) mit der Frage, ob der Entwurf trotzdem erstellt werden soll. Empfänger und Absender („Von“) kontrollieren, dann selbst senden.
6. Bei mehreren Rechnungen im Stapelfenster **Nächste Rechnung** drücken und mit Schritt 2 weitermachen, bis alle Rechnungen grün sind.

**Graue Schaltflächen:** Was für die eingelesene Rechnung nicht sinnvoll ist, ist grau und reagiert nicht (Blatt Start, Blatt Rechnung und Stapelfenster). Maßgeblich ist das Ergebnis der letzten Prüfung.

| Schaltfläche | aktiv, wenn … |
| --- | --- |
| Prüfen | eine Rechnung eingelesen ist |
| E-Rechnung erzeugen | die Prüfung keine Fehler meldet. Warnungen sperren nicht. Grau bei internen Belegen und bei Barrechnungen ohne Käufer. Nach dem Beheben eines Fehlers zuerst **Prüfen** drücken, dann wird die Schaltfläche wieder aktiv |
| E-Rechnung anzeigen | die Datei der E-Rechnung vorhanden ist, auch eine früher oder an einem anderen Platz erzeugte. Wurde die Datei gelöscht oder verschoben, bleibt die Schaltfläche grau. Eine früher erzeugte steht nach dem Einlesen auch im Feld **Ausgabedatei** |
| E-Mail erstellen | eine E-Rechnung vorhanden ist (auch eine früher erzeugte). Ausnahme Barrechnung ohne Käufer: E-Mail mit der Original-PDF. Grau bei internen Belegen und bei EDIFACT-Empfängern |

Im Stapelfenster steht unter der Liste in einer Zeile, warum eine Schaltfläche grau ist.

<!-- nur txt2e -->
### Gutschriften der Treueaktion

Die monatlichen Gutschriften für die Gratisware der Treueaktion (Excel-Datei je Händler) liest TXT2E als Textdatei:

1. Die Gutschrift in Excel öffnen, das Blatt **Gutschrift** anklicken (Excel speichert nur das aktive Blatt) und **Datei → Speichern unter → Text (Tabstopp-getrennt) (*.txt)** wählen. „Text (MS-DOS)“ und „Unicode-Text“ gehen auch, **nicht** „Formatierter Text (Leerzeichen getrennt)“ (schneidet Preise ab).
2. **Spool einlesen** und die `.txt`-Datei auswählen (oder ins Ablagefenster ziehen). TXT2E erkennt die Gutschrift am Aufbau (Spaltenkopf „Artikel … Preis Betrag“, Zeile „Gutschrift Nr.“). Wie jede eingelesene Datei (auch eine Spool-Datei mit nur einer Rechnung) **ersetzt** die Gutschrift **den Stapel** und steht im Stapelfenster als Stapel mit einem Eintrag; hat der alte Stapel noch Rechnungen ohne E-Rechnung, fragt TXT2E vorher nach.
3. Fehlt auf dem Beleg die **Gutschrift-Nr.**, im Blatt Rechnung ins Feld Rechnungsnummer eintragen und **Prüfen** drücken. Die Nummer darf nicht mit einer Rechnungsnummer übereinstimmen (z. B. eigener Nummernkreis mit Vorsatz `GS`).
4. Weiter wie bei einer Rechnung: Prüfen, E-Rechnung erzeugen, E-Mail erstellen.

Was TXT2E daraus macht:

- **Gutschrift nach § 14 Abs. 2 Satz 2 UStG** (Rechnungsart 389): In der E-Rechnung ist der **Händler der Verkäufer** und die Brauerei die Käuferin. Deshalb braucht der Händler im Blatt Empfaenger eine **Steuernummer** oder **USt-IdNr.** (Pflicht) und für die Überweisung seine IBAN in der Spalte **Kunden-IBAN**. Bleibt die Kunden-IBAN leer, gilt die Gutschrift als **verrechnet** (mit Rechnungen der Brauerei); das Programm meldet das nur als Info.
- Die Gutschrift enthält keine Kundennummer. TXT2E sucht den Händler deshalb über die Spalte **Name** im Blatt Empfaenger (Name genau wie auf der Gutschrift, z. B. `Sagasser Fachmarkt Nord GmbH`) und nimmt dessen **Kundennr.** aus BSI. Steht der Name mehrmals da, gilt die Zeile, in der **Steuernummer** oder **Kunden-IBAN** steht. Steht der Name gar nicht da, sucht TXT2E über die **Steuernummer** auf der Gutschrift (Spalte Steuernummer). So laufen mehrere Firmen unter einer Kundennummer, z. B. alle Sagasser-GmbHs unter 29009. Wird der Händler auch so nicht gefunden, meldet **Prüfen** einen Fehler und die Gutschrift wird nicht erzeugt: dann beim Händler im Blatt Empfaenger den Namen wie auf der Gutschrift eintragen und erneut **Prüfen** (neu einlesen ist nicht nötig).
- Artikel mit 0 Kästen entfallen. Abholvergütung, Großhandels- und Logistikvergütung, Rückvergütung und Skonto stehen im Blatt Positionen als **Nachlass**.
- Der **Leistungszeitraum** kommt aus dem Monat im Titel („… November 2026“ = 01.11.–30.11.2026, Feld Leistungszeitraum im Blatt Rechnung).
- Das PDF zeigt die Gutschrift auf dem Briefpapier, mit Gutschrift-Nr. und Leistungszeitraum.
- Die E-Mail hat einen eigenen Betreff und Text (Zeilen **Betreff Gutschrift** und **Text Gutschrift** im Blatt Mailvorlage, optional).

### Stapelfenster (mehrere Rechnungen in einer Spool-Datei)
<!-- ende -->
<!-- nur pdf2e xl2e -->
### Stapelfenster (mehrere abgelegte Dateien)

Werden mehrere Dateien auf einmal ins Ablagefenster gezogen, entsteht ein Stapel mit einer Zeile je Datei. Dateien mit anderer Endung und doppelt abgelegte Dateien werden übersprungen (die Kopfzeile des Fensters nennt sie). Mehrere auf einmal abgelegte Dateien ergeben immer einen neuen Stapel (hat der alte noch offene Rechnungen, fragt das Programm vorher). **Ist das Stapelfenster offen, wird eine einzelne Datei unten angehängt**, egal ob abgelegt oder über die Schaltfläche eingelesen; sie wird gleich geladen. Ist sie schon im Stapel, wird ihre Zeile geladen. Ist das Stapelfenster zu, wird eine einzelne Datei wie gewohnt eingelesen, ohne dass das Fenster aufgeht; **Stapel anzeigen** zeigt sie dann als Stapel mit einer Zeile. Besteht dabei noch ein richtiger Stapel (Fenster geschlossen), fragt das Programm: Ja = Stapel schließen und nur diese Datei, Nein = Datei an den Stapel anhängen. Eine Datei mit mehreren Rechnungen (Spool-Datei, Sammeldatei) wird bei offenem Fenster angehängt, wenn sie höchstens so viele Rechnungen enthält wie die Einstellung **Stapel anhängen bis** (leer = 5), sonst entsteht ein neuer Stapel. Mit **Stapel leeren** startet man mit einem leeren Fenster neu. Sind es mehr Rechnungen, als die Einstellung **Stapel max. Rechnungen** erlaubt (leer = 50), fragt das Programm, ob alle übernommen werden (OK) oder nichts eingelesen wird (Abbrechen); es wird nie abgeschnitten. Ist eine Datei keine lesbare BSI-Rechnung, wird nur ihre Zeile rot („Einlesen fehlgeschlagen“ mit Grund und Dateiname), der Stapel läuft weiter.
<!-- ende -->
<!-- nur xl2e -->
### Sammeldatei (mehrere Rechnungen in einer Excel-Datei)

Die BSI-Software kann mehrere Rechnungen in **eine** Excel-Datei schreiben, z. B. alle Rechnungen eines Zeitraums oder einen Bereich von Rechnungsnummern. Eine solche Datei einfach wie eine einzelne Rechnung einlesen (Schaltfläche **Excel einlesen** oder ins Ablagefenster ziehen). XL2E erkennt die Rechnungen am Kopf „Kun-Nr. RechNr“, legt für jede eine eigene Excel-Datei im TEMP-Ordner an (`%TEMP%\XL2E\<Dateiname>\RE_<Rechnungsnummer>.xlsx`) und öffnet das **Stapelfenster** mit einer Zeile je Rechnung. Die Sammeldatei selbst bleibt unverändert.

- Mehrseitige Rechnungen (ÜBERTRAG) bleiben zusammen.
- **Kopien** werden übersprungen (Vermerk „Duplikat“ oder „Kopie“ im Kopf, oder dieselbe Rechnung mit gleicher Nummer und gleichem Inhalt noch einmal). Das Protokoll und die Kopfzeile des Stapelfensters nennen sie.
- Rechnungen und Gutschriften **ohne Nummer** werden nicht übersprungen: Sie stehen als eigene Zeile im Stapel (Datei `RE_ohne_Nr_…`), die Prüfung meldet die fehlende Nummer.
- Werden Sammeldateien zusammen mit anderen Excel-Rechnungen abgelegt, kommen alle Rechnungen in einen gemeinsamen Stapel.
- Wurde der TEMP-Ordner zwischendurch aufgeräumt, teilt XL2E die Sammeldatei beim Laden einer Rechnung einfach erneut auf.
<!-- ende -->

Das Fenster schwebt wie das Ablagefenster über dem Blatt Rechnung und ist nur dort zu sehen; man kann im Blatt weiterarbeiten. Es zeigt je Rechnung RE-Nr., Kundennummer, Name, Betrag, das Ergebnis der Vorprüfung (Geprüft), wann die E-Rechnung erzeugt und wann der E-Mail-Entwurf erstellt wurde, und den ersten Hinweis aus der Prüfung. Die aktuelle Rechnung ist fett und mit > markiert. Nach **Prüfen** (im Blatt Rechnung oder im Fenster) wird ihre Zeile sofort nachgeführt.

**Sortieren:** Ein Klick auf eine Spaltenüberschrift (z. B. Name, Betrag oder Geprüft) sortiert die Liste nach dieser Spalte, ein zweiter Klick dreht die Reihenfolge um. Die sortierte Spalte ist mit ^ (aufsteigend) bzw. v (absteigend) markiert. Zahlen werden als Zahlen sortiert, bei **Geprüft** stehen aufsteigend erst OK, dann Warnung, dann Fehler; leere Felder stehen immer unten. **Nächste Rechnung** geht in der angezeigten Reihenfolge weiter. Ein Klick auf **Nr** stellt die ursprüngliche Reihenfolge wieder her. Die Sortierung bleibt, bis Excel geschlossen wird.

### Fenstergröße und Position

Ablagefenster und Stapelfenster lassen sich verschieben und am Rand mit der Maus größer oder kleiner ziehen. Im Stapelfenster zeigt ein kleineres Fenster weniger Zeilen (mit Scrollbalken), ein breiteres Fenster verbreitert die Spalte Hinweis. Kleiner als nötig geht nicht: Alle Schaltflächen bleiben sichtbar und mindestens 5 Zeilen der Liste. Wer ein Fenster verschoben oder seine Größe geändert hat, findet es beim nächsten Mal an derselben Stelle in derselben Größe wieder. Die Stelle gilt relativ zur linken oberen Ecke des Excel-Fensters: Wird Excel verschoben, auch auf einen anderen Bildschirm, ziehen beide Fenster nach spätestens einer Sekunde mit. Wird Excel minimiert, verschwinden sie und kommen mit Excel wieder. Das gilt je PC und Windows-Benutzer. Solange man ein Fenster nicht verändert, setzt das Programm es wie bisher neben bzw. unter die Schaltflächen. Liegt die gemerkte Stelle auf keinem Bildschirm mehr (z. B. zweiter Bildschirm abgesteckt), erscheint das Fenster wieder an der Standardposition. Zurück zur Standardposition und -größe: **Alt+F8**, Makro **…_FensterZuruecksetzen** (z. B. `PDF2E_FensterZuruecksetzen`) ausführen.

Während das Programm alle Rechnungen eines Stapels prüft (neuer Stapel, **Alle neu prüfen** oder markierte Rechnungen) oder E-Rechnungen für markierte Rechnungen erzeugt, lassen sich Stapel- und Ablagefenster schon verschieben und in der Größe ändern; solange man zieht, wartet die Prüfung. Excel selbst nimmt in dieser Zeit keine Eingaben an, die Schaltflächen im Stapelfenster sind grau und abgelegte Dateien werden nicht angenommen. Das Blatt Rechnung wird erst nach der Prüfung wieder neu angezeigt.

| Farbe | Bedeutung |
| --- | --- |
| Rot | Fehler. Erst beheben (meist Stammdaten nachtragen), dann **Prüfen** |
| Orange | Warnung. Ansehen, E-Rechnung ist möglich |
| Grün | E-Rechnung erzeugt |
| Grau | Zurückgestellt, später bearbeiten |
| Schwarz | Offen, ohne Auffälligkeit |

**Ablagefenster fehlt?** Office 2024 und Microsoft 365 sperren ab Werk ActiveX-Steuerelemente; das Ablagefenster braucht eins. Das Blatt Protokoll und **Einrichtung prüfen** nennen dann „Office sperrt ActiveX-Steuerelemente“. Abhilfe (einmal je PC und Windows-Benutzer): **Datei > Optionen > Trust Center > Einstellungen für das Trust Center > ActiveX-Einstellungen**, statt „Alle Steuerelemente ohne Benachrichtigung deaktivieren“ die zweite oder dritte Option wählen, Excel neu starten. Ohne diese Änderung geht alles weiter über die Schaltfläche zum Einlesen.

Ein **Klick** auf eine Rechnung in der Liste lädt sie ins Blatt Rechnung (Rechnung, Positionen, Protokoll). Ein **Doppelklick** öffnet zusätzlich die Datei der Rechnung: bei TXT2E die Rechnung als Textdatei im Editor, so wie sie aus der Spool-Datei herausgelöst wurde, bei PDF2E das PDF, bei XL2E die Excel-Datei.

**Mehrere Rechnungen auf einmal:** Mit **Strg+Klick** einzelne Rechnungen dazu markieren, mit **Umschalt+Klick** einen ganzen Bereich (wie im Explorer). Markierte Rechnungen werden nicht geladen. Sobald zwei oder mehr markiert sind, heißen die Schaltflächen **Prüfen (n)** und **E-Rechnung erzeugen (n)** und gelten für die markierten; die Zeile unter der Liste sagt das auch. Ein einfacher Klick auf eine Rechnung hebt die Markierung auf und lädt diese Rechnung wie gewohnt.

- **Prüfen (n)** liest die markierten Rechnungen neu ein und prüft sie. Danach steht wieder die vorher geladene Rechnung im Blatt Rechnung, eine Meldung nennt, wie viele OK sind, eine Warnung oder Fehler haben. Die Markierung bleibt, sodass man gleich **E-Rechnung erzeugen (n)** drücken kann.
- **E-Rechnung erzeugen (n)** lässt Rechnungen aus, für die es nicht geht oder nicht nötig ist: rote (Fehler), zurückgestellte, interne Belege, Barrechnungen ohne Käufer und Empfänger mit EDIFACT. Vorher fragt das Programm einmal nach, mit der Anzahl. Sind schon **erzeugte** (grüne) Rechnungen markiert, fragt es, ob sie **erneut erzeugt** werden sollen: Ja = erneut erzeugen und die vorhandene Datei ersetzen, Nein = nur die übrigen, Abbrechen = nichts. Die Frage nennt, wenn dazu schon eine E-Mail erstellt wurde (die neue Datei wird nicht automatisch verschickt) oder wenn sie an einem anderen Platz erzeugt wurde. Sind Rechnungen mit **Warnung** (orange) dabei, heißt es: Ja = auch diese erzeugen, Nein = nur die ohne Warnung, Abbrechen = nichts erzeugen. Danach läuft es ohne Meldungen je Rechnung durch; das Stapelfenster zeigt „E-Rechnung 3 von 12 …“ und lässt sich dabei verschieben, Excel ist so lange gesperrt. Am Ende kommt eine **Übersicht**: erzeugt, übersprungen mit Grund, fehlgeschlagen. Dieselbe Liste steht im Blatt Protokoll.
- **Wichtig:** Jede Rechnung wird dabei neu eingelesen. Was nur im Blatt Rechnung von Hand geändert wurde (und nicht in den Stammdaten), geht dabei verloren. Solche Rechnungen einzeln laden und erzeugen.
- Gibt es die E-Rechnung schon als Datei, obwohl die Zeile nicht grün ist, und steht die Einstellung **Rückfrage bei erzeugter Rechnung** auf Ja (bzw. Andere Plätze und sie stammt von einem anderen Platz), wird sie nicht still überschrieben, sondern übersprungen. Zum Überschreiben einzeln erzeugen.
- **E-Mails** entstehen weiter einzeln, damit jeder Entwurf angesehen wird.
- In der einfachen Liste ohne Farben (siehe unten) gibt es keine Mehrfachauswahl.

Die Schaltflächen stehen in zwei Reihen. Die obere wählt die Rechnung, die untere bearbeitet sie, sodass man das Fenster nicht verlassen muss.

| Schaltfläche | Wirkung |
| --- | --- |
| Nächste Rechnung | Lädt die nächste offene Rechnung (in der angezeigten Reihenfolge) ins Blatt Rechnung. Hat die aktuelle Rechnung noch keine E-Rechnung, fragt das Programm, ob sie zurückgestellt werden soll (Vorgabe: Nein, also anhalten) |
| Datei anzeigen | Öffnet die Datei der markierten Rechnung (wie ein Doppelklick) |
| Zurückstellen | Stellt die markierte Rechnung zurück (grau), z. B. wenn eine Angabe vom Kunden fehlt. **Nächste Rechnung** überspringt zurückgestellte; sie zählen weiter als offen. Nochmals drücken hebt es auf, ebenso das Erzeugen der E-Rechnung. Bei erledigten Rechnungen grau |
| Stapel leeren | Entfernt die Rechnungen aus dem Stapel, das Fenster bleibt offen. Sind noch Rechnungen ohne E-Rechnung dabei, fragt das Programm: Ja = alle entfernen, Nein = nur die erledigten entfernen. Danach abgelegte Dateien bilden den neuen Stapel |
| Schließen | Verbirgt das Fenster, auch beim Blatt Rechnung. Die Schaltfläche **Stapel anzeigen** im Blatt Start oder Rechnung holt es zurück |
| Alle neu prüfen | Prüft alle Rechnungen erneut, z. B. nachdem Stammdaten ergänzt wurden |
| Prüfen | Prüft die Rechnung im Blatt Rechnung, wie die Schaltfläche dort. Sind mehrere markiert: **Prüfen (n)** prüft die markierten |
| E-Rechnung erzeugen | Erzeugt die E-Rechnung der Rechnung im Blatt Rechnung, wie die Schaltfläche dort. Sind mehrere markiert: **E-Rechnung erzeugen (n)** erzeugt sie nach einer Rückfrage für alle markierten, bei denen es möglich ist |
| E-Rechnung anzeigen | Öffnet die erzeugte E-Rechnung (PDF) der markierten Rechnung, auch eine früher erzeugte. Nur aktiv, wenn die Datei vorhanden ist |
| E-Mail erstellen | Erstellt den E-Mail-Entwurf der Rechnung im Blatt Rechnung, wie die Schaltfläche dort |

Es gibt bewusst keinen Massenversand: Jede E-Mail entsteht einzeln, mit den Schaltflächen im Fenster oder im Blatt Rechnung. E-Rechnungen lassen sich für mehrere markierte Rechnungen auf einmal erzeugen (siehe oben). Wird die Mappe mit offenen Rechnungen geschlossen, fragt das Programm, ob der Stapel behalten werden soll; dann erscheint das Stapelfenster beim nächsten Start wieder. Eine neue Spool-Datei bzw. neu abgelegte Dateien ersetzen den Stapel; sind darin noch offene Rechnungen, fragt das Programm vorher nach.

Fehlt das Listenfeld auf dem PC (Windows-Bauteil MSCOMCTL), zeigt das Fenster eine einfache Liste ohne Farben; Fehler stehen dann als „FEHLER“ in der Spalte Geprüft.
<!-- nur pdf2e -->

**Barverkauf / Kleinbetrag ohne Käufer:** Steht auf der Rechnung kein Käufer und beträgt sie höchstens 250 EUR brutto, ist keine E-Rechnung nötig. Der Status zeigt dann „OK - keine E-Rechnung nötig“. „E-Rechnung erzeugen“ weist nur darauf hin. „E-Mail erstellen“ fragt, ob eine E-Mail mit der Original-PDF erstellt werden soll. Will der Kunde doch eine E-Rechnung, Name, Straße, PLZ und Ort im Blatt Rechnung eintragen und erneut prüfen.

**Beleg ohne Betrag:** Enthält ein Beleg keine berechnete Position und beträgt der Rechnungsbetrag 0,00 (z. B. es wurden nur Leihgeräte wie Biertischgarnituren zurückgenommen), ist keine E-Rechnung nötig. Der Status zeigt „OK - keine E-Rechnung nötig (Beleg ohne Betrag)“, im Stapel gilt der Beleg als erledigt. „E-Mail erstellen“ bietet die Original-PDF an.
<!-- ende -->

## Grundregeln für alle Blätter

- Neue Kunden, Lieferorte und Pfandartikel legt das Programm beim Einlesen selbst an. Man ergänzt dort nur, was fehlt.
- Leer heißt: es gilt der Standard. Nur Abweichungen eintragen.
- Bei Mehrplatzbetrieb wird jede Änderung sofort zentral gespeichert und gilt an allen Plätzen. Zeilen nur über **Rechtsklick > „Datensatz löschen (Datenbank)“** löschen. Rückgängig (Strg+Z) gibt es in diesen Blättern nicht.
- Beim Schließen fragt Excel bei Mehrplatzbetrieb (mit Datenbank) nicht mehr nach dem Speichern: alles Wichtige steht schon in der Datenbank. Nur wenn im Stapel noch Rechnungen ohne E-Rechnung stehen, fragt das Programm, ob der Stapel für den nächsten Start behalten werden soll.
- **Spaltenbreiten** in den Blättern (z. B. Empfaenger) einfach mit der Maus ziehen. Das Programm merkt sie sich je PC und Windows-Benutzer, auch nach dem Schließen und nach einem Update. Zurück zu den Standardbreiten: Makro **…_SpaltenZuruecksetzen** (z. B. `PDF2E_SpaltenZuruecksetzen`) ausführen und das Programm neu starten.
- Nach einer Änderung **Prüfen** drücken. Das Programm übernimmt nachgetragene Werte in die geöffnete Rechnung.
<!-- nur pdf2e txt2e -->
- **Rechnungen mit Spalten Flaschen und Liter:** Vergütung Flaschenbier und Skonto stehen im Blatt Positionen als Nachlass, CO2-Miete als eigene Position (Menge = Tage), Fassbier mit Menge in Hektoliter. Teilkästen (z. B. 10 Flaschen aus einem 20er-Kasten) stehen als Bruchteil (0,5). Bei PDF2E fehlt beim Lieferort die PLZ, weil sie nicht auf der Rechnung steht; TXT2E liest sie aus dem Block „Wir lieferten an:“. Steht der Name des Lieferorts auf mehreren Zeilen, setzt das Programm sie zusammen; der Ort steht rechts unter der Straße. Fehlt beim Leergut-Konto die Spalte Saldo (Barverkauf), wird das Pfand trotzdem in Lieferung und Rücknahme aufgeteilt, auch bei Einzelflaschen. Steht auf der Rechnung kein Leergut-Konto, sondern nur eine Pfandsumme, übernimmt das Programm diese als eine Position „Pfand (Saldo laut Rechnung)“.
- **Leihgeräte und Leergut ohne Betrag** (z. B. „Schanktisch 3“ mit „** leihweise / vermietet **“) kommen nicht in die E-Rechnung, sie stehen nur im Protokoll. Leihgeräte mit Mietpreis, CO2-Flaschen und fehlende Gläser sind normale Positionen, „** gratis **“ ist ein Nachlass.
- **Lieferung in ein anderes EU-Land ohne MwSt:** Steht auf der Rechnung weder MwSt noch ein Hinweis auf die Steuerbefreiung, der Empfänger sitzt aber in einem anderen EU-Land und hat eine USt-IdNr., übernimmt PDF2E die Rechnung als steuerfreie innergemeinschaftliche Lieferung und warnt im Protokoll. Bitte prüfen. Die Rechnung selbst muss den Hinweis „Steuerfreie innergemeinschaftliche Lieferung“ und beide USt-IdNrn. enthalten (§ 14a Abs. 3 UStG).
- **Barverkauf ohne Anschrift** (oben links nur „-Barverkauf-“): Die Rechnung enthält keinen Käufer. Für eine E-Rechnung Name, Straße, PLZ und Ort im Blatt Rechnung eintragen. Kleinbetragsrechnungen bis 250 € brutto und Rechnungen an Privatkunden müssen keine E-Rechnung sein (Kleinbetragsrechnung nach § 34a UStDV; die Pflicht gilt nur zwischen Unternehmen).
<!-- ende -->

## Die Blätter im Überblick

| Blatt | Was steht dort | Wann pflegen |
| --- | --- | --- |
| Brauerei | Eigene Firmendaten: Name, Anschrift, USt-IdNr., Steuernummer, Registernummer, Geschäftsführer, Kontakt, eigene GLN | Einmal bei der Einrichtung |
| Bankkonten | Konten der Brauerei. Standardkonto mit `x` | Einmal; bei neuem Konto |
| Zahlungskonditionen | Bezeichnung, Text auf der E-Rechnung, Zahlungsziel in Tagen. Standard mit `x` | Einmal; bei neuer Kondition |
| Empfaenger | Ein Eintrag je Kunde, legt das Programm selbst an | Nur bei Kunden mit Abweichungen oder Sondervorgaben |
| Lieferorte | Lieferorte (Filialen) von GLN-Kunden mit ihrer GLN, legt das Programm selbst an | Wenn eine Warenempfänger-GLN fehlt |
| Pfandartikel | Alle Leergut-Nummern aus den Rechnungen, legt das Programm selbst an | GTIN eintragen, sobald ein EDEKA-Kunde beliefert wird |
| Mailvorlage | Betreff, Mailtext, Text für REWE, CC, BCC, Signatur, Absenderkonto | Einmal; bei Änderungswunsch |
| Einstellungen | Ordner, Pfand aufteilen, G5-Lieferantennummer, REWE-Hinweistext u. a. | Einmal; meist durch den Betreuer |

### Brauerei

| Zeile | Inhalt | Pflicht? |
| --- | --- | --- |
| Name, Straße, PLZ, Ort, Land | Anschrift wie im Briefkopf | Ja, sonst Fehler beim Prüfen |
| USt-IdNr | z. B. DE132316559 | Ja |
| Steuernummer | Steuernummer der Brauerei | Empfohlen |
| Registernummer | z. B. „HRB 1273, Amtsgericht Bayreuth“ | Ja für Registerangaben (Getränke Ziegler), sonst Warnung |
| Geschäftsführer | Name der Geschäftsführung | Ja für Registerangaben, sonst Warnung |
| Sitz | Nur wenn der Sitz nicht der Ort der Anschrift ist | Nein |
| Registerangaben | Ersetzt den ganzen Registertext. Leer: Text aus Name, Sitz, Registernummer und Geschäftsführer | Nein |
| GLN | Eigene GLN der Brauerei (Lieferanten-GLN) | Für Hoffmann und REWE nötig, geht immer mit |
| Gläubiger-ID | SEPA-Gläubiger-ID der Brauerei (BT-90), für Kunden mit Lastschrift-Kondition | Nein; wird von der ersten Rechnung mit SEPA-Lastschrift übernommen |
| Kontakt Name, Telefon, E-Mail | Ansprechpartner für Rückfragen | Empfohlen; ohne Kontakt Name melden manche Prüfprogramme einen Hinweis |
<!-- nur xl2e txt2e -->
| Internet | Internetadresse für den Briefkopf | Nein |
<!-- ende -->

### Bankkonten und Zahlungskonditionen

| Blatt | Spalten | Hinweis |
| --- | --- | --- |
| Bankkonten | Bezeichnung, Kontoinhaber, IBAN, BIC, Standard (x) | Genau ein Konto mit `x`. Gibt es nur ein Konto, gilt es auch ohne `x` als Standard. Abweichendes Konto je Kunde im Blatt Empfaenger |
| Zahlungskonditionen | Bezeichnung, Text auf der E-Rechnung (BT-20), Zahlungsziel Tage, Standard (x) | Genau eine Kondition mit `x`. Abweichende Kondition je Kunde im Blatt Empfaenger |

Die Zahlungskonditionen werden nach Zahlungsziel sortiert geladen (Einstellung „Zahlungskonditionen sortieren nach“, auch `Bezeichnung`).

Steht auf der Rechnung eine SEPA-Lastschrift, übernimmt das Programm Mandatsreferenz, Gläubiger-ID und Einzugsdatum selbst. Dann entfällt die Bankverbindung in der E-Rechnung.

Enthält Bezeichnung oder Text einer Zahlungskondition das Wort **Lastschrift**, steht in der E-Rechnung die Zahlungsart SEPA-Lastschrift (59) statt Überweisung (58), ohne Bankverbindung der Brauerei. Die Gläubiger-ID kommt dann aus dem Blatt Brauerei (Zeile Gläubiger-ID). Zahlt ein Kunde per Überweisung, beim Kunden im Blatt Empfaenger eine andere Kondition eintragen.

Ist bei der Brauerei die **Kundennummer zugleich die Mandatsreferenz**, die Einstellung „Mandatsreferenz aus Kundennummer“ auf `Ja` setzen. Dann trägt das Programm bei Kunden mit Lastschrift-Kondition die Kundennummer als Mandatsreferenz ein und berechnet das Einzugsdatum: Rechnungsdatum plus „Lastschrift Einzug nach (Tagen)“ (leer = 5 Tage). Hat die Kondition des Kunden ein längeres Zahlungsziel (z. B. 10 Tage), gilt dieses. Das Einzugsdatum lässt sich im Blatt Rechnung von Hand ändern. Voraussetzung ist die **eigene Gläubiger-ID der Brauerei** (von der Deutschen Bundesbank, Form DE..ZZZ...) im Blatt Brauerei; fehlt sie, meldet die Prüfung einen Fehler.

<!-- nur pdf2e txt2e -->
Steht auf der Rechnung eine Zahlungsfrist („Rechnung wird nach 27 Tagen auch ohne Mahnung fällig“, „Zahlbar sofort“), übernimmt das Programm sie: Passt die Standard-Kondition nicht, legt es eine Kondition mit dem Text der Rechnung an (z. B. „Fällig nach 27 Tagen“) und trägt sie beim Kunden im Blatt Empfaenger ein. Steht dort schon eine andere Kondition, gilt diese, das Protokoll meldet die Abweichung. Fällig ist die Rechnung am Rechnungsdatum plus die Tage der Frist (19.10. + 27 Tage = 15.11.). Das gilt auch für „Zahlungsziel: 30 Tage, 3 % Skonto“ und „Zahlungsziel: Monatsrechnung 30 Tage, 3 % Skonto“: Die Tage zählen ab Rechnungsdatum (01.12. + 30 Tage = 31.12.). Ist der Skonto auf der Rechnung schon abgezogen, steht er nicht noch einmal als Zahlungsbedingung in der E-Rechnung. Steht ein Zahlungsziel auf der Rechnung, das das Programm nicht lesen kann, meldet das Protokoll eine Warnung; dann gilt die Kondition aus dem Blatt Empfaenger bzw. die Standard-Kondition.
<!-- ende -->

### Empfaenger

Der Schlüssel ist die Kundennummer. Bei **Sammelkundennummern** (z. B. 12100 Festlichkeiten) legt das Programm je Kunde eine eigene Zeile an, Schlüssel `Kundennr. / Name / PLZ`.

| Spalte | Inhalt | Wann ausfüllen |
| --- | --- | --- |
| Kundennr. | Schlüssel | Automatisch |
| Name | Name laut Rechnung | Automatisch |
| E-Mail Rechnung | Adresse für den E-Mail-Entwurf | Bei jedem Kunden, der per Mail bekommt |
| USt-IdNr. | Mit Länderkennzeichen, z. B. DE812706034. Keine Steuernummer, keinen Namen | Pflicht bei REWE und bei Lieferung ins EU-Ausland, sonst wenn bekannt |
| Vorgabe Bankkonto | Auswahl aus Blatt Bankkonten | Nur wenn abweichend vom Standard |
| Vorgabe Zahlungskondition | Auswahl aus Blatt Zahlungskonditionen | Nur wenn abweichend vom Standard |
| Bemerkung | Freitext | Beliebig |
| Vorgaben | Genau **ein** Wert: `REWE`, `EDEKA`, `G5`, `GLN`, `EDI` oder `GUTSCHRIFT` | Siehe „Was braucht welcher Empfänger?“ |
| ZR-Nummer | ZR-Nummer des Händlers bei der G5 (7 Ziffern, beginnt mit 27), bei Behörden die **Leitweg-ID** (z. B. `14521-LK01-48`) | Bei Vorgaben `G5`; bei Behörden, Städten und Gemeinden |
| Warenempfänger-GLN | GLN für alle Lieferungen an diesen Kunden | Wenn alle Lieferungen an denselben Ort gehen, oder als Rückfall |
| Käufer-GLN | GLN des Rechnungsempfängers, wenn sie nicht auf der Rechnung steht | Bei Getränke Hoffmann |
| Kunden-IBAN | IBAN des Kunden. Bei SEPA-Lastschrift das Konto, von dem abgebucht wird; bei Gutschriften (TXT2E, Treueaktion) das Konto des Händlers, auf das überwiesen wird (leer = Verrechnung) | Bei Lastschrift-Kunden; bei Gutschrift-Händlern |
| Steuernummer | Steuernummer des Empfängers, z. B. `212/174/00403`. Nur für Gutschriften, bei denen der Empfänger der Leistende ist (TXT2E, Treueaktion). Wird beim Einlesen von der Gutschrift übernommen, wenn das Feld leer ist | Bei Gutschrift-Händlern ohne USt-IdNr. |
| E-Mail Gutschrift | Eigene Adresse für Gutschriften (Typ 389 und 381) an diesen Empfänger, mehrere mit `;` getrennt. Leer = Gutschriften gehen an „E-Mail Rechnung“. Wird automatisch angelegt | Nur wenn Gutschriften an eine andere Adresse gehen sollen |

**Reihenfolge:** Beim Öffnen des Blatts lädt das Programm die Empfänger sortiert aus der Datenbank, standardmäßig nach Kundennummer (Einstellung „Empfänger sortieren nach“, auch `Name`). Neu angefügte Zeilen stehen bis zum nächsten Öffnen unten. Eine Sortierung mit dem Excel-Filter gilt nur bis zum nächsten Laden.

**Mit dem Excel-Filter arbeiten:** Filtern ist in allen Stammdaten-Blättern erlaubt. Werte bei gesetztem Filter bitte einzeln eingeben, nicht mehrere kopierte Zellen auf einmal einfügen: Excel schreibt dabei auch in ausgeblendete Zeilen. Solche Änderungen an ausgeblendeten Zeilen speichert das Programm nicht, es meldet das und lädt das Blatt neu. Nach dem Neuladen wendet das Programm den Filter von selbst wieder an.

**Viele Empfänger auf einmal übernehmen** (z. B. Mailadressen aus der Warenwirtschaft): Makro `<Produkt>_EmpfaengerImportieren` (Alt+F8). Es liest eine Excel-Liste, deren erste Zeile dieselben Spaltenköpfe hat wie dieses Blatt (mindestens „Kundennr.“; Reihenfolge egal, andere Spalten werden ignoriert). Neue Kundennummern werden unten angefügt. Bei vorhandenen werden nur leere Felder gefüllt; nichts wird überschrieben, abweichende Werte stehen als Warnung im Blatt Protokoll.

### Lieferorte

| Spalte | Inhalt |
| --- | --- |
| Lieferort | Schlüssel `Kundennr. / PLZ Ort, Straße`, automatisch |
| Name | Name des Warenempfängers in der E-Rechnung. Das Programm trägt beim Anlegen den Namen des Rechnungsempfängers ein; bei Hoffmann einmal anpassen |
| GLN | GLN dieses Lieferorts (Filiale), 13 Ziffern |
| Bemerkung | Freitext |
| Straße, PLZ, Ort, Land | Anschrift des Lieferorts. Beim Anlegen aus der Rechnung übernommen. Was hier gepflegt ist, gilt für alle weiteren Rechnungen an diesen Lieferort, z. B. eine PLZ, die auf der Rechnung fehlt (rot markiert) |

Zeilen entstehen bei GLN-Kunden (Vorgaben `GLN`, `REWE` oder `EDEKA`, oder eine Warenempfänger- bzw. Käufer-GLN ist eingetragen) und bei jedem Lieferort, dessen PLZ nicht auf der Rechnung steht. Fehlt die PLZ, warnt „Prüfen“, bis sie hier eingetragen ist. Welche Warenempfänger-GLN gilt: zuerst eine GLN im Rechnungstext, dann das Blatt Lieferorte, dann die Spalte Warenempfänger-GLN im Blatt Empfaenger.

XL2E liest einen Lieferort auch aus einer Textzeile unter der Rechnung, z. B. `Markgrafen 09116 Chemnitz, Zwickauer Straße 156` oder `Simmelmarkt Grüna, Chemn. Str. 93 ILN 431 431 850 180 4`. Eine GLN/ILN in dieser Zeile gilt als Warenempfänger-GLN.

### Pfandartikel

| Spalte | Inhalt |
| --- | --- |
| Leergut-Nr. | Nummer aus dem Leergutkonto, automatisch |
| Bezeichnung | Bezeichnung laut Rechnung, automatisch |
| GTIN | **Eigene GTIN des Leerguts** (Kasten, Fass), nicht die des Bierartikels. Steht nicht auf der Rechnung |
| Bemerkung | Freitext |

Das Blatt wird sortiert nach Leergut-Nr. geladen (Einstellung „Pfandartikel sortieren nach“, auch `Bezeichnung`).

Die GTIN ist nur für EDEKA-Kunden Pflicht. Eine eingetragene GTIN prüft das Programm immer auf die Prüfziffer.

### Mailvorlage

| Feld | Inhalt |
| --- | --- |
| Betreff | z. B. `Rechnung {Rechnungsnummer} vom {Rechnungsdatum}` |
| Text | Mailtext, Zeilenumbruch in der Zelle mit Alt+Eingabe |
| Text REWE | Neutraler Text ohne Rechnungsdaten für REWE |
| Betreff REWE | Betreff für REWE, vorbelegt `ZR-Buchungsbelege;{Kreditorennummer};`. Nicht ändern, sonst lehnt REWE die Mail ab |
| CC | Optional, mehrere Adressen mit `;` trennen |
| BCC | Optional, z. B. eigene Adresse für die Ablage |
| Signatur einfügen | Ja / Nein |
| Absenderkonto | Absenderadresse, z. B. ein Sammelpostfach `rechnung@…`. Leer = eigenes Outlook-Konto |
| Betreff Gutschrift | Optional, nur für Gutschriften nach § 14 UStG (TXT2E, Treueaktion). Fehlt die Zeile: `Gutschrift {Rechnungsnummer} vom {Rechnungsdatum}`. Die Zeile kann unter Absenderkonto von Hand ergänzt werden |
| Text Gutschrift | Optional, Mailtext für diese Gutschriften. Fehlt die Zeile, gilt ein eingebauter Text („anbei erhalten Sie unsere Gutschrift …“) |

Platzhalter im Betreff und Text: `{Rechnungsnummer}`, `{Rechnungsdatum}`, `{Betrag}`, `{Faellig}`, `{Zahlungsbedingung}`, `{Kundennummer}`, `{Kunde}`, `{Lieferort}`, `{Lieferschein}`, `{Absender}`, `{Dateiname}`, `{Kreditorennummer}` (REWE-Kreditorennummer aus den Einstellungen, zehnstellig). Voraussetzung ist das klassische Outlook für Windows.

### Einstellungen, die Sachbearbeiter kennen sollten

Fehlt eine Einstellung, die das Programm kennt, legt es sie selbst an (beim Start, beim Öffnen des Blatts Einstellungen und vor jedem Einlesen): mit Vorgabewert (meist leer) und Hinweis, im Blatt Einstellungen und im Backend. Das Protokoll nennt jede neu angelegte Zeile. Nach einem Update deshalb einmal die neuen Zeilen ansehen und, wo nötig, ausfüllen (z. B. REWE Kreditorennummer).

| Einstellung | Bedeutung |
| --- | --- |
| Pfand aufteilen | `Ja` = Leergut-Lieferung und -Rücknahme getrennt. Muss für REWE und EDEKA `Ja` sein |
| G5 Lieferantennummer | Eigene Lieferantennummer der Brauerei bei der G5 (7 Ziffern, beginnt mit 27, endet auf 0) |
| G5 E-Mail | Zentrale G5-Adresse, vorbelegt `g5.e-invoice@documents.sgh-net.de` |
| G5 Skonto | Skonto für G5-Händler, z. B. `14 Tage, 2 %`; `kein`, wenn kein Skonto gewährt wird |
| Pfand-Artikelnummer Basis | Nur nötig, wenn ein Empfänger Pfand über die lange BSI-Artikelnummer zuordnet (REWE-Artikeltabelle). Zahl, die zur Leergut-Nr. addiert wird, z. B. `99000`: Leergut 22 geht als 99022 in die E-Rechnung. Leer = Leergut-Nr. unverändert |
| REWE Kreditorennummer | Lieferantennummer der Brauerei bei REWE (teilt die REWE-Zentralfinanz mit). Steht im Betreff jeder Mail an REWE |
| REWE Hinweis AAK | Pflichttext zu Entgeltminderungen für REWE, vorbelegt |
| PDF/A-Korrektur | `Ja` (Standard). Nicht abschalten, sonst wieder Fehler bei Getränke Ziegler |
| Sammelkundennummern | Kundennummern, unter denen viele Kunden laufen, durch Komma getrennt |
| Kundennummern ohne E-Rechnung | Interne Belege ohne Käufer, z. B. `1-5; 10000` (Abfüllung, Haustrunk, Vernichtung, eigene Halle, Barverkauf-Tagesbeleg). Die Prüfung meldet „keine E-Rechnung nötig (interner Beleg)“, es entsteht keine Datei und keine E-Mail, im Stapel gilt der Beleg als erledigt |
| Kunden-IBAN bei Lastschrift | Meldung, wenn bei einem Lastschrift-Kunden die Kunden-IBAN fehlt. Leer oder `Info`: nur ein Hinweis im Protokoll, der Stapel bleibt unauffällig (z. B. wenn der Einzug über ein eigenes System läuft). `Warnung`: Warnung beim Prüfen, Stapel orange. Die E-Rechnung bleibt in beiden Fällen gültig, ohne IBAN fehlt nur die maschinenlesbare Zahlungsart Lastschrift (BG-16) |
| MwSt-Satz Nullbeleg | Steuersatz für Belege ohne Betrag und ohne MwSt-Zeile (Gratisware wie Kirmesbier, Umtausch mit Summe 0,00). Leer = 19 |
| Rückfrage bei erzeugter Rechnung | Leer oder `Nein`: Eine schon erzeugte Rechnung wird ohne Rückfrage erneut eingelesen und die E-Rechnung ersetzt, das Protokoll vermerkt es als Info. `Ja`: immer fragen. `Andere Plätze`: nur fragen, wenn sie an einem anderen PC erzeugt wurde (empfohlen bei mehreren Arbeitsplätzen) |
| Empfänger sortieren nach | Reihenfolge im Blatt Empfaenger beim Laden aus der Datenbank. `Kundennummer` (Standard, auch wenn leer): aufsteigend nach Kundennummer, reine Ziffern als Zahl (9999 vor 12031), Nummern mit Buchstaben danach. `Name`: nach Name, bei gleichem Namen nach Kundennummer. `Eingabe`: Reihenfolge der Erfassung (wie bis PDF2E 1.55). Die Zeile legt das Programm beim Start selbst an |
| Pfandartikel sortieren nach | Reihenfolge im Blatt Pfandartikel beim Laden aus der Datenbank. `Leergutnummer` (Standard, auch wenn leer): nach Leergut-Nr., reine Ziffern als Zahl. `Bezeichnung`: nach Bezeichnung, bei gleicher Bezeichnung nach Leergut-Nr. `Eingabe`: Reihenfolge der Erfassung. Die Zeile legt das Programm beim Start selbst an |
| Zahlungskonditionen sortieren nach | Reihenfolge im Blatt Zahlungskonditionen beim Laden aus der Datenbank. `Zahlungsziel` (Standard, auch wenn leer): nach Zahlungsziel in Tagen, bei gleichem Ziel nach Bezeichnung. `Bezeichnung`: alphabetisch nach Bezeichnung. `Eingabe`: Reihenfolge der Erfassung. Die Zeile legt das Programm beim Start selbst an |
| Einstellungen sortieren nach | Reihenfolge im Blatt Einstellungen beim Laden aus der Datenbank. `Einstellung` (Standard, auch wenn leer): alphabetisch nach Einstellung, bei gleichem Namen zuerst die Zeile für alle Plätze, dann nach Arbeitsplatz. Ausgeblendete Zeilen werden dabei eingeblendet. `Eingabe`: Reihenfolge der Erfassung. Die Zeile legt das Programm beim Start selbst an |
| Meldung nach E-Rechnung erzeugen | Ja = nach jeder erzeugten E-Rechnung erscheint eine Meldung mit dem Dateinamen. Leer oder Nein = keine Meldung, der Dateiname steht in der Statusleiste und im Protokoll, im Stapelfenster wird die Zeile grün. |
| Stapel max. Rechnungen | Höchstzahl Rechnungen (Zeilen im Stapelfenster) ohne Rückfrage, egal ob aus mehreren abgelegten Dateien, einer Sammeldatei (XL2E) oder einer Spool-Datei (TXT2E). Bei mehr fragt das Programm, ob alle übernommen werden; es wird nie abgeschnitten. Leer = Wert der alten Zeile „Stapel max. Dateien“ (falls vorhanden), sonst 50. Die alte Zeile „Stapel max. Dateien“ kann gelöscht werden, sobald hier ein Wert steht |
| Stapel anhängen bis | Bei offenem Stapelfenster wird eine einzelne Datei angehängt. Eine Datei mit mehreren Rechnungen (Spool-Datei bei TXT2E, Sammeldatei bei XL2E) wird nur angehängt, wenn sie höchstens so viele Rechnungen enthält, sonst entsteht ein neuer Stapel. 0 = nur Dateien mit einer Rechnung anhängen. Leer = 5 |
| Vermerk PDF per Mail ausblenden | Nur TXT2E. Leer oder `Ja`: Der BSI-Vermerk „!!! PDF-Format per mail !!!“ erscheint nicht im PDF der Rechnung. `Nein`: Vermerk bleibt sichtbar |
| Mandatsreferenz aus Kundennummer | `Ja` = bei Lastschrift-Kunden ohne Mandat auf der Rechnung gilt die Kundennummer als Mandatsreferenz (siehe Bankkonten und Zahlungskonditionen). Leer = aus |
| Lastschrift Einzug nach (Tagen) | Tage zwischen Rechnungsdatum und Einzug, leer = 5. Ein längeres Zahlungsziel der Kondition hat Vorrang |
<!-- nur xl2e -->
| Rechnungshinweise | Text unter der Rechnung im PDF, z. B. Eigentumsvorbehalt und Leergut-Hinweis (siehe unten). Leer = keiner |
<!-- ende -->
| Zahlungsfrist Zusatztage | Optional. Leer oder fehlend = Fälligkeit Rechnungsdatum + n Tage bei „nach n Tagen fällig“. `1` = einen Tag später. Gilt für neu angelegte Konditionen |

<!-- nur xl2e -->
**Rechnungshinweise:** Ein senkrechter Strich trennt die Zeilen, zwei Sternchen vor und nach einem Wort setzen es fett. Beispiel:

`Die gelieferte Ware bleibt bis zur vollständigen Bezahlung unser Eigentum.|Leergut bleibt **unveräußerlich** und wird bei Verlust zum Wiederbeschaffungswert berechnet!`

Die Hinweise stehen zwei Zeilen unter dem letzten Text der BSI-Rechnung, in 8 pt.
<!-- ende -->

### Einrichtung prüfen

Die Schaltfläche **Einrichtung prüfen** im Blatt Start prüft alles, was außerhalb der Mappe stimmen muss: Ausgabe- und Eingangsordner (erreichbar, beschreibbar), Backend und Access-Engine, fehlende Verweise im VBA-Projekt, Smart-Tools-Lizenz, Outlook, Ablagefenster, Logos und die wichtigsten Stammdaten (Anschrift, USt-IdNr., Standard-Bankkonto, Standard-Zahlungskondition). Das Ergebnis steht im Blatt **Einrichtung**, je Zeile mit OK, Hinweis, Warnung oder Fehler und der Abhilfe. Beim Start läuft die Prüfung still mit und meldet sich nur bei Fehlern. Bei Problemen nach einem Update, einem neuen PC oder einem neuen Windows-Benutzer zuerst diese Prüfung ausführen und danach **Diagnose exportieren**.

Meldet die Prüfung eine **Internet-Markierung**, hat Windows die Datei als „aus dem Internet“ gekennzeichnet (Download, Mail-Anhang, Kopie per TeamViewer). Abhilfe: Rechtsklick auf die Datei, *Eigenschaften*, „Zulassen“ anhaken, OK.

### Diagnose exportieren

Die Schaltfläche **Diagnose exportieren** im Blatt Start schreibt alles, was der Betreuer zur Fehlersuche braucht, in eine Textdatei: Programm- und Excel-Version, Rechner, Benutzer, das Ergebnis von „Einrichtung prüfen“, die Einstellungen, die VBA-Verweise, die Kopfdaten der zuletzt eingelesenen Rechnung und die letzten 300 Einträge des Protokolls. Stammdaten wie Bankverbindungen und Kunden sind nicht enthalten. Den Speicherort schlägt das Programm vor (Ausgabeordner, sonst „Dokumente“). Diese Datei bei Problemen per E-Mail an den Betreuer schicken.

## Nach einem Update

Startet das Programm zum ersten Mal mit einer neuen Version, zeigt es ein Fenster **Neuerungen**: Es nennt die neue und die bisherige Version mit Datum (bei neueren Versionen auch mit Uhrzeit) und listet in kurzen Sätzen, was sich seitdem für Sie geändert hat, gegliedert nach Version, die neueste zuerst. Rein technische Änderungen im Hintergrund stehen dort nicht einzeln. Steht dort viel, können Sie das Fenster an der rechten oder unteren Kante oder an der Ecke unten rechts mit der Maus größer ziehen; der Text passt sich an. Mit **OK** geht es wie gewohnt weiter. Alle Einzelheiten, auch zu älteren Versionen, stehen im Blatt **Versionshistorie**. Das Fenster kommt nur, wenn der Starter das Update geholt hat; bei einer Rückkehr zu einer älteren Version erscheint es nicht.

## Was braucht welcher Empfänger?

Die Spalte **Vorgaben** im Blatt Empfaenger steuert, welche Zusatzangaben geprüft und in die E-Rechnung geschrieben werden. REWE und EDEKA erkennt das Programm am Namen selbst, `G5` an der Mitgliedsnummer in der Anschrift („Mitgl. Nr: 270 0040“). `GLN` und `G5` ohne Mitgliedsnummer trägt man von Hand ein.

In **Vorgaben** steht genau ein Wert. Ein G5-Händler, der zusätzlich GLNs verlangt, gilt deshalb nur dann als GLN-Kunde, wenn bei ihm eine Warenempfänger- oder Käufer-GLN eingetragen ist.

| Empfänger | Vorgaben | Blatt Empfaenger | Andere Blätter | Ohne die Angabe |
| --- | --- | --- | --- | --- |
| Normaler Kunde | leer | E-Mail; USt-IdNr. wenn bekannt; Konto und Kondition nur wenn abweichend | – | – |
| Getränke Hoffmann | `GLN` | Käufer-GLN 4326325000003 bei **jeder** Hoffmann-Kundennummer (11392 und 10336) | Lieferorte: GLN und Name je Filiale. Brauerei: GLN | Warnung beim Prüfen; Hoffmann lehnt die Rechnung ab |
| REWE | `REWE` (automatisch) | USt-IdNr. von REWE (DE812706034 bei REWE Markt GmbH) | Lieferorte: GLN, falls nicht auf der Rechnung. Brauerei: GLN. Einstellungen: REWE Kreditorennummer. Mailvorlage: Text REWE, Betreff REWE, Absenderkonto | Fehler beim Prüfen |
| EDEKA | `EDEKA` (automatisch, wenn „EDEKA“ im Namen) | Händler ohne „EDEKA“ im Namen von Hand markieren | Pfandartikel: GTIN je Leergut-Nr. Lieferorte: GLN | Fehler beim Prüfen |
| G5-Händler | `G5` (automatisch bei „Mitgl. Nr“ auf der Rechnung, sonst von Hand) | ZR-Nummer des Händlers (automatisch aus der Mitgliedsnummer) | Einstellungen: G5 Lieferantennummer, G5 Skonto | Fehler beim Prüfen; G5 lehnt automatisch ab |
| Getränke Ziegler (gehört zur G5) | `G5` (automatisch über „Mitgl. Nr: 270 0040“) | ZR-Nummer 2700040 (automatisch) | Einstellungen: G5 Lieferantennummer, G5 Skonto, PDF/A-Korrektur = Ja. Brauerei: Registernummer, Geschäftsführer | Fehler beim Prüfen; G5 lehnt ab, Ziegler meldet PDF/A-Fehler |
| Behörde, Stadt, Gemeinde (öffentlicher Auftraggeber) | leer | Leitweg-ID in der Spalte ZR-Nummer (die Behörde teilt sie mit) | Brauerei: Kontakt Name, Telefon, E-Mail | Fehler beim Prüfen, wenn die Prüfziffer der Leitweg-ID nicht stimmt; ohne Leitweg-ID weist die Behörde die Rechnung ab |
| Kunde mit EDIFACT aus BSI (z. B. GEVA, EDEKA, Markgrafen bei Gessner) | `EDI` (von Hand) | – | – | Es entsteht unnötig eine ZUGFeRD-Datei. Mit `EDI` meldet die Prüfung „keine E-Rechnung nötig“, im Stapel gilt die Rechnung als erledigt, „E-Mail erstellen“ legt keinen Entwurf an |
| Kunde, der Minus-Rechnungen als Gutschrift will (z. B. Verleger Waldhoff bei Gessner) | `GUTSCHRIFT` (von Hand) | – | – | Minus-Rechnung geht wie gedruckt als Rechnung mit negativem Betrag. Mit `GUTSCHRIFT`: Rechnungsart 381 (Gutschrift) mit positiven Beträgen. Ist die Rechnung schon mit der Überschrift „GUTSCHRIFT“ gedruckt, geschieht das automatisch, ohne Vorgabe |
| Kunde mit SEPA-Lastschrift | leer | **Kunden-IBAN** (Konto, von dem abgebucht wird) | Brauerei: Gläubiger-ID. Einstellungen: Mandatsreferenz aus Kundennummer, falls zutreffend | Info beim Prüfen (Warnung, wenn „Kunden-IBAN bei Lastschrift“ = `Warnung`); in der E-Rechnung fehlt die Zahlungsart Lastschrift (BG-16) |
| Kunde im EU-Ausland | leer | USt-IdNr. mit Länderkennzeichen, falls nicht auf der Rechnung | – | Fehler beim Prüfen |

### Getränke Hoffmann

Hoffmann verarbeitet Rechnungen automatisch und ordnet sie über drei GLNs zu.

| Angabe | Wo | Wert bei Krug |
| --- | --- | --- |
| Vorgaben | Empfaenger, Spalte Vorgaben | `GLN` |
| Käufer-GLN (Rechnungsempfänger) | Empfaenger, Spalte Käufer-GLN | 4326325000003 |
| Warenempfänger-GLN (Filiale) | Lieferorte, Spalte GLN, je Filiale | Helmbrechts: 4041875081103 |
| Name des Warenempfängers | Lieferorte, Spalte Name | z. B. „Getränke Hoffmann“, ohne „Gruppe KG OT …“ |
| Lieferanten-GLN (Brauerei) | Brauerei, Zeile GLN | 4399902610858 |

Neue Filialen: Beim Einlesen einer Rechnung mit „+ Lieferfiliale: …“ legt das Programm die Filiale im Blatt Lieferorte an und warnt, dass die GLN fehlt. GLN und Namen dort eintragen und **Prüfen** drücken. Eine Ortsteil-Zeile wie „OT Groß Kienitz“ setzt das Programm selbst als Adresszusatz, nicht in den Namen.

### REWE

- Das Programm setzt `REWE`, wenn der Name mit „REWE“ beginnt und auf der Rechnung eine RE-GLN steht. RE-GLN und meist auch die Lieferort-GLN kommen aus der Rechnung.
- Einmal eintragen: die USt-IdNr. von REWE im Blatt Empfaenger. Sie steht nicht auf der BSI-Rechnung.
- Einstellung **Pfand aufteilen** = `Ja`. Den Pflichthinweis zu Entgeltminderungen schreibt das Programm aus der Einstellung „REWE Hinweis AAK“.
- Artikeltabelle: REWE ordnet Positionen über die Artikelnummer zu. Pfand steht im Leergut-Konto mit kurzer Nummer (22), in BSI und in der Tabelle mit langer (99022). Dann die Einstellung **Pfand-Artikelnummer Basis** setzen (z. B. `99000`) und jede Pfandnummer, die auf Rechnungen vorkommt, in der Tabelle bei REWE melden.
- E-Mail: REWE bekommt den neutralen „Text REWE“ ohne Betrag und Fälligkeit. Der Betreff lautet nur `ZR-Buchungsbelege;<Kreditorennummer>;` (Zeile „Betreff REWE“, Kreditorennummer im Blatt Einstellungen), der Dateiname der E-Rechnung beginnt mit `Dokument_`. Beides verlangt REWE („Technische Anforderungen an Ihre E-Mail“), sonst lehnt REWE die Rechnung ab. Je Mail genau eine Rechnung. REWE nimmt nur **angemeldete Absenderadressen** an. Deshalb im Blatt Mailvorlage ein festes Absenderkonto (Sammelpostfach) eintragen und diese Adresse bei REWE anmelden.
- Nicht umgesetzt, weil nicht auf der BSI-Rechnung: REWE-Bestellnummer, Kostenstelle, Konditionsschlüssel.

### EDEKA

- Das Programm setzt `EDEKA`, wenn „EDEKA“ im Namen steht. Händler, die über EDEKA abrechnen, aber anders heißen, von Hand markieren.
- Blatt **Pfandartikel**: zu jeder Leergut-Nr. die eigene GTIN des Leerguts eintragen. Ohne GTIN bricht die Prüfung mit Fehler ab.
- Pfand steht immer als zwei Positionen (Lieferung +, Rückgabe −), auch wenn beide gleich groß sind. Einstellung **Pfand aufteilen** = `Ja`.
- EDEKA zählt als GLN-Kunde: fehlende Lieferort-GLNs werden im Blatt Lieferorte angelegt.

### G5-Zentralregulierung (ab 01.12.2026)

- Steht in der Anschrift der Rechnung eine Mitgliedsnummer („Mitgl. Nr: 270 0040“), trägt das Programm sie beim Einlesen als **ZR-Nummer** ein und setzt Vorgaben `G5`, sofern dort nichts steht. Die Nummer erscheint nicht mehr im Käufernamen.
- Ohne Mitgliedsnummer auf der Rechnung: Vorgaben `G5` und **ZR-Nummer** (7 Ziffern, beginnt mit 27) von Hand eintragen.
- Fehlt das Leistungsdatum oder die Kundennummer, warnt die Prüfung (bei G5 Pflicht).
- Die Kundennummer geht als Käuferkennung (Debitorennummer) in die E-Rechnung. Eine Käufer-GLN wird bei G5-Händlern dafür weggelassen, weil nur eine Käuferkennung möglich ist.
- Einmal im Blatt Einstellungen: **G5 Lieferantennummer** der Brauerei und **G5 Skonto** (z. B. `14 Tage, 2 %`). Der Skonto steht dann im G5-Format in der E-Rechnung, berechnet ohne Pfand. Steht auf der Rechnung selbst ein Skontotext, gilt dieser.
- Der Mail-Entwurf geht bei G5-Kunden immer an `g5.e-invoice@documents.sgh-net.de`, egal welche Adresse beim Empfänger steht. Jede Rechnung nur einmal senden.
- Nicht umgesetzt: Hinweis Entgeltminderung (EGM) und Gutschriften an G5-Händler. Nötig erst, wenn mit der G5 Boni vereinbart sind bzw. Gutschriften vorkommen.

### Getränke Ziegler

Getränke Ziegler gehört zur G5 und ist selbst G5-Anschlusshaus: Es gilt alles aus dem Abschnitt G5 (Vorgaben `G5`, ZR-Nummer 2700040, Versand an die zentrale G5-Adresse), erkannt über die Mitgliedsnummer auf der Rechnung. Ziegler prüft das PDF streng (PDF/A) und verlangt die Registerangaben. Dafür im Blatt Brauerei **Registernummer** und **Geschäftsführer** füllen und die Einstellung **PDF/A-Korrektur** auf `Ja` lassen.

## Checkliste: neuer Kunde mit Vorgaben

1. Rechnung einlesen. Das Programm legt den Kunden im Blatt Empfaenger an, bei GLN-Kunden auch den Lieferort.
2. Klären, zu welchem Typ der Kunde gehört (Tabelle oben). Im Zweifel beim Kunden nach seinen Vorgaben für E-Rechnungen fragen.
3. Im Blatt Empfaenger die Spalte **Vorgaben** setzen, falls nicht automatisch geschehen.
4. Die Pflichtangaben des Typs eintragen: USt-IdNr., Käufer-GLN, ZR-Nummer, Kunden-IBAN (bei Lastschrift), GLN im Blatt Lieferorte oder GTIN im Blatt Pfandartikel.
5. E-Mail-Adresse für Rechnungen eintragen (entfällt bei G5).
6. **Prüfen** drücken. Der Status muss „OK“ zeigen.
7. E-Rechnung erzeugen und den E-Mail-Entwurf vor dem Senden kontrollieren.
