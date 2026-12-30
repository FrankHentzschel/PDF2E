# Versionshistorie

Schema: HAUPT.NEBEN.KORREKTUR ([Semantic Versioning](https://semver.org/lang/de/)).
Fehlerbehebung → dritte Stelle, neue Funktion → zweite Stelle, inkompatible Änderung → erste Stelle.

## PDF2E 1.65.2 / TXT2E 1.37.2 – 30.12.2026

- Skonto auf Minus-Rechnungen (Krug RE 2604747, Getränke Kiesslinger): Die Zeile „Skonto  Gesamtes Vergütung  8,60-EU  2,00  0,17“ (Basis mit Minus, Skonto positiv, weil er die Gutschrift verringert) wurde im Standard-Layout nicht erkannt, weil `reNachlass` die Basis ohne und den Betrag mit Minus verlangte. Folge: Warenwert, Netto, MwSt und Rechnungsbetrag wichen um den Skonto ab (Fehler beim Prüfen).
- Neu: `reNachlass` liest Basis und Betrag mit Vorzeichen. Negativer Betrag bleibt Nachlass auf Belegebene (BG-20); positiver Betrag wird wie im Layout Flaschen/Liter eine Position (`BelegAbschlag`), weil ein Abschlag in der E-Rechnung nur positiv sein kann. Test in `tests/parser_test.py` mit RE 2604747.
- XL2E unverändert (1.57.1). Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.65.3 / XL2E 1.57.2 / TXT2E 1.37.3 – 30.12.2026

- „E-Rechnung erzeugen (n)“ im Stapelfenster ließ schon erzeugte markierte Rechnungen still aus („Für keine der 3 markierten Rechnungen kann eine E-Rechnung erzeugt werden“, Frank-Test XL2E). Neu: eine gemeinsame Rückfrage für alle schon erzeugten, mit Liste (Zeitpunkt, erstellte E-Mail, anderer Platz laut Verarbeitungsprotokoll). Ja = erneut erzeugen und die vorhandene Datei ersetzen (`ZugferdErzeugenSerie` mit `ersetzen`, die Einstellung „Rückfrage bei erzeugter Rechnung“ führt dann nicht zum Überspringen), Nein = nur die übrigen, Abbrechen = nichts. Danach keine zweite Bestätigung, außer für Rechnungen mit Warnung.
- Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.65.1 / XL2E 1.57.1 / TXT2E 1.37.1 – 30.12.2026

- Umschalt+Klick im Stapelfenster markierte oft ab Zeile 1 statt ab der angeklickten Rechnung (Frank-Test mit TXT2E 1.37.0, 39 Rechnungen). Ursache: Ein einfacher Klick lädt die Rechnung, danach baut `ListeFuellen` die Liste neu auf (`ListItems.Clear`). Dabei verliert die ListView ihren Ausgangspunkt für Umschalt+Klick (Windows „selection mark“), Umschalt+Klick begann dann bei Zeile 1. Es klappte nur, wenn zwischen den beiden Klicks kein Neuaufbau lief.
- Neu: `modFenster.ListViewMarke` / `ListViewMarkeSetzen` (`LVM_GETSELECTIONMARK` / `LVM_SETSELECTIONMARK`, 32 und 64 Bit). `ListeFuellen` setzt den Ausgangspunkt nach jedem Neuaufbau auf die geladene Rechnung, bei Mehrfachauswahl (Neuaufbau nach Prüfen oder Sortieren) auf die Zeile von vorher. Test in `tests/stapel_mehrfach_test.py` ergänzt.
- Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.65.0 / XL2E 1.57.0 / TXT2E 1.37.0 – 30.12.2026

- Mehrfachauswahl im Stapelfenster (Frank 30.12.2026): Strg+Klick und Umschalt+Klick markieren mehrere Zeilen, ohne zu laden. Ein einfacher Klick hebt die Markierung auf und lädt wie bisher. Ab zwei markierten heißen die Knöpfe „Prüfen (n)“ und „E-Rechnung erzeugen (n)“, die Zeile unter der Liste sagt, dass sie für die markierten gelten.
- **Prüfen (n):** liest die markierten Rechnungen neu ein und prüft sie (gleicher Ablauf wie „Alle neu prüfen“, `ZeilenPruefen`), danach wieder die geladene Rechnung ins Blatt Rechnung, Meldung mit Anzahl OK/Warnung/Fehler. Die Markierung bleibt.
- **E-Rechnung erzeugen (n):** Vorab weggelassen: schon erzeugte, Fehler, zurückgestellte, „keine E-Rechnung nötig“. Eine Rückfrage mit Anzahl und Hinweis, dass Handänderungen im Blatt Rechnung durch das neue Einlesen verloren gehen. Sind Rechnungen mit Warnung dabei: Ja = mit erzeugen, Nein = nur ohne Warnung, Abbrechen (Frank 30.12.2026: nachfragen statt still auslassen). Dann je Rechnung einlesen, prüfen und `modZugferd.ZugferdErzeugenSerie`: derselbe Ablauf ohne Meldungen; was sonst eine Meldung wäre, wird als Grund gesammelt. Barrechnung ohne Käufer, interne Belege, EDI-Empfänger und eine vorhandene Datei mit Einstellung „Rückfrage bei erzeugter Rechnung“ werden übersprungen. Excel ist dabei gesperrt wie bei der Vorprüfung, das Fenster zeigt „E-Rechnung i von n“. Am Ende eine Übersicht (erzeugt, übersprungen mit Grund, fehlgeschlagen) als Meldung und im Protokoll.
- E-Mails entstehen weiter einzeln. `modHilfen.AktionAuffrischen` verhindert, dass ein langer Lauf nach 10 Minuten als hängengeblieben gilt (auch bei großen Stapeln in der Vorprüfung).
- Ohne MSCOMCTL (einfache Liste) gibt es keine Mehrfachauswahl. Neuer Test `tests/stapel_mehrfach_test.py`.
- Mappen-Änderungen: keine (geänderte Module modStapel, frmStapel, modZugferd, modHilfen, modProdukt).

## Starter 1.4.3 / PDF2E 1.64.19 / XL2E 1.56.18 / TXT2E 1.36.19 – 30.12.2026

- Anschrift mit vierstelliger alter PLZ (Saalfeld RE 2627539, Kunde 32131, Herkules Gotha): Im BSI-Kundenstamm steht „3502 Melsungen“ (PLZ von vor 1993) und „Ind.gebiet Pieffewiese“; beim gleichen Empfänger unter Kunde 32130 (RE 2623955) richtig „34202 Melsungen“ / „Pfieffeweise“. `EmpfaengerSetzen` (modParserBSI) fand keine Zeile „PLZ Ort“ und meldete „Anschrift des Rechnungsempfängers nicht erkannt“.
- Neu: Ohne fünfstellige PLZ gilt die letzte Anschriftszeile „4 Ziffern + Ort“ als PLZ/Ort (gleiche Gruppen wie `rePLZ`), die Anschrift wird wie gedruckt übernommen, dazu eine Warnung: PLZ im BSI-Kundenstamm korrigieren, für diese Rechnung im Blatt „Rechnung“ eintragen.
- Test: `tests/parser_test.py` mit RE 2627539 (Empfänger, Lieferort, Positionen, Zahlungsfrist).
- XL2E 1.56.18 (Frank 30.12.2026): dasselbe in `AnschriftLesen` (modParserXL), das bisher mit Fehler 42 „Anschrift … nicht erkannt“ abbrach. Bei Fiedler (Sachsen) ist auch eine fehlende führende Null denkbar („9212“ statt „09212“); sie wird nicht automatisch ergänzt, weil sie sich von einer alten vierstelligen PLZ nicht unterscheiden lässt. Interne Belege (Kundennummern ohne E-Rechnung) laufen wie bisher. Test `test_anschrift` in `tests/xl_parser_test.py`.
- Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.64.18 / XL2E 1.56.17 / TXT2E 1.36.18 – 28.12.2026

- Spaltenbreiten gingen schon beim Blattwechsel verloren (Frank 28.12.2026: auch Speichern hilft nicht, Wechsel auf ein anderes Blatt und zurück reicht). Die Ursachenangabe in 1.64.17 („Code, der Breiten zurücksetzt, gab es nicht“) war falsch: `BlattLaden` (modDaten) läuft bei jedem Aktivieren eines Stammdatenblatts und setzte für jede Spalte, deren Überschrift gleich dem Feldnamen ist, die Breite 16. Die Bedingung „Überschrift leer oder = Feldname“ war dort immer wahr, weil `SpaltenTitel` für diese Felder den Feldnamen selbst liefert. Betroffen u. a. Empfaenger (Bemerkung, Vorgaben), Einstellungen (Wert, Hinweis, Arbeitsplatz), Bankkonten (Kontoinhaber, IBAN, BIC), Brauerei (Wert, Hinweis), Mailvorlage, Pfandartikel, Lieferorte.
- Neu: `modDaten.UeberschriftNachziehen` – Überschrift nur setzen, wenn sie leer ist oder noch den internen Feldnamen trägt und der Titel abweicht; die Breite 16 bekommt nur eine bisher leere (neue) Spalte.
- Weitere Stellen geprüft: `VerwaltungsspaltenSicherstellen`, die Empfaenger-/Lieferorte-Spaltenergänzungen und `VorgabenSpalteSicherstellen` setzen Breiten nur beim Anlegen (Bedingung auf die Überschrift). Das Blatt Einrichtung baut jede Einrichtungsprüfung neu auf (Breiten fest), ebenso der Selbsttest: beide rufen danach `modSpalten.SpaltenBlattWiederherstellen`. Das Wiederherstellen beim Start läuft jetzt nach `EinrichtungBeimStart`.
- Registry: neuer Bereich `Spaltenbreiten`. Der Bereich `Spalten` aus 1.64.17 / 1.56.16 / 1.36.17 konnte die falschen 16er-Breiten enthalten und wird beim Start gelöscht, nicht übernommen. Spalten mit nur einer Überschrift in Zeile 1 (z. B. Einrichtung) werden über die Spaltennummer zugeordnet.
- Neuer Test `tests/spaltenbreite_test.py` (läuft in `vorlage/pakete.py`): rechnet `UeberschriftNachziehen` für alle Spalten aller Stammdatenblätter nach, prüft BlattLaden auf ungeschützte Breiten und die Einbindung von modSpalten.
- Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.64.17 / XL2E 1.56.16 / TXT2E 1.36.17 – 28.12.2026

- Spaltenbreiten bleiben erhalten (Frank 28.12.2026, Blatt Empfaenger: „die Spaltenbreite geht immer verloren“). Ursache: Mit Backend wird die Programmmappe beim Schließen nicht gespeichert (`modAnwendung.SpeicherfrageVermeiden`), ein Update ersetzt die Mappe ohnehin. Code, der Breiten zurücksetzt, gab es nicht (`BlattLaden` setzt nur bei neu angelegten Spaltenüberschriften die Breite 16).
- Neues gemeinsames Modul `modSpalten`: Breiten aller Blätter in der Registry des Windows-Benutzers (`HKCU\Software\VB and VBA Program Settings\<Tool>\Spalten`, ein Wert je Blatt, z. B. `Kundennr.<Tab>12.5|Name<Tab>34|#7<Tab>8`). Zuordnung über die Überschrift in Zeile 1, damit eine später eingefügte Spalte nichts verschiebt; ohne oder mit doppelter Überschrift über die Spaltennummer. Ausgeblendete Spalten (ID, Rev) werden weder gemerkt noch gesetzt.
- Merken: beim Verlassen eines Blatts (`modDaten.DatenBlattAktiviert` → `SpaltenBlattWechsel`) und beim Schließen (`SpeicherfrageVermeiden` → `SpaltenbreitenMerken`), nur bei Änderung. Wiederherstellen: am Anfang von `ProduktNachStart`; bis dahin wird nichts gemerkt (`SpaltenStartBeginn` in `AnwendungStart`). `ThisWorkbook.Saved` bleibt unverändert, also keine zusätzliche Speicherfrage.
- Neues Makro `<Tool>_SpaltenZuruecksetzen` (z. B. `PDF2E_SpaltenZuruecksetzen`): gemerkte Breiten löschen, ab dem nächsten Start gelten die Breiten der Mappe.
- Mappen-Änderungen: keine. Neues Modul `modSpalten` kommt mit „Alle importieren“.

## Starter 1.4.3 / PDF2E 1.64.16 / XL2E 1.56.15 / TXT2E 1.36.16 – 28.12.2026

- Stapelprüfung bedienbar (Frank 28.12.2026): Beim Einlesen und Prüfen aller Rechnungen war Excel blockiert. Jetzt gibt `modStapel.StapelVorpruefen` Windows höchstens alle 0,1 s Zeit (`modHilfen.KurzFreigeben`, DoEvents vor/nach jeder Rechnung, in `RechnungEinlesenPfad` nach dem Einlesen und vor dem Prüfen). Stapel- und Ablagefenster lassen sich verschieben und in der Größe ändern; solange gezogen wird, wartet die Prüfung.
- Sperre: `ExcelSperren` setzt `Application.Interactive = False` (Zellen, Blattwechsel, Schließen der Mappe gesperrt). Im Stapelfenster sind alle Knöpfe grau, Hinweiszeile „Prüfung läuft …“, X, Klicks in der Liste und auf Überschriften werden ignoriert; Ablegen zeigt das Verbotszeichen. Mauszeiger über den Fenstern: Pfeil mit Sanduhr.
- Freigabe in jedem Fall: am Ende der Prüfung, im Fehlerzweig von `StapelVorpruefen`, in `ExcelZuruecksetzen` und `AktionBeenden`. Nach einem Abbruch im VBA-Editor (Beenden/Zurücksetzen) gibt ein Wächter (OnTime alle 5 s, `ExcelSperreWaechter`) Excel wieder frei und schreibt eine Warnung ins Protokoll.
- Bildschirm: bleibt während der ganzen Prüfung aus (`BildschirmEin` statt `ScreenUpdating = True` in `RechnungEinlesenPfad`), kein Flackern je Rechnung.
- Fensterlage: Das Speichern im Sekundentakt (modFenster) holt eine Verschiebung während der Prüfung spätestens eine Sekunde danach nach.
- Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.64.15 / XL2E 1.56.14 / TXT2E 1.36.15 – 28.12.2026

- „Nicht genügend Speicher“ beim Start behoben: Franks Test C (28.12.2026) ohne „Zugriff auf das VBA-Projektobjektmodell vertrauen“ ohne Meldung; Einrichtungsprüfung (Test B) ausgeschlossen. Einziger VBProject-Zugriff beim Start außerhalb der Einrichtung mit Quelltext: modAnwendung.CodeStand (Prüfsumme über CodeModule.Lines aller Komponenten, seit 09.12.2026). Neu: CodeStand = „<Tool> <Version>“, kein VBProject-Zugriff mehr. Speicherfrage bleibt nach Code-Import mit neuer Version; gleiche Version neu importiert wird nicht mehr erkannt (Lieferungen haben immer eine neue Version). Ablauf „Stapel behalten (speichern)?“ unverändert.
- Hinweis: modAblage liest beim Anlegen des Fensters weiter VBProject.References (Verweis MSComctlLib). Das Startprotokoll aus 1.64.14 bleibt, falls die Meldung doch wiederkommt.
- Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.64.14 / XL2E 1.56.13 / TXT2E 1.36.14 – 28.12.2026

- Spur „Nicht genügend Speicher“ (Frank 28.12.2026): Meldung (Titel VBA-Editor, nur OK/Hilfe) kommt bei jedem Start etwa 4 s nach dem Öffnen auf dem Blatt Start, auch mit 1.36.7 und ohne „Bei Bedarf kompilieren“; Blatt Einrichtung danach vollständig, erneutes „Einrichtung prüfen“ ohne Meldung. Neu: FensterLog-Zeilen vor/nach jedem Schritt von ProduktNachStart, je Prüfschritt der Einrichtung, in AblageStart, TXT2E-ProduktStart, CodeStandMerken und in CodeStand je VBA-Komponente (nur beim Start). Hauptverdacht CodeStand (VBProject.VBComponents, CodeModule.Lines aller Module, seit 09.12.2026), nicht belegt.
- 1.64.13 (Fenster erst nach ProduktNachStart) bleibt drin, war aber nicht die Ursache.
- Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.64.13 / XL2E 1.56.12 / TXT2E 1.36.13 – 28.12.2026

- „Nicht genügend Speicher“ (Frank 28.12.2026, TXT2E, 32-Bit): kommt beim Wechsel Start → Rechnung kurz nach dem Öffnen, auch mit 1.36.7; die Statusleiste zeigt dabei „Einrichtung wird geprüft …“, Ablage- und Stapelfenster sind schon sichtbar. Also baute Workbook_SheetActivate die Fenster (Controls.Add ListView) noch vor ProduktNachStart, und die Einrichtungsprüfung lief danach. Neu: modAnwendung.StartLaeuft (ab AnwendungStart bis nach EinrichtungBeimStart, höchstens 30 s); AblageAuffrischen/StapelAuffrischen tun bis dahin nichts, ProduktNachStart zeigt die Fenster danach. Ursache der Meldung selbst vermutet (Projekt-Reset durch ActiveX + Neuübersetzen per Application.Run), nicht belegt.
- Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.64.12 / XL2E 1.56.11 / TXT2E 1.36.12 – 28.12.2026

- Korrektur Fensterlage (Frank 28.12.2026): Gemerkt waren Ablage P;2558.7;590.7 und Stapel P;2086.7;1217.3 (Abstand bei 96 dpi). 2558,7 × 1,5 = 3838 Pixel = rechter Bildschirmrand: Die an Excel gemessene Skalierung (PointsToScreenPixelsX/Zoom, 1.63.2) war beim Speichern offenbar falsch (vermutet etwa 64 statt 144 dpi; Ursache der Fehlmessung nicht belegt). Neu: je Bildschirm (Registry-Wert `Ablage@3840x2160` usw.) `X;dx;dy;b;h` in echten Pixeln relativ zur Excel-Ecke, ohne Umrechnung. Gültigkeitsprüfung (Ecke muss auf dem Arbeitsbereich liegen), sonst Standardlage. Alte Werte (`Ablage`, `Stapel`) nur noch für die Größe. Größe höchstens Arbeitsbereich.
- Gespeichert wird schon im Sekundentakt (FensterFolgenPruefen → AenderungSpeichern), sobald der Anwender verschoben oder die Größe geändert hat, nicht erst beim Schließen. Warum das Verschieben beim Schließen vorher nicht gespeichert wurde, ist nicht geklärt.
- Spur `%TEMP%\<Tool>\Fenster.log` (modFenster.FensterLog): Wiederherstellen, Speichern, Gründe fürs Nicht-Speichern, außerdem Laden von Ablage- und Stapelfenster (ListView anlegen, Ereignisse verbinden) zur Eingrenzung der Meldung „Nicht genügend Speicher“ (tritt laut Frank beim Wechsel Start → Rechnung auf, mit 1.36.7 nicht).
- Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.64.11 / XL2E 1.56.10 / TXT2E 1.36.11 – 28.12.2026

- Intern: `modProdukt.Versionen` auf zwei Prozeduren verteilt (`Versionen` + `VersionenAelter`). VBA begrenzt eine Prozedur auf 64 KB übersetzten Code; Versionen hatte in PDF2E 63.848 Zeichen Quelltext (XL2E 54.004, TXT2E 45.132), die Texte zählen mit. Jetzt höchstens etwa 31.400 Zeichen je Prozedur. Ergebnis im Blatt Versionshistorie unverändert.
- Neuer Test `tests/prozedur_groesse_test.py`: Quelltextgröße je Prozedur ohne Kommentarzeilen, Warnung ab 32.000, Fehler ab 40.000 Zeichen. `tests/neuerungen_test.py` liest auch `VersionenAelter`.
- Hinweis zu Franks Meldung „Nicht genügend Speicher“ beim Update-Test auf 1.36.10: keine Ursache im Code gefunden; vermutlich Speicher des VBA-Projekts nach vielen Code-Importen in einer Excel-Sitzung (nicht belegt).
- Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.64.10 / XL2E 1.56.9 / TXT2E 1.36.10 – 28.12.2026

- Korrektur (Frank 28.12.2026): Nach einem Update hatten Ablage- und Stapelfenster ihre Lage und Größe verloren. Ursache im Code: FensterMerken speicherte beim Verbergen/Schließen immer, sobald schon eine Lage gemerkt war, also auch eine Standardlage, die das Programm gesetzt hatte, weil die gemerkte beim Öffnen nicht bestimmbar war (FensterGemerktSetzen braucht das Excel-Fenster; ist Excel noch minimiert/unsichtbar, galt die Standardlage samt Standardgröße). Jetzt: gespeichert wird nur, was der Anwender in der Sitzung verändert hat (verschoben oder Größe geändert); nur Größe geändert = gemerkte Lage bleibt. Die gemerkte Größe wird immer übernommen. Eigenes Mitziehen gilt nicht als Änderung.
- Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.64.9 / XL2E 1.56.8 / TXT2E 1.36.9 – 28.12.2026

- **Neuerungen-Fenster größer ziehen (Frank 28.12.2026):** `frmNeuerungen` hat jetzt einen ziehbaren Rand (rechts, unten, Ecke, auch links/oben). Das Textfeld wächst mit, **OK** bleibt unten rechts im gleichen Abstand, Farbband, Überschrift und Einleitung werden breiter (`Anordnen` in `UserForm_Resize`). Die bisherige Größe (520 × 420 pt) ist Standard- und Mindestgröße (`FensterMindestgroesse`); die Größe wird nicht gemerkt, das Fenster kommt immer in Standardgröße.
  - Neu in `modFenster`: `FensterRandEin(f)` schaltet nur `WS_THICKFRAME` ein, ohne Merken, Mitziehen und Besitzer-Wechsel wie bei Ablage-/Stapelfenster (das Fenster ist modal). Aufruf in `UserForm_Activate`, danach neu anordnen (der Rand nimmt innen etwas Platz).
- Ungetestet in Excel. Basis: PDF2E 1.64.8 / XL2E 1.56.7 / TXT2E 1.36.8 (Stapel sortieren). Starter unverändert 1.4.3. Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.64.8 / XL2E 1.56.7 / TXT2E 1.36.8 – 28.12.2026

- **Stapelfenster sortieren per Klick auf die Spaltenüberschrift (Frank 28.12.2026):** Klick auf eine Überschrift sortiert die Liste nach dieser Spalte aufsteigend, ein zweiter Klick absteigend. Die sortierte Spalte trägt die Marke ` ^` bzw. ` v` (Pfeile zeigt das ListView nicht, nur Windows-1252). Ohne Marke = Nr aufsteigend = Reihenfolge im Stapel.
  - Sortierschlüssel (`modStapel.SortSchluessel`): Nr nach Stapelzeile, RE-Nr und Kd-Nr mit führender Zahl numerisch („9“ vor „10“, Sammelkundennummern wie „16085 / FFW …“ hinter 16085), Name und Hinweis als Text ohne Groß-/Kleinschreibung, Betrag als Zahl, Geprüft OK < Warnung < Fehler, E-Rechnung und E-Mail nach Zeitpunkt („früher“ vor allen Zeitpunkten). Leere Werte stehen in beiden Richtungen unten, Gleichstand nach Nr.
  - Sortiert wird nur die Anzeige (`StapelReihenfolge`), das Blatt Stapel bleibt unverändert. **Nächste Rechnung** folgt der angezeigten Reihenfolge (`NaechsteOffene` sucht nach der aktuellen Zeile in Anzeige-Reihenfolge, dann von oben). Die Sortierung gilt, bis Excel geschlossen wird, auch für neue Stapel.
  - Klick kommt über `clsStapelListe.mListe_ColumnClick` → `StapelSpalteKlick`, sortiert wird nach dem Ereignis per OnTime (wie Klick in die Liste). Ein gleichzeitig gemeldeter Zeilenklick wird verworfen (Fokus-Effekt, Zeile 1), danach Fokus auf „Nächste Rechnung“. Das eingebaute Sortieren des ListView bleibt aus (nur Textvergleich).
  - Ohne ListView (ListBox-Ersatz) oder ohne verbundene Ereignisse gibt es kein Sortieren; die Legende unter der Liste nennt es nur, wenn es geht. Die Legende zeigt dafür nicht mehr „Jede Rechnung einzeln prüfen, erzeugen, mailen.“ (sonst zu lang für eine Zeile).
- Ungetestet in Excel: Reihenfolge der Ereignisse ColumnClick/ItemClick beim Klick auf die Überschrift. Starter unverändert 1.4.3. Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.64.7 / XL2E 1.56.6 / TXT2E 1.36.7 – 28.12.2026

- **Verdrehte Zeile nach dem Neuladen bei gesetztem Filter (Franks Test 28.12.2026, TXT2E 1.36.6, Gessner-Testplatz):** Nach dem Einlesen von RE 2603544 (neuer Empfänger Koch GmbH, 21224, richtig angelegt) standen in Zeile 167 des Blatts Empfaenger nebeneinander Kundennummern anderer Empfänger (12038, 12089, 17001 …), unter „Geändert von“ `####` (Datum). Nach einem Blattwechsel war die Zeile wieder richtig. Ursache: `BlattLaden` schreibt Daten und Verwaltungsspalten als Arrays per `Range.Value`; bei gesetztem AutoFilter hat Excel sie nicht zeilengleich in die Zellen geschrieben (beobachtet; den genauen Ablauf in Excel kann ich nur aus dem Bild ableiten). Das gab es schon vor 1.64.5.
- Folge: In der verdrehten Zeile stand in ID/Rev ein Datum. `EmpfaengerUStIdBereinigen` las sie beim Einlesen jeder Rechnung (Warnung „Empfänger 12038, USt-IdNr.: …“ im Stapel bei RE 2603547); gespeichert hat es sie nur, wenn die USt-IdNr. bereinigt werden konnte, dann mit ID = Tag des Datums. Bei anderer Verteilung (mehrere sichtbare Zeilen) konnten ID und Rev eines echten Datensatzes in einer Zeile mit fremden Werten stehen, eine Änderung dort hätte ihn überschrieben.
- Neu in `modHilfen`: `FilterAufheben(ws)` merkt Filterbereich und Bedingungen und zeigt alle Zeilen, `FilterWiederherstellen(ws, zustand, bisZeile)` setzt sie wieder (Bereich bis zur letzten Datenzeile erweitert; nicht wiederherstellbare Bedingungen, z. B. Farbfilter, als Info im Protokoll). Verwendet in `BlattLaden` (ersetzt `FilterNeuAnwenden` aus 1.64.5), Stapel leeren (`StapelLeerenKnopf`, `StapelLeeren`, dort wirkten `ClearContents`/`Delete` sonst nur auf sichtbare Zeilen) und beim Leeren von Positionen/Protokoll vor dem Einlesen.
- `ZeileSpeichern` (Absicherung): speichert nicht, wenn ID oder Rev keine ganzen Zahlen sind (Datum, Text), wenn eine Zeile ohne ID schon „Geändert am/von“ hat, oder wenn der Schlüssel der Zeile nicht zum Datensatz mit dieser ID passt. Ausnahme: Der Anwender hat in dieser Zeile die erste Spalte geändert (neuer Parameter `schluesselGeaendert`, setzt `DatenBlattGeaendert`). Sonst Meldung, Protokoll-Fehler, Neuladen. Fängt auch den Fall aus 1.64.3 ab, dass eine Neuanlage in einer Zeile mit fremder ID landet.
- Starter unverändert 1.4.3. Mappen-Änderungen: keine (Code aus dem ZIP übernehmen).

## Starter 1.4.3 / PDF2E 1.64.6 / XL2E 1.56.5 / TXT2E 1.36.6 – 28.12.2026

- **Unnötige Warnungen bei Saalfeld-Rechnungen (Herr Schmidt 28.12.2026):**
  - RE 2626888: Im Leergut-Konto druckt BSI einen NEUEN SALDO von 0 als leere Spalte (`15 Ka. 20x0,5l BV Sa  1  2  3  1-  1,50  1,50-`). `LeergutAufteilen` nahm die letzte Zahl (3) als neuen Saldo, fand keine Zuordnung und meldete „Pfand nicht in Lieferung und Rücknahme aufteilbar“. Jetzt zweiter Versuch mit NEU = 0 (alle Werte ALT/LIEFERUNG/ZURÜCK, ALT + DIFF = 0): Lieferung 2, Rücknahme 3. Betrag und Pfandsumme waren vorher schon richtig (eine Position mit der Differenz).
  - RE 2627322 (2 Lieferscheine), RE 2627336 (6, Minus-Rechnung): „Mehrere Lieferscheine … In der E-Rechnung steht nur der erste“ war eine Warnung. Der BSI-Parser füllt jetzt wie XL2E das Feld `f_Lieferscheine` („29352 vom 23.12.2026; 29426 vom 23.12.2026“), daraus entsteht der Freitext BT-22 (`LieferscheineSetzen`, seit 1.39.0); BT-16/BT-72 bleiben der erste Lieferschein. Meldung nur noch Info. Gilt für PDF2E und TXT2E (gemeinsamer Parser); bei TXT2E-Rechnungen mit mehreren Lieferscheinen (Gessner) steht der Freitext damit neu in der E-Rechnung.
- Testmuster `tests/pdftotext*/Rechnung_2626888|2627322|2627336.txt`, Prüfung in `test_flaschen_liter`. XL2E unverändert 1.56.5, Starter 1.4.3. Mappen-Änderungen: keine.

## Starter 1.4.3 / PDF2E 1.64.5 / XL2E 1.56.5 / TXT2E 1.36.5 – 28.12.2026

- **Stammdaten mit gesetztem AutoFilter (Krug 28.12.2026, PDF2E 1.64.3):** Beim Bearbeiten der REWE-Zeilen im Blatt Empfaenger mit Filter war Getränke Ziegler (Kd 10546) zeitweise weg. Ursache (aus dem Code, Excel-Verhalten noch per Test bei Frank zu bestätigen): Die letzte Zeile wurde überall mit `Cells(Rows.Count, sp).End(xlUp).Row` bestimmt, das vom Filter ausgeblendete Zeilen am Ende überspringt. Neue Datensätze (Empfänger beim Einlesen, Lieferorte, Pfandartikel, Zahlungskonditionen, Brauerei, Einstellungen, Empfänger-Import, Protokoll, Stapel) konnten so in einer ausgeblendeten Zeile landen; `ZeileSpeichern` las dort die ID des alten Datensatzes und überschrieb ihn im Backend (Spalten, die die Neuanlage nicht setzt, blieben vom alten Datensatz). `TabellenZeile` fand ausgeblendete Empfänger am Ende nicht, `Range.Find(LookIn:=xlValues)` (Brauerei, Einstellungen, Arbeitsplatz, Mailvorlage) durchsucht ausgeblendete Zeilen grundsätzlich nicht.
- Neu in `modHilfen`: `LetzteZeile(ws, spalte)` (liest die Spalte als Formel-Array bis zum Ende von `UsedRange`, unabhängig von Filter und ausgeblendeten Zeilen) und `ZeileMitSchluessel(ws, schluessel)` (wie `TabellenZeile`, für jedes Blatt). Alle `End(xlUp)`-Stellen in PDF2E, XL2E und TXT2E ersetzt (160), `Find` in `PlatzWert`, `SchluesselWert`, `CodeEinstellungenBlatt` und `modMail` ebenso.
- `BlattLaden`: alte Zeilen werden nicht mehr mit `ClearContents` geleert, sondern im selben Schreibvorgang wie die Daten mit leeren Werten überschrieben; danach wendet `FilterNeuAnwenden` einen gesetzten Filter neu an (vorher blieb die Ausblendung an der Zeilennummer, die Inhalte verschoben sich darunter).
- `DatenBlattGeaendert`: Betrifft eine Änderung bei gesetztem Filter sichtbare und ausgeblendete Zeilen (Einfügen mehrerer Zellen), werden ausgeblendete Zeilen, die vom Backend abweichen (`ZeileWieBackend`), nicht gespeichert; Meldung, Protokoll-Warnung, Neuladen. Eine einzelne ausgeblendete Zeile (vom Programm geschrieben) wird wie bisher gespeichert.
- Anwenderhilfe: Absatz „Mit dem Excel-Filter arbeiten“. Starter unverändert 1.4.3 (schreibt nur beim Start ins Blatt Arbeitsplatz). Mappen-Änderungen: keine (Code aus dem ZIP übernehmen).
- Nach dem Update bei Krug prüfen (Stand 1.64.3 vom 28.12.): Empfänger mit „Geändert am“ 28.12.2026 auf fremde Werte (z. B. REWE-Markt mit G5, ZR-Nummer oder Kunden-IBAN von Ziegler), Ziegler-Zeile auf „Automatisch angelegt am 28.12.2026“ und fehlende Vorgabe G5 / ZR-Nummer 2700040 / Kunden-IBAN; Vergleich mit der Tagessicherung vom 27.12.

## Starter 1.4.3 / PDF2E 1.64.4 / XL2E 1.56.4 / TXT2E 1.36.4 – 28.12.2026

- **Spaltenüberschriften im Blatt Empfaenger (Frank 28.12.2026, Installation Krug):** Nach dem Laden aus der Datenbank (frischer Platz über den Starter) standen in den Spalten L–N die internen Feldnamen `KIBAN`, `StNr`, `GSMail` (bei älteren Mappen ebenso `ZRNummer`, `WEGLN`, `KGLN`), weil `BlattLaden` leere Überschriften mit dem Feldnamen füllte und erst das Einlesen sie umbenannte. Jetzt ruft `BlattLaden` für Empfaenger `EmpfaengerSpaltenSicherstellen` (neu, `modEinlesen`) auf: lesbare Überschrift mit Hinweis, vorhandene Feldnamen werden umbenannt. Allgemeiner Rückfall `SpaltenTitel` in `modDaten` (auch Lieferorte `Strasse` → `Straße`). `ZRSpalteSicherstellen` überschreibt keine unbekannte Überschrift mehr.
- **Folgefehler behoben:** Empfänger-Import ordnet Listenspalten über die Überschrift zu; solange im Blatt `KIBAN` stand, wurde eine Spalte „Kunden-IBAN“ der Liste nicht übernommen. TXT2E-Gutschrift (Händlersuche über Steuernummer/Kunden-IBAN) erkennt zusätzlich die Feldnamen.
- Vorlage (`build_xlsx.py`): Blatt Empfaenger mit den Spalten Kunden-IBAN, Steuernummer, E-Mail Gutschrift samt Hinweisen.
- Starter unverändert 1.4.3. Mappen-Änderungen: keine von Hand; die Überschriften korrigiert das Programm beim nächsten Laden der Stammdaten (Code aus dem ZIP übernehmen, speichern, schließen, neu öffnen).

## Starter 1.4.3 / PDF2E 1.64.3 / XL2E 1.56.3 / TXT2E 1.36.3 – 27.12.2026

- **Einrichtung prüfen nach Update (Franks Test PDF2E 1.64.2, frischer Platz über den Starter):** „Standard-Bankkonto: keins“, obwohl im Backend ein Konto mit `x` steht. Ursache: `DatenStart` lädt beim Start nur Einstellungen und Brauerei; `PruefeStammdaten` (gemeinsames Modul `modEinrichtung`) las Bankkonten und Zahlungskonditionen aus dem Blatt, also den Stand der Mappe aus dem ZIP. Ebenso zeigte die Standard-Zahlungskondition den Vorgabewert der leeren Mappe statt des Kundenwerts. Jetzt lädt `PruefeStammdaten` beide Blätter vorher per `BlattLaden` (Fehler dabei meldet schon die Backend-Prüfung). Rechnungen waren nicht betroffen: Einlesen ruft `StammdatenLaden` für alle Blätter auf.
- Starter unverändert 1.4.3. Mappen-Änderungen: keine (Code aus dem ZIP übernehmen).

## Starter 1.4.3 / PDF2E 1.64.2 / XL2E 1.56.2 / TXT2E 1.36.2 – 27.12.2026

- **Uhrzeit in der Versionsliste (Frank 27.12.2026):** Das Datum in `modProdukt.Versionen` darf die Uhrzeit enthalten (`"27.12.2026 22:32"`), ab dieser Version ist sie Pflicht (`tests/neuerungen_test.py` prüft Format und aktuelle Version). Das Fenster Neuerungen zeigt „TXT2E 1.36.2 vom 27.12.2026, 22:32 Uhr“ und „Bisherige Version: 1.35.8 vom 27.12.2026“, die Zwischenüberschriften ebenso. Ältere Versionen ohne bekannte Uhrzeit bleiben ohne; 1.64.0/1.56.0/1.36.0 (14:48) und 1.64.1/1.56.1/1.36.1 (22:31) sind aus dem Zeitpunkt der Pakete nachgetragen.
- Blatt Versionshistorie: Spalte Datum mit Uhrzeit, wo vorhanden (`VersionshistorieAktualisieren` in `modAnwendung`, `vorlage/build_xlsx.py`).
- Starter unverändert 1.4.3. Mappen-Änderungen: keine (Code aus dem ZIP übernehmen).

## Starter 1.4.3 / PDF2E 1.64.1 / XL2E 1.56.1 / TXT2E 1.36.1 – 27.12.2026

- **Fenster Neuerungen (Franks Test 27.12.2026, TXT2E 1.35.8 → 1.36.0 über Starter 1.4.3):** Überschrift mit Datum der neuen Version („TXT2E 1.36.1 vom 27.12.2026“), Einleitung „Bisherige Version: 1.35.8 vom 27.12.2026“. Datum aus `modProdukt.Versionen`; Uhrzeiten führt die Versionsliste nicht, deshalb nur das Datum.
- **Sprung über mehrere Versionen:** Die Sätze stehen jetzt unter einer Zwischenüberschrift je Version („Version 1.35.9 vom 27.12.2026“), neueste zuerst. Versionen ohne Anwendertext entfallen (Sammelzeile „Dazu kleinere technische Verbesserungen im Hintergrund“), ein gleicher Satz steht nur bei der neuesten Version.
- Starter unverändert 1.4.3. Mappen-Änderungen: keine (Code aus dem ZIP übernehmen).

## Starter 1.4.3 / PDF2E 1.64.0 / XL2E 1.56.0 / TXT2E 1.36.0 – 27.12.2026

- **Neuerungen nach einem Update (Frank 27.12.2026):** Nach einem Update auf eine höhere Version zeigt das Programm einmal ein Fenster „Neuerungen“ (neue UserForm `frmNeuerungen`, Bedienelemente zur Laufzeit wie `frmInfo`): Überschrift mit neuer Version, Einleitung mit der bisherigen Version, scrollbares Textfeld mit den Anwendertexten aller Versionen dazwischen (neueste zuerst, gleiche Sätze nur einmal), Hinweis auf das Blatt Versionshistorie. Neues gemeinsames Modul `modNeuerungen` (`NeuerungenZeigen(bisher, neu)`, `NeuerungenText`, `VersionsVergleich`).
- **Anwendertexte:** neue Funktion `Neuerungen` in jedem `modProdukt` mit einem kurzen Satz je Version ohne Programmier-Begriffe, `""` = nur intern (erscheint nicht, das Fenster fasst sie als „kleinere technische Verbesserungen“ zusammen). Nachgetragen ab PDF2E 1.56.0, XL2E 1.48.0, TXT2E 1.20.0 (ältester Stand, von dem Kunden kommen können); für ältere Versionen verweist das Fenster auf die Versionshistorie. Neuer Test `tests/neuerungen_test.py` (läuft auch in `pakete.py`): jede neue Version braucht einen Eintrag.
- **Starter 1.4.3:** Statt der Meldung „… wurde auf Version x umgestellt (bisher y)“ ruft der Starter nach dem Öffnen der Programmmappe `NeuerungenZeigen` auf, nur bei einem Update nach oben (nicht bei Vorversion oder Rückschritt). Fehlt das Makro (ältere Programmversion) oder schlägt es fehl, kommt die bisherige Meldung, der Grund steht in `Starter.log`; der Start läuft immer weiter. Signatur-, Rückschritt- und Selbst-Update-Logik unverändert. So gibt es nach einem Update genau eine Meldung.
- Neues Makro `<Produkt>_Neuerungen` (Alt+F8): Neuerungen seit einer wählbaren Version anzeigen, z. B. zum Ausprobieren.
- Anwenderhilfe (Abschnitt „Nach einem Update“) und Installationsanleitung ergänzt.
- Mappen-Änderungen: keine an Blättern. Neu im VBA-Projekt: Modul `modNeuerungen` und UserForm `frmNeuerungen` (`.frm` + `.frx`), beide aus dem ZIP mit importieren. Starter: `modStarter.bas` aus dem ZIP in `Start.xlsm` übernehmen.

## Starter 1.4.2 / PDF2E 1.63.11 / XL2E 1.55.11 / TXT2E 1.35.11 – 27.12.2026

Paket für die Installationen bei allen Kunden (Frank 27.12.2026: alle Kunden auf einen Stand, neuer Starter überall).

- **Saalfeld-Korrekturen aus PR 53/54 übernommen** (PDF2E 1.61.10/1.61.11, XL2E 1.53.8/1.53.9, TXT2E 1.33.10/1.33.11, Abschnitte unten): Sammelkunden im Stapel ohne wiederholte Meldung, Lieferort mit mehrzeiligem Namen, Leergut-Konto ohne Saldo-Spalten, Beleg ohne Betrag. Bis 1.63.10 fehlten sie im neuesten Stand.
- Enthält außerdem Starter 1.4.2 (signiertes Internet-Update, Kanal je Kunde), qpdf ohne cmd.exe (1.63.8), einziges Bankkonto als Standard (1.63.9) und Zahlungsziel mit Wörtern vor der Tageszahl (1.63.10).
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## Starter 1.4.2 / PDF2E 1.63.10 / XL2E 1.55.10 / TXT2E 1.35.10 – 27.12.2026

- **Zahlungsziel mit Wörtern vor der Tageszahl (Franks Test 27.12.2026, TXT2E 1.35.8, Fristo RE 2607448):** Gedruckt war „Zahlungsziel: Monatsrechnung 30 Tage, 3 % Skonto“, im XML standen „Zahlbar sofort ohne Abzug.“ und Fälligkeit = Rechnungsdatum. `ZahlungszielLesen` (`modParserBSI`) und das Skonto-Muster in `SkontoZeile` (`modAdapterSmartTools`) erwarteten die Zahl direkt hinter „Zahlungsziel:“; dadurch galt still die Standard-Kondition. Jetzt sind Wörter vor der Zahl und „30Tage“ ohne Leerzeichen erlaubt (in den vorhandenen Spool-Mustern zwei solche Fälle, alle übrigen Zahlungsziele unverändert erkannt). Die Tage zählen ab Rechnungsdatum (Gessner 07.12.2026, Frage 3b; RE 2607448: 01.12. + 30 = 31.12.2026). Ist der Skonto schon abgezogen (Zeile „Skonto … 226,86-“), bleibt es wie bisher bei keiner weiteren Skonto-Angabe (#SKONTO#).
- **Warnung statt stiller Standard-Kondition:** Beginnt eine Zeile mit „Zahlungsziel“, ohne dass Tage lesbar sind, meldet das Protokoll eine Warnung (Fälligkeit und Zahlungsbedingung prüfen).
- Test `spool_test.py` prüft die Muster direkt aus dem VBA-Quelltext.
- Starter unverändert (1.4.2).
- Mappen-Änderungen: keine.

## Starter 1.4.2 / PDF2E 1.63.9 / XL2E 1.55.9 / TXT2E 1.35.9 – 27.12.2026

- **Einziges Bankkonto gilt als Standard (Franks Test 27.12.2026, TXT2E 1.35.8, Gessner):** „Einrichtung prüfen“ warnte „Standard-Bankkonto: keins“, obwohl im Blatt Bankkonten nur ein Konto steht; ohne `x` blieb beim Einlesen auch das Bankkonto der Rechnung leer. Neu `StandardBankkontoZeile` (gemeinsames Modul `modHilfen`): Konto mit `x`, sonst das einzige Konto im Blatt. Genutzt beim Einlesen (`f_Konto`, wenn der Empfänger kein eigenes Konto vorgibt) und in „Einrichtung prüfen“ (OK mit Hinweis „Einziges Konto …, gilt automatisch als Standard“). Bei mehreren Konten ohne `x` bleibt die Warnung. Zahlungskonditionen unverändert.
- Starter unverändert (1.4.2).
- Mappen-Änderungen: keine.

## Starter 1.4.2 / PDF2E 1.63.8 / XL2E 1.55.8 / TXT2E 1.35.8 – 27.12.2026

- **XL2E/TXT2E, Briefpapier als PDF – qpdf ohne cmd.exe (Franks Test 27.12.2026, Malwarebytes „Exploit.OfficeSpawningBatchCommands“):** `QpdfAufruf` (gemeinsames Modul `modBriefpapierPdf`) startete qpdf über `cmd /c qpdf … > Datei 2>&1`. Malwarebytes blockiert, dass Excel `cmd.exe` startet; betroffen waren die stille Einrichtungsprüfung beim Start (`qpdf --version`), die Seitenzahl (`--show-npages`) und das Unterlegen des Briefpapiers. Jetzt startet `QpdfAufruf` qpdf.exe direkt per Windows-API (`CreateProcessW`, unsichtbar mit `CREATE_NO_WINDOW`, 32- und 64-Bit-Office), Ausgabe und Fehlerausgabe gehen über ein vererbbares Dateihandle in eine Textdatei im TEMP-Ordner, der Exit-Code kommt aus `GetExitCodeProcess`. Kein Kommandointerpreter mehr beteiligt (gleiches Startmuster wie pdftotext in PDF2E). Lehnt Windows bzw. der Virenschutz den Start ab, nennen „Einrichtung prüfen“ und das Erzeugen der Rechnung den Grund verständlich (Windows-Fehlercode, Hinweis auf Virenschutz/IT-Betreuer). Hängt qpdf länger als 120 Sekunden, wird es beendet und gemeldet.
- PDF2E: Programm unverändert, neue Nummer für das komplette ZIP.
- Mappen-Änderungen: keine.

- **Starter, Fehlerbehebung (Franks Test 26.12.2026):** Eine alte `Start.version.txt` (1.3.3, ohne Signatur) im Update-Ordner setzte den Starter von 1.4.1 auf 1.3.3 zurück, damit fiel die Signaturprüfung weg. Jetzt kein Selbst-Update mehr auf einen Starter vor 1.4.0 (`STARTER_MIN_VERSION`), weder aus dem Web noch aus dem Update-Ordner; das Log nennt den Grund. Rückschritt ab 1.4.0 bleibt möglich. Der Update-Ordner bleibt bewusst ohne Signaturpflicht (Kundennetz, von Hand befüllbar), ebenso der Programm-Rückschritt.
- **Starter:** Der Hinweis neben „Update-URL“ aus Starter-Blättern bis 1.3.3 („Leer = Standard …“) wird beim Öffnen mit Umschalt bzw. bei `StarterEinrichten` durch den aktuellen ersetzt (leer = kein Internet-Update).

## Starter 1.4.1 / PDF2E 1.63.7 / XL2E 1.55.7 / TXT2E 1.35.7 – 26.12.2026

- **Starter:** öffentlicher Schlüssel (`OEFFENTLICHER_SCHLUESSEL`, RSA-2048, erzeugt von Frank mit `SchluesselErzeugen.ps1` am 26.12.2026) eingetragen. Damit ist das signierte Internet-Update aktiv, sobald im Starter-Blatt ein Kanal eingetragen ist.
- Programmcode unverändert, neue Nummern für das komplette ZIP. Mappen-Änderungen: keine.

## Starter 1.4.0 / PDF2E 1.63.6 / XL2E 1.55.6 / TXT2E 1.35.6 – 24.12.2026

- **Starter, Internet-Update mit Signatur (Schlüsselpaar):** Bis 1.3.3 stand der HMAC-Schlüssel lesbar in jedem Starter und damit auch in der Starter-Datei auf dem Webspace. Wer Schreibzugriff auf den Webspace bekam, hätte eine manipulierte Mappe gültig „unterschreiben“ können. Jetzt:
  - Die Versionsdatei trägt `Sha256=` (Prüfsumme der Datei) und `Signatur=` (RSA-2048, PKCS#1 v1.5, SHA-256) über `Starter-Signatur-1|<PRODUKT>|<Version>|<Groesse>|<Sha256>`. Das Produkt gehört zum signierten Text, eine TXT2E-Signatur passt also nicht für PDF2E oder den Starter.
  - Im Starter steht nur der öffentliche Schlüssel (`OEFFENTLICHER_SCHLUESSEL`, Prüfung mit `BCryptVerifySignature`, Windows-Bordmittel). Der private Schlüssel liegt nur beim Betreuer. Ist die Konstante leer, lädt der Starter nichts aus dem Web.
  - Versionsdateien im alten Format (`Pruefsumme=`) werden aus dem Web abgelehnt. Im Update-Ordner gelten sie als unsigniert wie Versionsdateien ohne Prüfsumme (Kundennetz, wie bisher).
  - Keine Übergangszeit mit beiden Verfahren: Noch kein Kunde nutzte das Internet-Update.
- **Starter, Kanal je Kunde:** Den gemeinsamen Standardkanal gibt es nicht mehr. „Update-URL“ enthält den Kanal des Kunden (nur der Name genügt, `https://office-dev.de/updates/` wird davorgesetzt) oder eine vollständige Adresse. **Leer oder `aus` = kein Internet-Update.**
- **Veroeffentlichen.ps1:** signiert mit dem privaten Schlüssel (Kennwortabfrage), `-Kunde Name[,Name]` bzw. `-Kunde alle` mit Kanälen aus `Kanaele.txt` (nur beim Betreuer), `-NeuerKunde Name` legt einen Kanal mit Zufallsnamen an, `-Kanal` weiterhin für den Testkanal. FTP-Kennwort wird in der Konsole abgefragt (statt Get-Credential-Fenster); bei 530 klare Meldung und neue Abfrage beim nächsten Lauf. Rückschritt mit `-Version` prüft die Signatur der archivierten Versionsdatei.
- **Neu: SchluesselErzeugen.ps1** erzeugt einmalig das Schlüsselpaar; der private Schlüssel wird mit einem Kennwort verschlüsselt (PBKDF2, AES-256) gespeichert. `Schluessel.txt` entfällt.
- Programmcode unverändert, neue Nummern für das komplette ZIP. Mappen-Änderungen: keine. Der neue Starter wird einmalig auf jeden Platz gebracht (von Hand oder über den Update-Ordner); im Starter-Blatt bei „Update-URL“ den Kanal des Kunden eintragen.

## Starter 1.3.3 / PDF2E 1.63.5 / XL2E 1.55.5 / TXT2E 1.35.5 – 24.12.2026

- **Starter, Fehlerbehebung (Franks Internet-Test 24.12.2026):** `https://www.office-dev.de/...` leitet mit 301 auf `https://office-dev.de/...` um. `MSXML2.XMLHTTP` folgte dieser Umleitung auf einen anderen Hostnamen nicht, im Log stand „HTTP-Status 0“, und es blieb bei der alten Version. Jetzt:
  - Standardadresse `https://office-dev.de/updates/<Kanal>` (ohne www), ebenso `WebUrl` in `Veroeffentlichen.ini` und die Doku. Eine eingetragene Update-URL mit `www.office-dev.de` stellt der Starter selbst um.
  - Liefert XMLHTTP Status 0 ohne Zeitüberschreitung, versucht der Starter es einmal mit `MSXML2.ServerXMLHTTP` (folgt Umleitungen). Antworten 301/302/303/307/308 verfolgt er selbst (höchstens 3) und schreibt sie ins Log.
  - Status 0 wird im Log erklärt (Adresse falsch, Internet/Firewall/Proxy, Zertifikat oder Umleitung) und nennt die abgerufene Adresse.
- Programmcode unverändert, neue Nummern für das komplette ZIP. Mappen-Änderungen: keine.

## Starter 1.3.2 / PDF2E 1.63.4 / XL2E 1.55.4 / TXT2E 1.35.4 – 23.12.2026

- **Starter-Version im Blatt sichtbar (Frank 23.12.2026):** Zelle A1 zeigt „Starter 1.3.2 für TXT2E“, automatisch aus `STARTER_VERSION` und dem Eintrag „Produkt“. Gesetzt beim Öffnen mit Umschalt, bei `StarterEinrichten`, bei einem Startfehler und beim Selbst-Update (die neue Mappe bekommt gleich die neue Version). Ein normaler Start ändert die Mappe nicht; war sie gespeichert, bleibt sie es (keine Speichern-Rückfrage nur wegen des Titels).
- Programmcode unverändert, neue Versionsnummern nur für die ZIPs mit Starter 1.3.2 (Franks Regel: jede Lieferung als komplettes ZIP). Mappen-Änderungen: keine.

## Starter 1.3.1 / PDF2E 1.63.3 / XL2E 1.55.3 / TXT2E 1.35.3 – 23.12.2026

- **Starter, Fehlerbehebung (Frank 23.12.2026):** Steht vor einem absoluten Pfad ein unsichtbares Zeichen (bei Frank ein Tabulator vor dem Backend-Pfad), erkannte der Starter ihn nicht als absolut und schrieb `C:\StarterTest\Platz\ C:\StarterTest\Daten\TXT2E_Daten.accdb` ins Tool. Jetzt säubert der Starter jeden Eintrag beim Lesen (Tabulator, Zeilenumbruch, geschütztes Leerzeichen, Nullbreite-Zeichen, BOM, Anführungszeichen außen). Das gilt für Bereich 1, Bereich 2 und die Werte, die ins Blatt „Arbeitsplatz“ gehen. Ein Pfad mit Laufwerk oder `\\SERVER` mitten im Text wird mit klarer Meldung abgelehnt, statt ihn umzurechnen.
- **Starter:** `StarterEinrichten` (und Öffnen mit Umschalt) ergänzt in älteren Starter-Blättern die Zeile „Update-URL“ unter „Programmordner lokal“ (leer = Standard). `StarterEinrichten` meldet danach, dass gespeichert werden muss. Vorlage `Start.xlsx`: Hinweis auf `StarterEinrichten` in Zeile 3.
- **Programm (gemeinsam):** `PfadBereinigt` entfernt dieselben unsichtbaren Zeichen und typografische Anführungszeichen, damit auch von Hand eingetragene Pfade in Einstellungen/Arbeitsplatz robust sind.
- Mappen-Änderungen: keine. Ein falscher Wert im Blatt „Arbeitsplatz“ wird beim nächsten Start über den Starter überschrieben.

## PDF2E 1.63.2 / XL2E 1.55.2 / TXT2E 1.35.2 – 23.12.2026

- Fehlerbehebung (Frank 23.12.2026): Von groß nach klein stand das Ablagefenster noch über den Schaltflächen. Schaltflächen und Fenstergröße wuchsen um etwa Faktor 1,21, der Abstand zur Excel-Ecke nur um 1,01: GetDpiForWindow lieferte offenbar nicht die Skalierung des Bildschirms (vermutlich wegen der DPI-Einstellung des VBA-Threads, nicht geprüft). Jetzt wird die Skalierung an Excel selbst gemessen (Window.PointsToScreenPixelsX über 1000 Punkte, geteilt durch den Zoom); GetDpiForWindow nur noch als Ersatz.
- Mappen-Änderungen: keine.

## PDF2E 1.63.1 / XL2E 1.55.1 / TXT2E 1.35.1 – 23.12.2026

- Fehlerbehebung (Frank 23.12.2026, Bildschirme 3840x2160 und 2560x1440): Nach dem Verschieben von Excel vom großen auf den kleinen Bildschirm stand das Stapelfenster ganz oben über dem Menüband. Ursache vermutlich: Umrechnung Punkte/Pixel mit der Skalierung des Hauptbildschirms und Zurechtrücken auf den Bildschirm Schritt für Schritt. Jetzt hat jedes Fenster eine Wunschlage (Abstand zu Excel in Pixeln bei 100 %, Registry „P;x;y;b;h“), umgerechnet mit der Skalierung des Bildschirms, auf dem Excel steht (GetDpiForWindow). Muss das Fenster wegen Platzmangel verschoben werden, bleibt die Wunschlage erhalten und wird so gespeichert; zurück auf dem alten Bildschirm stimmt die Lage wieder.
- Mappen-Änderungen: keine.

## PDF2E 1.63.0 / XL2E 1.55.0 / TXT2E 1.35.0 – 23.12.2026

- Neu (Frank 23.12.2026): Ablage- und Stapelfenster sitzen relativ zum Excel-Fenster. Gemerkt wird der Abstand zur linken oberen Ecke des Excel-Fensters der Programmmappe (Registry-Wert „R;dx;dy;b;h“; alte Einträge gelten bis zum nächsten Speichern als Bildschirmposition). Wird Excel verschoben, auch auf einen anderen Bildschirm, ziehen die Fenster mit (modFenster.FensterFolgenPruefen per OnTime jede Sekunde, solange eines geladen ist; Abmeldung in FensterBeenden beim Schließen der Mappe). Die Fenster gehören jetzt zum Excel-Fenster (Windows-Besitzer): Excel minimiert, dann unsichtbar, Excel wiederhergestellt, dann wieder da. Immer ganz auf dem Bildschirm.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.62.0 / XL2E 1.54.0 / TXT2E 1.34.0 – 23.12.2026

- **Pfand-Artikelnummer für REWE** (Gessner): REWE ordnet Positionen über die Artikeltabelle zu, die Gessner mit den BSI-Nummern 99020, 99022, 99201, 99202 geschickt hat. In der E-Rechnung (BT-155) stand bisher die kurze Nummer aus dem Leergut-Konto (20, 22, 201, 202). In allen bisherigen Gessner-Spools gilt: Leergut-Nr. + 99000 = BSI-Nummer der Rückgabeliste (2, 10, 11, 20, 22, 30, 201, 202, 500).
  - Neue Einstellung **Pfand-Artikelnummer Basis**. Gesetzt (z. B. `99000`) = Pfandpositionen bekommen in BT-155 Basis + Leergut-Nr., wenn die Leergut-Nr. eine reine Ziffernfolge kleiner als die Basis ist. Leer (Standard) = unverändert, also keine Änderung für andere Kunden.
  - Intern (Blatt Pfandartikel, GTIN-Suche, Protokoll) bleibt die kurze Leergut-Nr.
  - Gemeinsame Module modEinlesen (neue Funktion PfandArtikelnummer), modAdapterSmartTools, modAdapterStub, modDaten (legt die Einstellung beim Start leer an).
- Basis: main (PDF2E 1.61.9 / XL2E 1.53.7 / TXT2E 1.33.9). Die Stände aus PR 53/54 (1.61.10/1.61.11 usw.) sind **nicht** enthalten.
- Mappen-Änderungen: keine (die Einstellungszeile legt das Programm selbst an). Bei Gessner `Pfand-Artikelnummer Basis` = `99000` eintragen.

## PDF2E 1.61.11 / XL2E 1.53.9 / TXT2E 1.33.11 – 22.12.2026

Drei auffällige Saalfeld-Rechnungen vom 02.01.2026 (aufbauend auf 1.61.10, PR 53):

- **RE 2600014 – Lieferort mit mehrzeiligem Namen:** Der Name des Lieferorts steht auf drei Zeilen („Klaus-Martin“ über, „Stöcker“ in und „SV Orlamünde e.V./ Abt. Darts“ unter der Zeile „Lieferung an:“), der Ort „Eichenberg“ rechts unter der Straße. Bisher wurde nur „Stöcker“ als Name übernommen und „SV Orlamünde …“ als Ort, der richtige Ort fehlte. Jetzt setzt `LieferungAnLesen` (modParserBSI) den Namen aus allen Zeilen der Namensspalte zusammen und nimmt den Ort aus der rechten Spalte; „ILN:“ ohne Nummer wird übergangen. Die PLZ des Lieferorts druckt BSI in diesem Layout nicht, die Warnung „Lieferort ohne PLZ“ bleibt also, bis die PLZ einmal im Blatt Lieferorte steht.
- **RE 2600013 – Leergut-Konto ohne Saldo-Spalten (Barverkauf):** Das Leergut-Konto hat nur LIEFERUNG, ZURÜCK, DIFF. Die Aufteilung in Lieferung und Rücknahme erwartete immer einen NEUEN SALDO und meldete bei allen vier Zeilen „Pfand nicht aufteilbar“ (auch bei den Einzelflaschen „Flasche 0,08Euro“). Jetzt erkennt der Parser die Kopfzeile ohne SALDO und teilt nur nach Lieferung − Zurück = Differenz auf (z. B. Lieferung −2 durch Rückware, Rücknahme 3). Die Kopfzeile „LIEFERUNG ZURUECK DIFF. …“ steht nicht mehr als „Nicht übernommen“ im Protokoll.
- **RE 2600011 – Beleg ohne Betrag:** Barverkauf, nur Leihgeräte (Biertischgarnitur) zurückgenommen, keine berechnete Position, Rechnungsbetrag 0,00. Bisher Fehler „Kein MwSt-Satz“ und „Keine Positionen vorhanden“. Neu `modPruefen.BelegOhneBetrag`: Status „OK - keine E-Rechnung nötig (Beleg ohne Betrag)“, keine weitere Prüfung, „E-Rechnung erzeugen“ weist nur darauf hin, „E-Mail erstellen“ bietet die Original-PDF an, im Stapel erledigt.
- Testmuster `tests/pdftotext*/Rechnung_26000{11,13,14}.txt` (Poppler; unter Windows/Xpdf nicht nachgestellt).
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen. Eine im Blatt Lieferorte schon angelegte Zeile für RE 2600014 mit dem falschen Ort („… SV Orlamünde e.V./ Abt. Darts, Dorfstraße 4“) kann gelöscht werden.

## PDF2E 1.61.10 / XL2E 1.53.8 / TXT2E 1.33.10 – 22.12.2026

- **Sammelkundennummern im Stapel** (Saalfeld 22.12.2026): Beim Prüfen mehrerer Rechnungen im Stapelfenster kam bei jeder Rechnung eines Sammelkunden eine Meldung mit dem zusammengesetzten Schlüssel „Kundennr. / Name / PLZ“ („Die Änderung wurde NICHT gespeichert: … gibt es schon“). Ursache: `TabellenZeile` suchte den Empfänger mit `Range.Find` exakt, das Backend speichert Schlüssel aber ohne Leerzeichen am Rand (`DbWert`) und mit eindeutigem Index ohne Groß-/Kleinschreibung. Fehlt z. B. die PLZ, endet der Schlüssel auf „/ “; nach dem Neuladen aus dem Backend stand er ohne Leerzeichen im Blatt, wurde nicht wiedergefunden, bei jeder Rechnung neu angelegt und vom Backend als doppelt abgelehnt. Außerdem wertete `Find` `* ? ~` als Platzhalter und übersprang ausgeblendete (gefilterte) Zeilen.
- `TabellenZeile` (modHilfen) vergleicht jetzt selbst: ohne Leerzeichen am Rand, ohne Groß-/Kleinschreibung, alle Zeilen. Neue Empfänger und Lieferorte werden mit getrimmtem Schlüssel ins Blatt geschrieben (modEinlesen). Bestehende Einträge bleiben gültig, nichts muss nachgepflegt werden.
- Stapel-Vorprüfung: Kann eine Stammdaten-Änderung trotzdem nicht gespeichert werden, kommt nur noch eine gemeinsame Meldung am Ende (Anzahl + erster Hinweis), die Einzelheiten stehen im Protokoll (modDaten.DatenHinweiseSammeln/DatenHinweiseZeigen, modStapel). Eingaben des Anwenders in den Stammdatenblättern melden weiterhin sofort.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.61.9 / TXT2E 1.33.9 – 22.12.2026 (XL2E unverändert 1.53.7)

- **Positionen mit „*“ hinter dem Betrag im Layout Flaschen/Liter** (Gessner, Spool L400_261221_08361191, RE 2607448 Fristo SE): Positionen wie `3900 Gessner Bock 20/0,5 BV 80 1.600 800,000 8,49 679,20 *` mit Folgezeile „15 % Preisnachlass“ wurden nicht als Position erkannt (das Muster für Flaschen/Liter erlaubte kein Sternchen am Ende, das allgemeine BSI-Muster schon). Vier Positionen über 3.578,40 € fehlten, die Prüfung meldete Warenwert 3.163,94 statt 6.742,34 usw. Die Rechnung selbst geht auf (Warenwert 7.562,00 − Maut 400,40 − 192,40 − Skonto 226,86 = 6.742,34; + Pfand 2.076,00 = 8.818,34; + 19 % = 10.493,82). Jetzt erlauben Positions- und Stückmuster für Flaschen/Liter ein „*“ am Ende; „15 % Preisnachlass“ wird an die Bezeichnung gehängt (der Preis ist schon der Nachlasspreis, 80 × 8,49 = 679,20). Betrifft modParserBSI (PDF2E und TXT2E).
- Alle früheren Gessner-Spool-Dateien im Python-Nachbau weiter mit stimmigen Summen.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.61.8 / XL2E 1.53.7 / TXT2E 1.33.8 – 21.12.2026

(1.61.7 / 1.53.6 / 1.33.7 waren der verworfene Excel-2007-Stand, Nummern nicht wiederverwendet.)

- **Ablagefenster unter Office 2024 / Microsoft 365** (Saalfeld 21.12.2026, Office 2024 64 Bit): Microsoft sperrt dort ActiveX-Steuerelemente ab Werk (entspricht „Alle Steuerelemente ohne Benachrichtigung deaktivieren“). Das ListView im Ablagefenster ließ sich nicht anlegen, Fehler -2146762748 (&H800B0004, „Der Antragsteller gilt … nicht als vertrauenswürdig“). Das Stapelfenster erschien, weil es still auf eine einfache Liste ausweicht. Die Sperre lässt sich nicht per Code umgehen. Jetzt: klare Meldung mit Abhilfe im Protokoll, Zeile „ActiveX (Trust Center)“ in Einrichtung prüfen, Diagnose zeigt DisableAllActiveX aus der Registry; kein neuer Versuch bei jedem Blattwechsel (erst nach neuem Öffnen oder über die Ablage-Diagnose). Abhilfe am PC: Trust Center > ActiveX-Einstellungen, zweite oder dritte Option, Excel neu starten.
- **Dateiauswahl merkt den Ordner** (Frank 21.12.2026): „PDF einlesen“, „Excel einlesen“ und „Spool einlesen“ öffnen den Ordner der zuletzt gewählten Datei (Registry HKCU\Software\VB and VBA Program Settings\<Tool>\Pfade, je PC und Windows-Benutzer). Gibt es ihn nicht mehr, gilt wie bisher der Eingangsordner. Neue Funktionen modHilfen.DateiauswahlStartordner / DateiauswahlOrdnerMerken.
- Enthält alle Änderungen aus PDF2E 1.61.6 / XL2E 1.53.5 / TXT2E 1.33.6 (PR #49).
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.61.6 / XL2E 1.53.5 / TXT2E 1.33.6 – 17.12.2026

Robustheit (Frank 17.12.2026: „Was passiert bei ungültigen Eingaben, Dateien, Pfaden oder Einstellungen? Keine Abstürze, keine komischen Fehlermeldungen.“)

- **Fehlerbehebung XL2E:** Treber werden seit XL2E 1.46.4 mit der Einheit Tonne (TNE) übernommen, der Smart-Tools-Adapter kannte TNE aber nicht. „E-Rechnung erzeugen“ brach bei jeder Rechnung mit Treber ab. TNE ist jetzt hinterlegt (UnitCode 1721 laut Smart-Tools-Codelisten.xlsx).
- **Kein VBA-Debugger mehr:** Die Knöpfe im Stapelfenster, alle Mappen-Ereignisse (Öffnen, Blattwechsel, Eingabe, Doppelklick, Speichern, Schließen), „Info“, „Einrichten“, der verzögerte Start und das Laden per Klick in der Stapelliste fangen unerwartete Fehler ab (neu: modHilfen.EreignisFehler). Bei Blattwechsel, Speichern und Schließen nur ein Eintrag im Protokoll, sonst eine Meldung.
- **Verständliche Fehlertexte:** FehlerMitHinweis erklärt jetzt auch die typischen Excel-/VBA-Fehler (5, 6, 9, 11, 13 „Typen unverträglich“, 91, 429, 438, 462, 1004) sowie Windows-Fehler (Datei nicht gefunden, Zugriff verweigert, Datei gesperrt, Datenträger voll) und Access-Fehler 3024/3049/3343 (Backend fehlt oder ist keine gültige Datenbank).
- **Prüfen** meldet mit Zeile und Spalte: Text statt Zahl oder #WERT! in den Positionen (vorher Abbruch „Typen unverträglich“), unbekannte Einheit, ungültiges Rechnungs-, Liefer-, Einzugs- oder Fälligkeitsdatum, ungültige Rechnungsart, ungültigen Leistungszeitraum, Excel-Fehlerwerte in Pflichtfeldern und Summen, ungültige IBAN des Bankkontos der Brauerei. Eine Zahlungskondition, die es im Blatt Zahlungskonditionen nicht gibt, ist eine Warnung.
- **Falsche Datei gewählt:** Wird weder Rechnungsnummer noch eine Position erkannt, kommt die Meldung „In der Datei wurde keine Rechnung erkannt“ statt vieler Prüffehler (im Stapel als Hinweis der Zeile). Die Dateiauswahl (PDF2E, XL2E) prüft die Endung, auch wenn der Filter mit „*.*“ umgangen wurde.
- **PDF2E:** pdftotext-Fehler werden erklärt (Datei keine/kaputte PDF, PDF geschützt, TEMP nicht beschreibbar). Eine PDF ohne Text (eingescannt) wird erkannt. Zeigt „pdftotext-Pfad“ auf ein anderes Programm, kommt eine Meldung, statt dass Excel hängen bleibt.
- **XL2E:** Lässt sich die gewählte Datei nicht als Excel-Mappe öffnen (keine Excel-Datei, beschädigt, Kennwort), kommt eine klare Meldung statt Excel-Fehler 1004.
- **E-Rechnung erzeugen:** Ein ungültiger „E-Rechnung-Adapter“ wird vor dem Erzeugen gemeldet (vorher erst nach dem Kopieren der PDF).
- **Einrichtung prüfen** zeigt ungültige Werte im Blatt Einstellungen: Ja/Nein-Einstellungen, Auswahlwerte (Pfandart, Firmenlogo-Position, Profil, Rückfrage bei erzeugter Rechnung, Kunden-IBAN bei Lastschrift, Layout-Variante), Einheiten, ganze Zahlen (Backup behalten, Lastschrift Einzug, Zahlungsfrist Zusatztage, Stapel-Grenzen), Zahlen in mm und MwSt-Satz Nullbeleg, Dateinamenszusatz mit unzulässigen Zeichen, Bereiche bei „Kundennummern ohne E-Rechnung“. Bisher galt ein ungültiger Wert still als Vorgabe.
- Meldungen „Einlesen fehlgeschlagen“ und „Erzeugen fehlgeschlagen“ tragen jetzt den Programmnamen im Titel statt „Microsoft Excel“.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.61.5 / TXT2E 1.33.5 – 17.12.2026

- Fehlerbehebung (Gessner, Mail 17.12.2026, Spool L400_261216_12115202, RE 2607368 Getränke Heinemann): In einer Minus-Rechnung (Rückschreibung) druckt BSI eine Rückware mit negativer Menge, aber positivem Betrag („225 Gessner Cola 20/0,5  5-  100-  50,000-  7,90  39,50“ mit „010 ** Rückware **“). Die Summen der Rechnung rechnen mit +39,50. Bisher übernahm modParserBSI die Menge −5, daraus kam der Fehler „Menge x Preis = −39,50, Betrag laut Rechnung = 39,50“. Jetzt gilt der Betrag, die Menge bekommt dasselbe Vorzeichen (+5), mit Info im Protokoll. Gilt für Positionszeilen, Stückartikel und das Tabellenlayout.
- XL2E unverändert (1.53.4), modParserBSI gehört nur zu PDF2E und TXT2E.
- Mappen-Änderungen: keine.

## PDF2E 1.61.4 / XL2E 1.53.4 / TXT2E 1.33.4 – 16.12.2026

- Fehlerbehebung (Frank 16.12.2026): Beim „E-Mail erstellen“ kam mit Backend die Meldung „Zeilen und Spalten bitte nicht mit Excel löschen oder einfügen“. Ursache: modMail.BetreffREWESicherstellen ergänzte die fehlende Zeile „Betreff REWE“ im Blatt Mailvorlage per Zeile einfügen. Das Blatt wurde daraufhin aus dem Backend neu geladen, die Zeile war wieder weg, und die Meldung kam bei jeder E-Mail. Mit Backend wird die Zeile jetzt unten angefügt und gespeichert.
- Mappen-Änderungen: keine. Die Zeile „Betreff REWE“ legt der Code beim nächsten „E-Mail erstellen“ selbst an.

## PDF2E 1.61.3 / XL2E 1.53.3 / TXT2E 1.33.3 – 16.12.2026

- Fehlerbehebung (Frank 16.12.2026): „E-Rechnung anzeigen“ ist auf Start, Rechnung und im Stapelfenster nur noch aktiv, wenn die Datei der E-Rechnung tatsächlich vorhanden ist. Vorher genügte ein Eintrag im Verarbeitungsprotokoll (z. B. RE 2602558: erledigt laut Protokoll, Datei fehlt). Neue Funktion modAnwendung.ERechnungPfad. „E-Mail erstellen“ richtet sich ebenfalls nach der vorhandenen Datei. Die Liste zeigt eine laut Protokoll erzeugte Rechnung weiter als erledigt.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.61.2 / XL2E 1.53.2 / TXT2E 1.33.2 – 16.12.2026

- Änderung Stapelfenster (Frank 16.12.2026): Schaltfläche „Ausgewählte laden“ entfällt, ein Klick in der Liste lädt die Rechnung. Wieder fünf Schaltflächen je Reihe (oben: Nächste Rechnung, Datei anzeigen, Zurückstellen, Stapel leeren, Schließen). Nur wenn die Liste auf einem PC keine Klicks meldet (Verbindung zum Steuerelement fehlgeschlagen, Protokoll-Warnung), erscheint „Ausgewählte laden“ als sechste Schaltfläche. Meldung bei „Nächste Rechnung“ ohne offene Rechnung: „in der Liste anklicken“.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.61.1 / XL2E 1.53.1 / TXT2E 1.33.1 – 16.12.2026

- Korrektur Stapelfenster (Frank 16.12.2026): Eine erledigte Rechnung (E-Rechnung erzeugt) konnte zurückgestellt werden und zeigte dann „zurückgestellt“ in der Spalte Hinweis. Jetzt ist „Zurückstellen“ bei erledigten Rechnungen grau, erledigte zeigen kein „zurückgestellt“ mehr, und die Marke wird auch bei früher erzeugten E-Rechnungen (Verarbeitungsprotokoll) entfernt.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.61.0 / XL2E 1.53.0 / TXT2E 1.33.0 – 16.12.2026

- Neue Funktion Stapelfenster (Frank 16.12.2026):
  - **Fenster offen:** eine einzelne abgelegte oder über die Schaltfläche eingelesene Datei wird unten angehängt und gleich geladen. Ist sie schon im Stapel, wird ihre Zeile geladen. Mehrere auf einmal abgelegte Dateien ergeben weiter einen neuen Stapel (mit der bekannten Rückfrage bei offenen Rechnungen).
  - **Dateien mit mehreren Rechnungen** (TXT2E Spool-Datei, XL2E Sammeldatei): bei offenem Fenster angehängt, wenn sie höchstens „Stapel anhängen bis“ Rechnungen enthalten (neue Einstellung, Standard 5, 0 = nur einzelne Rechnungen), sonst neuer Stapel. Angehängte Spool-Rechnungen merken ihre Spool-Datei in der Spalte Herkunft (für erneutes Aufteilen).
  - **Fenster zu (PDF2E/XL2E):** eine einzelne Datei wird wie gewohnt eingelesen, ohne Fenster, und still ein Stapel mit einer Zeile (Einzelstapel, Zelle N5 im Blatt Stapel). „Stapel anzeigen“ zeigt ihn; er erscheint nie von selbst, fragt nicht beim Schließen und wird von der nächsten einzelnen Datei ohne Rückfrage ersetzt. Besteht ein richtiger Stapel bei geschlossenem Fenster: Ja = Stapel schließen und nur diese Datei, Nein = an den Stapel anhängen (bisher: Stapel behalten, Datei nicht im Stapel). Die Rückfrage gilt jetzt auch für die Dateiauswahl.
  - Neue Schaltfläche **Stapel leeren**: ohne offene Rechnungen sofort, sonst Ja = alle entfernen, Nein = nur erledigte entfernen. Das Fenster bleibt offen.
  - Sechs schmalere Schaltflächen je Reihe; Mindestbreite fast unverändert.
  - TXT2E: Gutschrift-Textdateien ersetzen den Stapel wie bisher.
- Geändert: `modStapel`, `frmStapel`, `modAblage`, `modDaten` (Einstellung), PDF2E/XL2E `modProdukt`, XL2E `modSammel`, TXT2E `modSpool`.
- Mappen-Änderungen: keine. Die Zeile „Stapel anhängen bis“ legt das Programm selbst an. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.60.3 / XL2E 1.52.3 / TXT2E 1.32.3 – 16.12.2026

- Korrektur Stapelfenster (Frank 16.12.2026, Screenshot): Bei der Mindesthöhe waren nur etwa 4,5 Zeilen zu sehen. Die feste Annahme (92 pt) berücksichtigte weder den waagrechten Scrollbalken noch die Bildschirmskalierung.
- Jetzt misst `modFenster.ListViewHoehe` nach dem Füllen der Liste die echte Zeilenhöhe (`LVM_GETITEMRECT`), die Höhe der Kopfzeile (`LVM_GETHEADER`), den Scrollbalken (`SM_CYHSCROLL`) und den Rand und rechnet über die Bildschirm-DPI in Punkte um. Mindesthöhe = 5 ganze Zeilen; ist das Fenster niedriger, wird es sofort vergrößert. Ohne Messung (leere Liste) gilt 112 pt.
- Korrektur XL2E: Kopfzeile bei abgelegten Dateien mit Sammeldatei nannte die Anzahl doppelt („17 abgelegte Dateien, 20 Rechnungen:  20 Rechnungen, 17 erledigt …“), jetzt „17 abgelegte Dateien:  20 Rechnungen, 17 erledigt …“.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.60.2 / XL2E 1.52.2 / TXT2E 1.32.2 – 16.12.2026

- Korrektur (Frank 16.12.2026): Beim Schließen der Mappe blinkten Ablage- und Stapelfenster ununterbrochen und Excel schloss nicht (seit PDF2E 1.60.0 / XL2E 1.52.0 / TXT2E 1.32.0, größenverstellbare Fenster).
- Vermutete Ursache (in Excel nicht nachgestellt): Beim Schließen verbirgt bzw. verkleinert Excel die Fenster; das neue Resize-Ereignis setzte sie sofort wieder auf die Mindestgröße, oder Aktivieren/Deaktivieren beim Schließen zeigte sie wieder an. Beides kann sich gegenseitig auslösen.
- Lösung in `modFenster`:
  - `FensterBeenden` (aus `AblageEntladen`/`StapelEntladen` beim Schließen): 4 Sekunden lang kein Anzeigen (`AblageZeigen`, `FensterZeigen`, Ausrichten), kein Rand-Umschalten, keine Größenkorrektur. Wird das Schließen abgebrochen, ist danach alles wieder normal.
  - Mindestgröße nur noch, wenn das Fenster sichtbar, aufgebaut und nicht minimiert ist und Excel sichtbar und nicht minimiert ist; mehr als 15 Korrekturen in 2 Sekunden gelten als Schleife und werden ausgesetzt.
  - Rand einschalten ohne das Fenster zu aktivieren (`SWP_NOACTIVATE`).
- Enthält PDF2E 1.60.1 / XL2E 1.52.1 / TXT2E 1.32.1 (PR 45).
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen. Falls Excel noch hängt: im Task-Manager beenden.

## PDF2E 1.60.1 / XL2E 1.52.1 / TXT2E 1.32.1 – 16.12.2026

- Korrektur Stapelfenster (Frank): Grau hinterlegt ist jetzt immer die geladene Rechnung, also dieselbe Zeile wie „>“ und Fettschrift. Bisher blieb nach einem Klick auf eine andere Zeile die erste Zeile grau markiert. Ursache: Nach dem Neuaufbau der Liste markiert die ListView von sich aus die erste Zeile; das Entfernen der Markierung (seit 1.56.6 / 1.48.6 / 1.28.8) wirkte nicht. Da die Liste seit 1.58.1 nach einem Klick keinen Fokus behält, ist die Markierung hellgrau statt blau.
- XL2E: Bei einer Sammeldatei stehen Dateiname und Anzahl Rechnungen nur noch einmal in der Kopfzeile des Stapelfensters (bisher dreifach). Übersprungene Kopien werden weiter genannt.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.60.0 / XL2E 1.52.0 / TXT2E 1.32.0 – 16.12.2026

- Neue Funktion alle Produkte (Frank 16.12.2026): **Ablagefenster und Stapelfenster in der Größe änderbar**, Position und Größe merkt sich das Programm je Arbeitsplatz.
  - Ziehbarer Rand per Windows-API (Fensterstil `WS_THICKFRAME`), ohne Eingriff in die Fensterverarbeitung (kein Subclassing). Die Mindestgröße setzt das Fenster im Ereignis `Resize` selbst durch (Franks Wahl „robust“): zieht man kleiner, springt es auf die Mindestgröße.
  - Stapelfenster: Liste, Hinweiszeilen und Schaltflächen ordnen sich nach der Fenstergröße; kleiner = weniger Zeilen mit Scrollbalken, breiter = nur die letzte Spalte (Hinweis) wird breiter (mindestens 300 Punkte wie bisher, darunter waagrechter Scrollbalken). Mindestgröße: alle Schaltflächen sichtbar, 5 Listenzeilen.
  - Ablagefenster: Ablagefläche füllt das Fenster, Mindestgröße 90 × 50 Punkte innen.
  - Merken: Registry des Windows-Benutzers (`HKCU\Software\VB and VBA Program Settings\<Tool>\Fenster`, Werte `Ablage` und `Stapel`), beim Verbergen und Schließen, nur wenn der Anwender das Fenster verschoben oder seine Größe geändert hat. Sonst wie bisher automatisch neben bzw. unter den Schaltflächen. Funktioniert mit schreibgeschützter Programmmappe und übersteht Updates.
  - Mehrere Bildschirme: Liegt die gemerkte Titelleiste auf keinem Bildschirm (`MonitorFromRect`), gilt die Standardposition; sonst wird das Fenster ganz in den Arbeitsbereich dieses Bildschirms geschoben und höchstens so groß wie er. Ungetestet: Bildschirme mit unterschiedlicher Skalierung.
  - Neues Makro `PDF2E_FensterZuruecksetzen` / `XL2E_FensterZuruecksetzen` / `TXT2E_FensterZuruecksetzen` (Alt+F8): gemerkte Lagen löschen, Fenster an der Standardposition neu öffnen.
- Neues gemeinsames Modul `modFenster`; geändert `frmAblage`, `frmStapel`, `modAblage`, `modStapel`, `modProdukt`.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen (neues Modul `modFenster` kommt mit „Alle importieren“), Mappe speichern, schließen, neu öffnen.

## PDF2E 1.59.0 / XL2E 1.51.0 / TXT2E 1.31.0 – 16.12.2026

- Neue Funktion XL2E (Fiedler): **Sammeldatei** mit mehreren Rechnungen in einer Excel-Datei (BSI-Druck für einen Zeitraum oder einen Bereich von Rechnungsnummern, Muster „mehrere RE 2602701-2602704.xlsx“). Bisher las XL2E nur den Kopf der ersten Rechnung und mischte die Positionen aller Rechnungen. Jetzt erkennt XL2E beim Einlesen (Schaltfläche oder Ablagefenster) mehrere Rechnungsköpfe, teilt die Datei in eine Excel-Datei je Rechnung auf (`%TEMP%\XL2E\<Dateiname>\RE_<Nr>.xlsx`, Kopie des Blatts mit Spaltenbreiten und Seiteneinrichtung) und öffnet das Stapelfenster. Neues Modul `modSammel` (nur XL2E).
  - Mehrseitige Rechnungen (ÜBERTRAG) bleiben zusammen; eine neue Rechnung beginnt nach der Summenzeile oder bei neuer Rechnungsnummer.
  - Kopien werden übersprungen (Vermerk „Duplikat“/„Kopie“ im Kopf oder gleiche Rechnung mit gleicher Nummer und gleichem Inhalt), Protokoll-Info. Rechnungen und Gutschriften ohne Nummer werden **nicht** übersprungen (Frank 16.12.2026), Datei `RE_ohne_Nr_<n>.xlsx`.
  - Sammeldateien zusammen mit anderen Excel-Dateien abgelegt: ein gemeinsamer Stapel.
  - Fehlt eine Teildatei später (TEMP aufgeräumt), teilt XL2E die Sammeldatei erneut auf (neue Spalte „Herkunft“ im verborgenen Blatt Stapel, legt der Code selbst an).
- Neue Funktion alle Produkte (Frank 16.12.2026): Einstellung **„Stapel max. Rechnungen“** ersetzt „Stapel max. Dateien“ und zählt die Zeilen im Stapelfenster, auch bei Spool-Dateien (TXT2E) und Sammeldateien. Bei mehr Rechnungen fragt das Programm, ob alle übernommen werden (OK) oder nichts eingelesen wird (Abbrechen); es wird nicht mehr abgeschnitten. Leer = Wert der alten Zeile „Stapel max. Dateien“, sonst 50.
- Gemeinsame Module geändert: `modStapel`, `modAblage`, `modDaten`; XL2E außerdem `modProdukt`, neu `modSammel`; TXT2E `modSpool`.
- Test: `tests/xl_sammel_test.py` (erfundene Sammeldatei mit Folgeseite, Gutschrift ohne Nummer, Kopie, Duplikat; echte Datei über `XL2E_SAMMEL`). Die Fiedler-Datei teilt sich in 4 Rechnungen, alle 4 lesen sich im Parser-Nachbau mit OK.
- Mappen-Änderungen: keine. Die Zeile „Stapel max. Rechnungen“ legt das Programm im Blatt Einstellungen selbst an; die alte Zeile „Stapel max. Dateien“ kann danach gelöscht werden. Komplettes ZIP einspielen (XL2E: neues Modul `modSammel` wird mit „Alle importieren“ übernommen), Mappe speichern, schließen, neu öffnen.

## XL2E 1.50.2 – 16.12.2026

- Korrektur PDF mit Briefpapier (Fiedler RE 2602716, Installation 16.12.2026): Die letzte Spalte der Rechnung (Spalte M mit „€“) kam allein auf eine zusätzliche zweite Seite. Ursache: Excel druckt die Spalten auf diesem PC (Bildschirmskalierung/Drucker) breiter, als `Columns().Width` angibt; die 3 % Reserve aus 1.21.1 reichten nicht (gemessen im PDF: rund 2 % zu breit trotz Reserve).
- Lösung: Nach dem Einrichten der Seite prüft XL2E in der Umbruchvorschau, ob Excel einen senkrechten Seitenumbruch setzen würde (`VPageBreaks`), und verkleinert die Rechnung dann in Schritten von 2 %, bis alle Spalten auf eine Seitenbreite passen. Protokoll-Info „Rechnung von … auf … % verkleinert“; passt es auch bei 10 % nicht, Warnung mit Hinweis auf „Briefpapier-Ränder (mm)“.
- PDF2E und TXT2E unverändert (1.58.1 / 1.30.1).
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.58.1 / XL2E 1.50.1 / TXT2E 1.30.1 – 16.12.2026

- Korrektur Stapelfenster (Frank, Installation Fiedler): Nach dem Klick auf eine Schaltfläche im Stapelfenster (z. B. „Prüfen“) oder beim Zurückwechseln aus dem Blatt ins Fenster sprang die Auswahl auf die erste Rechnung und lud sie; „Prüfen“ prüfte dann diese statt der bearbeiteten Rechnung.
- Ursache: Seit PDF2E 1.56.6 / XL2E 1.48.6 / TXT2E 1.28.8 bleibt keine Zeile markiert (Farben sichtbar). Die Liste behielt aber den Tastaturfokus. Bekommt eine ListView den Fokus ohne markierte Zeile, markiert Windows die erste Zeile und meldet das als Klick.
- Lösung: Nach jedem Klick in der Liste geht der Fokus auf „Nächste Rechnung“, die Liste ist kein Tab-Ziel mehr, und ein solcher Klick wird beim Drücken einer Schaltfläche verworfen (Protokoll-Info „Auswahl … beim Aktivieren des Fensters verworfen“).
- Zusammenführung: enthält PDF2E 1.58.0 / XL2E 1.50.0 / TXT2E 1.30.0 (Spalte E-Mail Gutschrift im Blatt Empfaenger, Backend Schema 9) und PDF2E 1.57.6/1.57.7 / TXT2E 1.29.7/1.29.8 (Aktionsnachlass in Prozent über WARENWERT, Krug RE 2604587).
- Mappen-Änderungen: keine (Spalte E-Mail Gutschrift legt das Programm selbst an). Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.57.7 / TXT2E 1.29.8 – 16.12.2026

- Korrektur: Syntaxfehler beim Kompilieren in `modProdukt.Versionen` (Zeile 1.57.6 bzw. 1.29.7 hatte unverdoppelte Anführungszeichen im Text). Text jetzt mit „…“.
- `tests/vba_struktur_test.py` prüft jetzt auch Zeichenketten: nicht abgeschlossen oder inneres Anführungszeichen nicht verdoppelt.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.57.6 / TXT2E 1.29.7 – 16.12.2026

- Krug RE 2604587 (Sagasser): Die Zeile „Aktion  Eigenbier Flasche  368,00 EU  7,00  25,76-“ über dem WARENWERT (Prozent-Aktion, im Warenwert schon abgezogen) wurde nicht übernommen; dadurch 4 Prüffehler. Sie wird jetzt als Nachlass auf Belegebene (BG-20) übernommen, Warenwert 331,20, Netto 387,00, MwSt 73,53, Rechnungsbetrag 460,53 stimmen.
- Skonto mit Basis vor der Aktion (368,00 statt Warenwert 342,24) erzeugt keine Warnung mehr, wenn die Basis der Summe der Warenpositionen oder der WARENWERT-Zeile entspricht.
- XL2E unverändert (1.49.5).
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.57.5 / XL2E 1.49.5 / TXT2E 1.29.5 – 16.12.2026

- Kosmetik Blatt Einstellungen (Frank): Die Spalte Wert ist nach dem Laden in allen Zeilen gelb hinterlegt (Eingabefeld), wie in der Vorlage. Bisher fehlte die Farbe bei Zeilen, die nachträglich angelegt oder einsortiert wurden.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.57.4 / XL2E 1.49.4 / TXT2E 1.29.4 – 16.12.2026

- Kosmetik Blatt Einstellungen (Frank-Screenshot): Leere Hinweistexte werden beim Start bzw. beim Öffnen des Blatts aus dem Programm nachgetragen (z. B. Einheit Pfand, Briefpapier Seite 1/Folgeseiten (PDF), qpdf-Pfad). Werte bleiben unverändert.
- Die Hinweisspalte ist nach dem sortierten Laden in allen Zeilen grau und kursiv.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.57.3 / XL2E 1.49.3 / TXT2E 1.29.3 – 16.12.2026

- Auslieferung: Das ZIP enthält wieder den Ordner `logo` (in 1.57.2 / 1.49.2 / 1.29.2 fehlte er). Code sonst unverändert.
- Paketbau (`vorlage/pakete.py`): Logo-Ordner ist standardmäßig der Projektordner; ohne Logos bricht der Bau ab.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.57.1 / XL2E 1.49.1 / TXT2E 1.29.1 – 16.12.2026

- Zusammenführung: enthält den Gessner-Stand PDF2E 1.56.7 / XL2E 1.48.7 / TXT2E 1.28.9 (alle bekannten Einstellungen werden automatisch angelegt) und die alphabetische Sortierung der Einstellungen aus 1.57.0 / 1.49.0 / 1.29.0.
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## PDF2E 1.57.0 / XL2E 1.49.0 / TXT2E 1.29.0 – 16.12.2026

- Neu (Frank): Das Blatt **Einstellungen** wird alphabetisch nach Einstellung aus der Datenbank geladen. Gibt es eine Einstellung mehrfach (je Arbeitsplatz), steht die Zeile für alle Plätze zuerst, dann nach Arbeitsplatz.
- Ausgeblendete Zeilen im Blatt Einstellungen werden dabei eingeblendet (sonst stünden darin nach dem Sortieren andere Einstellungen).
- Neue Einstellung „Einstellungen sortieren nach“: `Einstellung` (Standard) oder `Eingabe` (wie bisher). Die Zeile legt das Programm beim Start selbst an.
- Baut auf PR 38 auf (TXT2E 1.28.8 / PDF2E 1.56.6 / XL2E 1.48.6).
- Mappen-Änderungen: keine. Komplettes ZIP einspielen, Mappe speichern, schließen, neu öffnen.

## TXT2E 1.28.1 – 15.12.2026 (PDF2E 1.56.0 / XL2E 1.48.0 unverändert)

- Enthält die Korrektur aus TXT2E 1.27.5 (Gutschrift: Laufzeitfehler 91 beim Einlesen, lokale Variable verdeckte die Lesefunktion) zusätzlich zur Sortierung aus 1.28.0.
- Mappen-Änderungen: keine. Module `modGutschrift` und `modProdukt` ersetzen.

## PDF2E 1.56.0 / XL2E 1.48.0 / TXT2E 1.28.0 – 15.12.2026

- Neu (Frank): Die Blätter **Empfaenger**, **Pfandartikel** und **Zahlungskonditionen** werden sortiert aus der Datenbank geladen (beim Öffnen des Blatts und vor dem Einlesen). Bisher galt die Reihenfolge der Erfassung (ID), nach Importen also scheinbar unsortiert.
- Einstellung „Empfänger sortieren nach“: `Kundennummer` (Standard, auch leer) = Kundennummer aufsteigend, reine Ziffern als Zahl (9999 vor 12031), Nummern mit Buchstaben danach, leere ans Ende; `Name` = Name, bei gleichem Namen Kundennummer; `Eingabe` = wie bisher.
- Einstellung „Pfandartikel sortieren nach“: `Leergutnummer` (Standard), `Bezeichnung` (dann Leergut-Nr.), `Eingabe`.
- Einstellung „Zahlungskonditionen sortieren nach“: `Zahlungsziel` (Standard) = Zahlungsziel in Tagen, dann Bezeichnung; `Bezeichnung`; `Eingabe`.
- Alle drei Zeilen legt das Programm beim Start selbst an (Blatt Einstellungen mit Hinweis, im Backend für alle Plätze). Vorhandene Zeilen bleiben unverändert.
- Betrifft nur das Laden aus dem Backend. Ohne Backend (Backend-Pfad leer) bleibt die Reihenfolge im Blatt unverändert.
- Mappen-Änderungen: keine (Zeilen kommen automatisch). Module `modDaten` und `modProdukt` ersetzen, Mappe speichern, schließen, neu öffnen.

## XL2E 1.46.4 – 15.12.2026 (PDF2E 1.54.4 / TXT2E 1.26.4 unverändert)

- Fiedler-Antworten 15.12.2026: Der Zusatz einer Nachlasszeile in Spalte F (z. B. „Vergütungssortiment“ bei „Selbstabholer“, RE 2602389) wird auch im PDF ausgeblendet, nicht nur in der E-Rechnung. Protokoll-Info je ausgeblendetem Zusatz.
- Treber (Menge in Spalte Liter, Preis je Einheit) wird mit Einheit Tonne (TNE) übernommen statt Stück (C62).
- Mappen-Änderungen: keine. Module `modParserXL` und `modProdukt` ersetzen.

## PDF2E 1.54.4 / XL2E 1.46.3 / TXT2E 1.26.4 – 15.12.2026

- Änderung (Frank): Fehlt bei einem Lastschrift-Kunden die Kunden-IBAN, meldet „Prüfen“ standardmäßig nur noch eine **Info**, für alle Kunden einheitlich. Die E-Rechnung (EN16931) bleibt gültig, nur BG-16 fehlt. Einstellung „Kunden-IBAN bei Lastschrift“ = `Warnung` macht wieder eine Warnung daraus (leer/fehlend/`Info` = Info).
- Anwenderhilfe: Hinweiskasten SEPA-Lastschrift, Einstellungstabelle und Kundentyp-Tabelle angepasst.
- Mappen-Änderungen: keine. Module `modPruefen` und `modProdukt` ersetzen.

## PDF2E 1.54.3 / XL2E 1.46.2 / TXT2E 1.26.3 – 15.12.2026

- Neue Einstellung „Kunden-IBAN bei Lastschrift“: `Info` stuft die Prüfmeldung „IBAN des Kunden fehlt“ bei Lastschrift von Warnung auf Info herab (Gessner: Einzug über eigenes System). Leer oder fehlend = Warnung wie bisher. Die E-Rechnung (EN16931) bleibt ohne IBAN gültig, nur BG-16 fehlt.
- Mappen-Änderungen: keine Pflicht. Bei Bedarf im Blatt Einstellungen Zeile „Kunden-IBAN bei Lastschrift“ mit Wert `Info` anlegen. Module `modPruefen` und `modProdukt` ersetzen.

## PDF2E 1.54.2 / TXT2E 1.26.2 – 15.12.2026 (XL2E unverändert 1.46.1)

- Fehlerbehebung (Frank-Test TXT2E, Gessner RE 2604427, reine Gratisrechnung): Die Zeile „WARENWERT:   30,000“ enthält nur die Litersumme, keinen Betrag. Sie wurde als Text verworfen, die Prüfung meldete „Warenwert (Ware - Nachlässe): Wert aus der Rechnung fehlt“. Jetzt gilt WARENWERT ohne Betrag (leer oder nur mit Litersumme, drei Nachkommastellen) als Warenwert 0. Die Rechnung wird wie mit Gessner vereinbart (Antwort 9b) als E-Rechnung über 0,00 € mit 19 % erzeugt.
- Betrifft den gemeinsamen BSI-Parser (`modParserBSI`) in PDF2E und TXT2E. XL2E liest WARENWERT ohne Betrag schon immer als 0 und bleibt unverändert.
- Mappen-Änderungen: keine. Module `modParserBSI` und `modProdukt` ersetzen.

## PDF2E 1.54.1 / XL2E 1.46.1 / TXT2E 1.26.1 – 15.12.2026

- Frank-Test 1.46.0: Bei einer neu eingelesenen Rechnung mit früher erzeugter E-Rechnung war „E-Rechnung anzeigen“ aktiv, das Feld **Ausgabedatei** (Blatt Rechnung, B4) aber leer. Jetzt steht dort der Pfad aus dem Verarbeitungsprotokoll, wenn die Datei noch vorhanden ist. Fehlt die Datei, bleiben das Feld leer und die Schaltflächen auf den Blättern grau.
- Mappen-Änderungen: keine. Module `modAnwendung` und `modProdukt` ersetzen.

## PDF2E 1.54.0 / XL2E 1.46.0 / TXT2E 1.26.0 – 15.12.2026

Anlass: Frank 14.12.2026: Schaltflächen ohne sinnvolle Funktion sollen grau sein, statt eine Meldung zu bringen (Bedienkomfort, weniger Fehlbedienung). Gilt für alle drei Tools.

- **Graue Schaltflächen** auf den Blättern Start und Rechnung und im Stapelfenster. Grundlage ist der Status der letzten Prüfung (`f_Status`), Regeln zentral in `modAnwendung.SchaltZustand`:
  - **Prüfen**: nur mit eingelesener Rechnung.
  - **E-Rechnung erzeugen**: nicht bei Fehlern, internen Belegen und Barrechnungen ohne Käufer. Warnungen und EDI-Empfänger (mit Rückfrage) bleiben möglich. Nach dem Beheben eines Fehlers wird sie mit „Prüfen“ wieder aktiv.
  - **E-Rechnung anzeigen**: nur wenn zur Rechnung (Stapel: zur markierten Zeile) eine E-Rechnung erzeugt wurde, auch früher.
  - **E-Mail erstellen**: nur mit E-Rechnung; Barrechnung ohne Käufer weiterhin mit der Original-PDF; nie bei internen Belegen und EDI.
- Formen auf den Blättern: gesperrt = grau ohne Makro, aktiv = braun mit Makro. Nachgeführt nach jeder Aktion (`AktionBeenden`), beim Start und nach dem Einrichten. Die Mappe gilt dadurch nicht als geändert.
- Stapelfenster: neue Zeile unter der Liste nennt den Grund für graue Schaltflächen.
- **E-Mail erstellen** nimmt bei einer neu eingelesenen Rechnung mit früher erzeugter E-Rechnung jetzt deren Pfad aus dem Verarbeitungsprotokoll (bisher „Bitte zuerst die E-Rechnung erzeugen“).
- Mappen-Änderungen: keine von Hand. Module `modAnwendung`, `modHilfen`, `modMail`, `modStapel`, `frmStapel`, `modProdukt` ersetzen, speichern, schließen, neu öffnen.

## PDF2E 1.53.1 / XL2E 1.45.1 / TXT2E 1.25.1 – 15.12.2026

- Fehlerbehebung (Frank-Test Fiedler): Interne Belege aus „Kundennummern ohne E-Rechnung“ zeigten im Stapel „Fehler“ (0,00-Belege: „Keine Positionen vorhanden“, Barverkauf-Tagesbeleg: „Menge x Preis“). Prüfen endet bei diesen Belegen jetzt nach Rechnungsnummer und -datum mit „OK - keine E-Rechnung nötig (interner Beleg)“.
- Mappen-Änderungen: keine. Module `modPruefen` und `modProdukt` ersetzen.

## PDF2E 1.53.0 / XL2E 1.45.0 / TXT2E 1.25.0 – 14.12.2026

Anlass: Fiedler RE 2602557 (GW 77 Eibenstock, Schneeberger Str. 13c): Lieferort ohne PLZ, Mustang-Hinweis BR-DE-11; der Anwender konnte die PLZ nirgends dauerhaft pflegen (Frank 14.12.2026).

- Blatt **Lieferorte**: neue Spalten **Straße, PLZ, Ort, Land** (nach Bemerkung). Werden beim Anlegen aus der Rechnung gefüllt. Was dort gepflegt ist, gilt beim Einlesen und vor jedem Prüfen für die Lieferanschrift (BT-75, BT-78, BT-77, BT-80) und hat Vorrang vor der Rechnung.
- Lieferorte ohne PLZ auf der Rechnung werden jetzt immer im Blatt angelegt (bisher nur bei GLN-Kunden), die PLZ-Zelle rot markiert.
- Prüfen: **Warnung** „Lieferort ohne PLZ“ mit der Zeile im Blatt Lieferorte, bis die PLZ gepflegt ist. Betrifft auch PDF2E-Lieferfilialen (dort steht die PLZ nie auf der Rechnung).
- Die Zeile wird auch nach geänderter Anschrift wiedergefunden (Schlüssel aus der Rechnung, sonst Kundennummer + Straße + Ort).
- Mappen-Änderungen: keine von Hand. Spalten legt der Code an; Backend-Felder `Lieferorte.Strasse/PLZ/Ort/Land` (Schema-Version 7). Module `modDaten`, `modEinlesen`, `modPruefen`, `modProdukt` ersetzen, speichern, schließen, neu öffnen.

## PDF2E 1.52.1 / XL2E 1.44.1 / TXT2E 1.24.1 – 14.12.2026

- Nur Dokumentation (Frank 14.12.2026): Anwenderhilfe und Installationsanleitung weisen deutlich auf die Kunden-IBAN bei SEPA-Lastschrift hin (siehe 1.52.0). Code unverändert außer Versionsnummer (`modProdukt`).

## PDF2E 1.52.0 / XL2E 1.44.0 / TXT2E 1.24.0 – 14.12.2026

- SEPA-Lastschrift: Smart Tools schreibt den Block Zahlungsanweisungen (BG-16, Code 59) nur mit der IBAN des Kunden (BT-91). Test bei Fiedler (RE 2602575 mit 1.43.2): Mandat und Gläubiger-ID im XML, BG-16 fehlte weiter (Mustang BR-DE-1).
- Neue Spalte **Kunden-IBAN** im Blatt „Empfaenger“ (nach Käufer-GLN). Wird beim Einlesen automatisch angelegt; im Mehrplatz-Backend neues Feld `Empfaenger.KIBAN` (Schema-Version 6, ältere Programme arbeiten weiter). Auch über den Empfänger-Import füllbar (Spaltenkopf „Kunden-IBAN“).
- Bei Lastschrift geht die IBAN als `DirectDebit.DebitedAccountId` (BT-91) in die E-Rechnung. Ob Smart Tools damit BG-16 schreibt, ist noch per Excel-Test zu bestätigen.
- Anwenderhilfe: deutlicher Hinweis „Wichtig bei SEPA-Lastschrift“ am Anfang, Zeile „Kunde mit SEPA-Lastschrift“ in „Was braucht welcher Empfänger?“, Checkliste neuer Kunde. Installationsanleitung: Punkte in den Checklisten „Vorab beim Kunden klären“ und „Erster Start und Abnahme“.
- Prüfen: **Warnung**, wenn bei einem Lastschrift-Kunden die IBAN fehlt (bisher nur Info), **Fehler** bei ungültiger IBAN (Länge, Prüfziffer Mod 97).
- Mappen-Änderungen: keine von Hand (Spalte und Backend-Feld legt der Code an). Module `modAdapterSmartTools`, `modAdapterStub`, `modDaten`, `modEinlesen`, `modHilfen`, `modImport`, `modPruefen`, `modProdukt` ersetzen, danach speichern, schließen, neu öffnen.

## PDF2E 1.51.1 / XL2E 1.43.2 / TXT2E 1.23.1 – 14.12.2026

- Fehlerbehebung SEPA-Lastschrift: Smart Tools schrieb bei Zahlungsart 59 ohne Überweisungskonto keinen Block Zahlungsanweisungen (BG-16). Mustang meldete BR-DE-1 (Fiedler RE 2602571). Jetzt wird zusätzlich die Zahlungsart als Text „SEPA-Lastschrift“ (BT-82) übergeben. Ob Smart Tools damit BG-16 schreibt, ist ohne Excel-Test nicht bestätigt (Ursache aus der DLL nicht ablesbar).
- Mappen-Änderungen: keine. Modul `modAdapterSmartTools` (und `modProdukt`) ersetzen.

## XL2E 1.43.1 – 14.12.2026

- Fehlerbehebung: Syntaxfehler beim Kompilieren in `modParserXL` (Funktion `LieferortZeile`, überzählige Klammer hinter der GLN-Meldung). `tests/vba_struktur_test.py` prüft jetzt ausgeglichene Klammern je Zeile.
- Mappen-Änderungen: keine. Module `modParserXL` und `modProdukt` ersetzen.

## XL2E 1.43.0 – 14.12.2026

Anlass: 16 weitere Excel-Rechnungen von Fiedler (14.12.2026), Teil 2. Nur XL2E (modParserXL).

- Lieferort als Textzeile im Summenblock: neben `Name, Straße` jetzt auch `Name PLZ Ort, Straße` (RE 2670 Markgrafen), `Name Straße` ohne Komma (RE 2491 bilgro Schwarzenberg), `GLN 4013118000035 Wilkauer Str.19 08064 Zwickau / OT Cainsdorf` (RE 1993) und `…, Chemn. Str. 93 ILN 431 431 850 180 4` (RE 2672 EDEKA). GLN/ILN geht als Warenempfänger-GLN (BT-71) in die E-Rechnung, PLZ und Ort in die Lieferanschrift. Vorsilben „Lieferung nach“/„Lieferort“ werden entfernt. Fehlt der Name, gilt der Kundenname.
- „Transportkosten / Kasten“ mit Einheit `Ka` in Spalte J (RE 2491: 80 Ka × 0,60 = 48,00): Position mit Menge 80 und Preis 0,60 statt falscher Prozent-Warnung.
- Zusatz aus Spalte F (z. B. „Vergütungssortiment“) nicht mehr in der Bezeichnung von Nachlässen (Fiedler zu RE 2389: nur „Selbstabholer“), nur im Protokoll.
- Positionen mit Menge in Spalte Liter und Preis je Einheit (RE 2119 Lauge 30 × 3,11, RE 2368 Treber 17,4 × 20,00) sowie Menge in Spalte Flaschen (RE 2457/2075 Glas-Bruch 2 × 2,52) ohne Warnung „Menge prüfen“. Einheit Liter bei „Liter“/„Ltr“ in der Bezeichnung, sonst Stück (C62); Flaschen = XBO.
- Mappen-Änderungen: keine. Modul `modParserXL` und `modProdukt` ersetzen.

## PDF2E 1.51.0 / XL2E 1.42.0 / TXT2E 1.23.0 – 14.12.2026

Anlass: Antworten und Musterrechnungen von Fiedler (10. und 14.12.2026), Teil 1.

- Neue Einstellung **Kundennummern ohne E-Rechnung** (alle Produkte): Einzelnummern und Bereiche, z. B. `1-5; 10000`. Für interne Belege ohne Käufer (Fiedler: 1 Abfüllung, 2 Untergang, 3 Vernichtung, 4 Haustrunk, 5 Halle Markersbach, 10000 Barverkauf-Tagesbeleg „nicht versenden“). Prüfen meldet „OK - keine E-Rechnung nötig (interner Beleg)“ ohne Pflichtprüfung der Käuferanschrift, „E-Rechnung erzeugen“ und „E-Mail erstellen“ brechen mit Hinweis ab, im Stapel gilt der Beleg als erledigt.
- Leitweg-ID öffentlicher Auftraggeber (alle Produkte): steht im Blatt „Empfaenger“ in der Spalte **ZR-Nummer** und wird an ihrer Form erkannt (`14521-LK01-48`). Prüfziffer nach ISO 7064 Mod 97-10, falsche Prüfziffer = Fehler. Geht als Käuferreferenz BT-10 in die E-Rechnung (ZUGFeRD, Profil EN16931). Warnung, wenn im Blatt Brauerei Kontakt Name, Telefon oder E-Mail fehlen (XRechnung-Regeln BR-DE-5 bis 7). Eine eigene XRechnung (Smart Tools: getrennte Klassen `XRechnung_XRechnungStandardInvoice`) ist nicht umgesetzt.
- XL2E: Sofortrechnungen (Programm 200) haben in Spalte B eine eigene Auftragsnummer. Sie steht jetzt im Lieferschein-Freitext der E-Rechnung („Lieferschein: 523 vom 30.11.2026 (Auftrag 16121)“), auch bei nur einem Lieferschein. Auf dem PDF stand sie schon.
- XL2E: „SEPA-Basislastschrift nach 10 Tagen“ ergibt Zahlungsziel und Einzug 10 Tage nach Rechnungsdatum (bisher 0 Tage bzw. Einstellung „Lastschrift Einzug nach (Tagen)“).
- XL2E: Interne Belege ohne Anschrift mit PLZ (Haustrunk, Vernichtung, Untergang, Barverkauf) brechen beim Einlesen nicht mehr mit „Anschrift nicht erkannt“ ab, wenn ihre Kundennummer in der neuen Einstellung steht.
- Mappen-Änderungen: im Blatt **Einstellungen** eine Zeile `Kundennummern ohne E-Rechnung` anlegen (Fiedler: `1-5; 10000`). Ohne Zeile ist die Funktion aus. Module: `modAdapterSmartTools`, `modAdapterStub`, `modAnwendung`, `modHilfen`, `modMail`, `modPruefen`, `modZugferd`, `modProdukt`, bei XL2E zusätzlich `modParserXL`.

## PDF2E 1.50.0 / XL2E 1.41.0 / TXT2E 1.22.0 – 14.12.2026

Anlass: Rückmeldung von Krug zu den G5-Anforderungen (SGH Service, E-Rechnung-Guideline EN 16931 V1.1): Skonto für G5-Händler 14 Tage, 2 %; keine Boni.

- G5: Käuferkennung `ram:BuyerTradeParty/ram:ID` = Debitorennummer (Kundennummer der Rechnung, ohne Schema). Das Profil EN16931 erlaubt nur eine Käuferkennung (BT-46 0..1; Smart Tools: `Buyer.Id`, kein `AddId`, geprüft an SmartTools.Invoicing.dll), daher geht bei G5 eine Käufer-GLN nicht mehr ins XML (Info im Protokoll). Andere Empfänger unverändert (GLN vor Kundennummer).
- G5: Skonto in der Zahlungsbedingung (BT-20) als eigene Zeile `#SKONTO#TAGE=14#PROZENT=2.00#BASISBETRAG=…#`. Quelle: Skontotext auf der Rechnung („Zahlungsziel: n Tage, x % Skonto“, wie seit 1.36.0), sonst neue Einstellung **G5 Skonto** (z. B. `14 Tage, 2 %`, `kein` = ohne). Basisbetrag ohne Pfand. Kein Skonto bei Lastschrift mit Mandat, Gutschrift, Minus-Rechnung oder bereits abgezogenem Skonto.
- Prüfen bei G5: Warnung, wenn die Kundennummer fehlt oder die Einstellung „G5 Skonto“ fehlt bzw. nicht lesbar ist. Die Warnung bei fehlendem Leistungsdatum gibt es seit 1.25.0.
- Mappen-Änderungen: im Blatt **Einstellungen** eine Zeile `G5 Skonto` anlegen (Krug: `14 Tage, 2 %`). Module `modAdapterSmartTools.bas`, `modEinlesen.bas`, `modPruefen.bas`, `modProdukt.bas` ersetzen.

## PDF2E 1.49.0 / XL2E 1.40.0 / TXT2E 1.21.0 – 10.12.2026

- REWE (Vorgabe `REWE`, Postfach e-documents@rewe-group.com): REWE lehnte eine Gessner-Rechnung wegen des Betreffs ab. Laut „Technische Anforderungen an Ihre E-Mail“ darf der Betreff nur `ZR-Buchungsbelege;<zehnstellige Kreditorennummer>;` enthalten, und der Name der Rechnungs-PDF muss mit „Dokument“ beginnen.
  - Neue Zeile **Betreff REWE** im Blatt Mailvorlage, Standard `ZR-Buchungsbelege;{Kreditorennummer};`. In älteren Mappen ergänzt „E-Mail erstellen“ die Zeile automatisch unter „Text REWE“. Neuer Platzhalter `{Kreditorennummer}`.
  - Neue Einstellung **REWE Kreditorennummer** (reine Ziffern werden auf 10 Stellen mit Nullen aufgefüllt). Fehlt sie, fragt „E-Mail erstellen“ vor dem Entwurf nach (Standard Nein).
  - E-Rechnungen für REWE heißen `Dokument_<Rechnungsnummer><Dateinamenszusatz>.pdf`.
- Mappen-Änderungen: im Blatt **Einstellungen** eine Zeile `REWE Kreditorennummer` mit der Nummer anlegen (nur wer an REWE mailt). Zeile „Betreff REWE“ legt das Programm selbst an. Module `modMail.bas`, `modZugferd.bas`, `modProdukt.bas` ersetzen.

## PDF2E 1.48.2 / XL2E 1.39.2 / TXT2E 1.20.2 – 10.12.2026

- Stapelfenster: Rechnungen, die laut Verarbeitungsprotokoll schon erzeugt bzw. gemailt wurden, zeigen in den Spalten E-Rechnung und E-Mail Datum und Uhrzeit (dd.mm. hh:nn) statt „früher“. Die Spalte Hinweis nennt Benutzer und Platz nur noch, wenn ein anderer Platz die Rechnung erzeugt hat.
- Mappen-Änderungen: keine (`modStapel.bas`, `modDaten.bas` ersetzen).

## PDF2E 1.48.1 / XL2E 1.39.1 / TXT2E 1.20.1 – 10.12.2026

- Speicherfrage: Die Prüfung läuft jetzt aus `StapelEntladen` (steht schon in `Workbook_BeforeClose`), die zusätzliche Zeile in DieseArbeitsmappe ist nicht mehr nötig (schadet aber nicht).
- Mit Zugriff auf das VBA-Projekt entscheidet allein die Code-Prüfsumme; ein zurückgesetztes Projekt (z. B. durch das Anlegen des Listenfelds) hält die Frage nicht mehr fest.
- Bleibt die Frage, steht der Grund in der Statusleiste („Speicherfrage bleibt, weil …“).
- Mappen-Änderungen: keine (`modAnwendung.bas`, `modStapel.bas` ersetzen).

## PDF2E 1.48.0 / XL2E 1.39.0 / TXT2E 1.20.0 – 10.12.2026

- Sanduhr als Mauszeiger über Stapel- und Ablagefenster (und im Excel-Fenster), solange eine Aktion läuft; danach wieder der normale Zeiger.
- Mappen-Änderungen: keine (`modHilfen.bas` ersetzen).

## PDF2E 1.47.1 / XL2E 1.38.1 / TXT2E 1.19.1 – 10.12.2026

- Wurde beim Start die Schaltfläche „E-Rechnung anzeigen“ eingefügt, fragt Excel beim Schließen nach dem Speichern (sonst ginge sie verloren und würde bei jedem Start neu eingefügt).
- Mappen-Änderungen: keine (`modAnwendung.bas` ersetzen).

## PDF2E 1.47.0 / XL2E 1.38.0 / TXT2E 1.19.0 – 10.12.2026

- Neue Schaltfläche „E-Rechnung anzeigen“ auf den Blättern Start und Rechnung, zwischen „E-Rechnung erzeugen“ und „E-Mail erstellen“. Öffnet die E-Rechnung der eingelesenen Rechnung (auch eine früher erzeugte, Pfad aus dem Verarbeitungsprotokoll).
- Ältere Mappen bekommen die Schaltfläche beim Start automatisch; die Schaltflächen darunter rücken eine Zeile nach unten. Das Stapelfenster nutzt dieselbe Routine.
- Mappen-Änderungen: keine (`modAnwendung.bas`, `modStapel.bas` ersetzen; Schaltfläche wird beim nächsten Start angelegt, danach Mappe einmal speichern).

## PDF2E 1.46.0 / XL2E 1.37.0 / TXT2E 1.18.2 – 09.12.2026

- PDF2E/XL2E: Wird bei bestehendem Stapel eine einzelne Datei ins Ablagefenster gezogen, fragt das Programm: Ja = Stapel schließen und die Datei einlesen, Nein = Datei einlesen und Stapel behalten, Abbrechen = nichts tun. Vorgabe ist Ja, wenn alle Stapel-Rechnungen erledigt sind, sonst Nein.
- Jede abgelegte Einzeldatei steht im Protokoll („Abgelegt: …“).
- Mappen-Änderungen: keine (`modStapel.bas`, `modAblage.bas` ersetzen).

## PDF2E 1.45.1 / XL2E 1.36.1 / TXT2E 1.18.1 – 09.12.2026

- Ablagefenster blinkt beim Einlesen und Erzeugen nicht mehr: wie beim Stapelfenster wird es während einer Aktion nicht aus- und wieder eingeblendet.
- Mappen-Änderungen: keine (`modAblage.bas`, `modHilfen.bas` ersetzen).

## PDF2E 1.45.0 / XL2E 1.36.0 / TXT2E 1.18.0 – 09.12.2026

- Stapelfenster: neue Schaltfläche „E-Rechnung anzeigen“ zwischen „E-Rechnung erzeugen“ und „E-Mail erstellen“. Öffnet die erzeugte E-Rechnung der markierten Zeile mit dem PDF-Programm, auch früher erzeugte (Pfad aus dem Verarbeitungsprotokoll der Datenbank).
- Mappen-Änderungen: `frmStapel.frm` (mit `.frx`), `modStapel.bas`, `modDaten.bas` ersetzen.

## PDF2E 1.44.0 / XL2E 1.35.0 / TXT2E 1.17.0 – 09.12.2026

- „E-Rechnung erzeugen“ zeigt keine Erfolgsmeldung mehr. Der Dateiname steht in der Statusleiste und im Protokoll, im Stapelfenster wird die Zeile grün. Neue Einstellung „Meldung nach E-Rechnung erzeugen“ = Ja bringt die Meldung zurück. Ein Testlauf (STUB) und Fehler melden sich weiterhin.
- Mappen-Änderungen: keine (`modZugferd.bas` ersetzen; Zeile im Blatt Einstellungen nur, wenn die Meldung gewünscht ist).

## PDF2E 1.43.0 / XL2E 1.34.0 / TXT2E 1.16.0 – 09.12.2026

- Stapelfenster blinkt nicht mehr: Solange eine Aktion läuft (Einlesen, Prüfen, E-Rechnung erzeugen, E-Mail, Klick auf eine andere Zeile), wird es bei Blatt- und Mappenwechseln nicht aus- und wieder eingeblendet. Am Ende der Aktion wird es einmal aufgefrischt.
- Neuer Stapel: Das Fenster erscheint zuerst mit der ganzen Liste, danach werden die Zeilen nacheinander geprüft und sofort aktualisiert.
- Mappen-Änderungen: keine (`modHilfen.bas` und `modStapel.bas` ersetzen).

## PDF2E 1.42.0 / XL2E 1.33.0 / TXT2E 1.15.0 – 09.12.2026

- Keine Speicherfrage beim Schließen, wenn ein Backend eingetragen ist. Stammdaten, Einstellungen, Mailvorlage und Verarbeitung stehen in der Datenbank, das Blatt Arbeitsplatz setzt der Starter bei jedem Start.
- Die Frage bleibt ohne Backend (Einzelplatz), wenn der VBA-Code seit dem Start geändert wurde (Code-Import; erkannt über eine Prüfsumme, nur mit Zugriff auf das VBA-Projekt) und nach `<Produkt>_Einrichten`.
- Offener Stapel: Rückfrage, ob die Mappe gespeichert werden soll, damit der Stapel beim nächsten Start wieder erscheint.
- Mappen-Änderungen: `modAnwendung.bas` ersetzen und in **DieseArbeitsmappe** in `Workbook_BeforeClose` als letzte Zeile `ProduktAufruf "SpeicherfrageVermeiden"` ergänzen (ohne diese Zeile bleibt die Speicherfrage wie bisher).

## PDF2E 1.41.0 / XL2E 1.32.0 / TXT2E 1.14.0 – 09.12.2026

- PDF2E/XL2E: Stapelfenster wie in TXT2E. Werden mehrere Dateien auf einmal ins Ablagefenster gezogen, öffnet sich das Stapelfenster mit einer Zeile je Datei (Status, Prüfen, Erzeugen, E-Mail). Bisher wurde nur die erste Datei verarbeitet.
- Fehler beim Einlesen einer Datei stehen als Fehlerzeile im Stapel, die übrigen Dateien laufen weiter. Dateien mit falscher Endung und doppelte Dateien werden übersprungen und gemeldet.
- Neue Einstellung „Stapel max. Dateien“ (nur PDF2E/XL2E, leer = 50). Bei mehr Dateien fragt das Programm, ob nur die ersten verarbeitet werden sollen.
- Schaltfläche „Stapel anzeigen“ auf dem Startblatt jetzt auch in PDF2E/XL2E (wird beim Start bzw. mit <Produkt>_Einrichten angelegt).
- Stapel-Module (`modStapel`, `modStapelKlasse`, `clsStapelListe`, `frmStapel`) und `modAblage` sind jetzt gemeinsam für alle drei Produkte. Spool-spezifischer Teil von `modStapel` nach `modSpool` (TXT2E) verschoben. TXT2E ändert sich im Verhalten nicht.
- Mappen-Änderungen PDF2E/XL2E: neue Module/Formular importieren (`modStapel.bas`, `modStapelKlasse.bas`, `clsStapelListe.cls`, `frmStapel.frm` mit `.frx`), geänderte `modAblage.bas` und `modProdukt.bas` ersetzen. Kein neuer Verweis nötig (Liste wird wie in TXT2E zur Laufzeit angelegt, ohne MSCOMCTL einfache Liste). Zeile „Stapel max. Dateien“ im Blatt Einstellungen optional. TXT2E: `modStapel`, `modSpool`, `modAblage`, `modProdukt` ersetzen, Formular/Klasse unverändert bis auf Kommentare.

## PDF2E 1.40.0 / XL2E 1.31.0 / TXT2E 1.13.0 – 09.12.2026

- PR #26 (Starter 1.2/1.3: Versionsdatei, Vorversionen, Selbst-Update, Update über das Internet) mit dem aktuellen Stand zusammengeführt. Die Programmteile dafür (SchemaMinLesen in modDaten, Makro VersionsdateiSchreiben in modEntwicklung) gab es bisher nur in PDF2E 1.36.0 / XL2E 1.26.0 / TXT2E 1.6.0.
- Mappen-Änderungen: keine (geänderte Module modDaten, modEntwicklung, modProdukt importieren).

## XL2E 1.30.1 – 09.12.2026

- Fehler: Bei mehrseitigen Rechnungen (RE 2602562) standen die Rechnungshinweise allein auf einer dritten Seite. Ursache vermutlich ein manueller Seitenumbruch der BSI-Datei hinter dem Rechnungsende; dieser wird jetzt vor den Hinweisen entfernt und bei der Seitenberechnung nicht mitgezählt.
- Mappen-Änderungen: keine.

## XL2E 1.30.0 / TXT2E 1.12.0 – 09.12.2026

- XL2E: Briefpapier als PDF wie in TXT2E (Fiedler). Ist „Briefpapier Seite 1 (PDF)“ gesetzt, entsteht die Rechnung in einer leeren Mappe (ohne .xltx-Vorlage), wird über „Microsoft Print to PDF“ exportiert, und qpdf legt das Briefpapier darunter (Seite 1 / Folgeseiten). Vorgabe „Briefpapier-Anschrift ab (mm)“ dann 53 statt 57 (kein Versatz des Kopfzeilenbilds). Ohne die Einstellung bleibt alles wie bisher.
- „Einrichtung prüfen“ in XL2E zeigt dieselben Zeilen wie TXT2E (Briefpapier-PDFs, qpdf mit Version).
- Neues gemeinsames Modul `modBriefpapierPdf` (XL2E und TXT2E), bisher in `modProdukt` von TXT2E. TXT2E ändert sich im Verhalten nicht.
- Mappen-Änderungen: neues Modul `modBriefpapierPdf` importieren (beide Produkte). Einstellungen für XL2E nur bei Bedarf anlegen: „Briefpapier Seite 1 (PDF)“, „Briefpapier Folgeseiten (PDF)“, „qpdf-Pfad“.

## TXT2E 1.11.3 – 09.12.2026

- Folgeseiten im PDF: Es bleiben nur die Blatt-Zeile und Kunden-Nr., Rechnungsnummer und Datum. Text links davon (z. B. „Rechnungsempfänger-ILN“, „Wir lieferten an:“) und die Lieferanschrift bis zur Spaltenüberschrift „ARTNR“ entfallen (RE 2606809). Wird der Kopf nicht erkannt, gilt das Verhalten von 1.11.2.
- Mappen-Änderungen: keine.

## TXT2E 1.11.2 – 09.12.2026

- Kopf der Folgeseiten (bis vor „Blatt:“) und der Vermerk „!!! PDF-Format per mail !!!“ werden nicht mehr als ausgeblendete Zeilen geführt, sondern gar nicht erst ins PDF-Blatt geschrieben (robuster als Ausblenden).
- Mappen-Änderungen: keine.

## TXT2E 1.11.1 – 09.12.2026

- Fehler: Ausgeblendete Zeilen erschienen trotzdem im PDF, weil die Zeilenhöhe nach dem Ausblenden gesetzt wurde (Excel blendet die Zeile dann wieder ein). Betrifft den Vermerk „!!! PDF-Format per mail !!!“ und den wiederholten Kopf (Anschrift, „R E C H N U N G“) auf Folgeseiten bis vor „Blatt:“.
- Mappen-Änderungen: keine.

## TXT2E 1.11.0 – 09.12.2026

- Der BSI-Vermerk „!!! PDF-Format per mail !!!“ erscheint nicht mehr im PDF (Zeile wird ausgeblendet, die Spool-Datei bleibt unverändert).
- Neue Einstellung „Vermerk PDF per Mail ausblenden“: `Nein` = Vermerk bleibt sichtbar; leer oder fehlende Zeile = ausblenden.
- Mappen-Änderungen: keine nötig (Zeile in Einstellungen nur anlegen, wenn der Vermerk sichtbar bleiben soll).

## TXT2E 1.10.3 / PDF2E 1.39.1 / XL2E 1.29.1 – 09.12.2026

- Gemeinsamer Kern (modPruefen): Bei SEPA-Lastschrift schreibt „Prüfen“ eine Info ins Protokoll, dass die IBAN des Kunden (BT-91) nicht in der E-Rechnung steht. Nach EN 16931 optional, nur bei XRechnung Pflicht (BR-DE-31). Keine Warnung, erscheint nicht im Stapelfenster.
- Mappen-Änderungen: keine.

## TXT2E 1.10.2 – 09.12.2026

- Einstellung „qpdf-Pfad“ darf auch der Ordner sein (z. B. `E:\TXT2E\qpdf`); darin wird `bin\qpdf.exe` bzw. `qpdf.exe` gesucht.
- **Mappen-Änderungen:** keine.

## TXT2E 1.10.1 – 09.12.2026

- *Einrichtung prüfen* startet `qpdf.exe --version` zur Probe und zeigt die Version. Startet qpdf nicht (fehlende DLL bzw. Visual-C++-Laufzeit, falsche Bitness, Virenschutz), erscheint ein Fehler mit Abhilfe.
- **Mappen-Änderungen:** keine.

## TXT2E 1.10.0 – 09.12.2026

Anlass: Bei Gessner (Office 2019, 64 Bit) saß die Fußzeile des Briefpapiers im PDF zu hoch, darunter blieb ein weißer Streifen. Excel richtet Kopfzeilenbilder je nach Drucker, Excel-Version und Skalierung unterschiedlich aus.

- **Briefpapier als PDF:** Neue Einstellungen „Briefpapier Seite 1 (PDF)“, „Briefpapier Folgeseiten (PDF)“ und „qpdf-Pfad“. Ist Seite 1 gesetzt, erzeugt Excel nur den Rechnungstext (Ränder wie bisher) und `qpdf.exe` legt das Briefpapier-PDF darunter (Seite 1 unter die erste Seite, Folgeseite unter alle weiteren). Hat Vorrang vor der Briefpapier-Vorlage (.xltx), die als Rückfall bleibt.
- qpdf wird im Ordner `qpdf\bin` (oder `qpdf`) neben der Programmmappe gesucht, sonst Einstellung „qpdf-Pfad“. Fehlt qpdf oder ein Briefpapier-PDF: Rückfrage (OK = weiter mit Vorlage bzw. Text-Briefkopf, Abbrechen). Fehler von qpdf erscheinen mit dessen Meldung.
- *Einrichtung prüfen* zeigt Briefpapier-PDFs und qpdf.
- Gessner-Briefpapier als A4-PDF in RGB (aus den Illustrator-Dateien, 3 mm Beschnitt entfernt, CMYK und Sonderfarbe nach RGB): Projektordner `txt2e/briefpapier/pdf/` (nicht im Repo).
- Nur TXT2E; PDF2E und XL2E unverändert.
- **Mappen-Änderungen:** keine Pflicht. Drei neue, optionale Zeilen im Blatt Einstellungen (von Hand ergänzen): „Briefpapier Seite 1 (PDF)“, „Briefpapier Folgeseiten (PDF)“, „qpdf-Pfad“ (meist leer). Fehlen sie, bleibt alles wie bisher. Außerdem Ordner `qpdf` neben die Programmmappe auf jedem Platz.

## TXT2E 1.9.0 / PDF2E 1.39.0 / XL2E 1.29.0 – 07.12.2026

Umsetzung der Antworten von Privatbrauerei Fiedler (07.12.2026):

- **Mandatsreferenz = Kundennummer** (gemeinsamer Kern): Neue Einstellung „Mandatsreferenz aus Kundennummer“ (`Ja`). Bei Lastschrift-Kondition ohne Mandat auf der Rechnung wird die Kundennummer Mandatsreferenz (BT-89), die Gläubiger-ID kommt aus dem Blatt Brauerei (BT-90), das Einzugsdatum (BT-9) ist Rechnungsdatum + „Lastschrift Einzug nach (Tagen)“ (leer = 5); ein längeres Zahlungsziel der Kondition hat Vorrang. Läuft beim Einlesen und vor jeder Prüfung. Die Zahlungsbedingung (BT-20) nennt jetzt auch die Gläubiger-ID aus dem Blatt Brauerei. Fehlt die Gläubiger-ID, meldet die Prüfung, wo sie einzutragen ist.
- **Mehrere Lieferscheine:** Neues Feld „Lieferscheine“ (f_Lieferscheine, wird angelegt). Ab zwei Lieferscheinen stehen alle mit Nummer und Liefertag als Freitext (BT-22, ohne Code) in der E-Rechnung; BT-16/BT-72 bleiben beim ersten. XL2E füllt das Feld, die Protokoll-Warnung „In der E-Rechnung steht nur der erste“ entfällt (jetzt Info).
- **XL2E: Hinweis Entgeltminderung:** „Es bestehen Vereinbarungen, aus denen sich nachträgliche Minderungen des Entgeltes ergeben können.“ (zwei Zeilen unter NETTOWERT) wird ins Feld f_Hinweis übernommen und als AAK-Freitext übergeben (wie PDF2E).
- **XL2E: Rechnungshinweise im PDF:** Neue Einstellung „Rechnungshinweise“: Text zwei Zeilen unter der Rechnung, 8 pt, `|` = neue Zeile, `**Wort**` = fett (Eigentumsvorbehalt, Leergut „unveräußerlich“). Druckbereich und Einpassen berücksichtigen die Zeilen.
- Anwenderhilfe-PDF: Sternchen in Code-Beispielen bleiben stehen.
- **Mappen-Änderungen:** keine Pflicht. Das Feld „Lieferscheine“ legt der Code im Blatt Rechnung selbst an. Neue, optionale Zeilen im Blatt Einstellungen: „Mandatsreferenz aus Kundennummer“, „Lastschrift Einzug nach (Tagen)“, bei XL2E zusätzlich „Rechnungshinweise“. Fehlen sie, bleibt alles wie bisher.

## TXT2E 1.8.1 / PDF2E 1.38.1 / XL2E 1.28.1 – 07.12.2026

- **Vorgabe EDI:** „E-Mail erstellen“ (auch im Stapelfenster) legt nie einen Mailentwurf an, auch nicht, wenn die E-Rechnung mit „Trotzdem erzeugen“ erstellt wurde. Im Stapel gelten EDI-Rechnungen nach dem Prüfen als erledigt.
- **Mappen-Änderungen:** keine.

## TXT2E 1.8.0 / PDF2E 1.38.0 / XL2E 1.28.0 – 07.12.2026

- **Empfänger importieren** (neues gemeinsames Modul `modImport`, Makro `<Produkt>_EmpfaengerImportieren`): Excel-Liste mit Spaltenköpfen wie im Blatt Empfaenger (mindestens „Kundennr.“) ins Blatt Empfaenger übernehmen. Neue Kundennummern werden angefügt, vorhandene nur in leeren Feldern ergänzt; abweichende Werte werden nicht überschrieben, sondern als Warnung protokolliert. Bei Mehrplatz wird jede Zeile ins Backend gespeichert. Anlass: Mail-Liste von Gessner (545 Kunden).
- **Mappen-Änderungen:** keine. Neues Modul `modImport` per VbaSync mit importieren.

## TXT2E 1.7.1 / PDF2E 1.37.1 / XL2E 1.27.1 – 07.12.2026

Test mit den Gessner-Spools 260624, 260625, 260731, 261109, 261119, 261127 und 261201 (118 Rechnungen, im Python-Nachbau alle OK):

- **Überschrift GUTSCHRIFT:** BSI druckt Minus-Rechnungen für Kunden wie Verleger Waldhoff schon mit der Überschrift „GUTSCHRIFT“ (Spool 261201, RE 2606995). Der BSI-Parser erkennt die Überschrift (`TitelGutschrift`, auch gesperrt „G U T - S C H R I F T“); eine solche Minus-Rechnung wird automatisch Rechnungsart 381 mit positiven Beträgen. Die Vorgabe `GUTSCHRIFT` ist dafür nicht mehr nötig, bleibt aber für Kunden ohne diese Überschrift.
- **Skonto-Abzugszeile:** Basis = Summe der Warenpositionen ohne Auf-/Abschläge („Aufschlag RR“, RE 2606989) gilt als richtig, keine Fehlwarnung mehr.
- **„Zahlungsziel: 25 Tage 2 % Skonto“** (ohne Komma) wird wie „25 Tage, 2 % Skonto“ erkannt.
- TXT2E: Anschrift bei Überschrift GUTSCHRIFT bündig wie bei „R E C H N U N G“.
- `NullBeleg` summiert die Positionen jetzt ohne `Val()` (Dezimalkomma).
- **Mappen-Änderungen:** keine.

## TXT2E 1.7.0 / PDF2E 1.37.0 / XL2E 1.27.0 – 07.12.2026

(Die Nummern 1.6.0 / 1.36.0 / 1.26.0 sind durch Starter 1.2.0, PR #26, belegt.)

Umsetzung der Antworten von Gessner (Patric Bauer, 07.12.2026):

- **Hinweis auf Entgeltminderungen** („Es bestehen Vereinbarungen …“ bzw. „Bezüglich der Entgeltminderung verweisen wir …“) wird aus dem Rechnungstext gelesen (`modParserBSI.EntgeltHinweisLesen`, Satz über bis zu 3 Zeilen) und als Freitext mit Code AAK in die E-Rechnung geschrieben. Bei REWE hat der Text der Rechnung Vorrang vor dem Standardtext.
- **Bestellnummer** „Be.Nr.: 7100384616“ → BT-13 (`BuyerOrderId`). Mehrere verschiedene: Warnung, die erste gilt.
- **Skonto als Zahlungsbedingung:** „Zahlungsziel: 18 Tage, 2 % Skonto“ ergibt in BT-20 zusätzlich die Zeile `#SKONTO#TAGE=18#PROZENT=2.00#BASISBETRAG=…#` (Basis = Rechnungsbetrag ohne Pfand inkl. MwSt). Nicht bei Lastschrift, Gutschrift oder wenn der Skonto schon als Abzugszeile auf der Rechnung steht (dann ist er gewährt).
- **Nullbelege** (Kirmesbier gratis, Umtausch mit Summe 0,00, keine MwSt-Zeile): Positionen mit 19 % (Einstellung „MwSt-Satz Nullbeleg“), E-Rechnung über 0,00 statt Fehler „kein MwSt-Satz“.
- **Vorgabe `EDI`** im Blatt Empfaenger: Kunde bekommt EDIFACT aus BSI (GEVA, EDEKA, Markgrafen). Prüfung „OK - keine E-Rechnung nötig (EDIFACT über BSI)“, im Stapel erledigt; „E-Rechnung erzeugen“ fragt nach, „E-Mail erstellen“ meldet nur.
- **Vorgabe `GUTSCHRIFT`**: Minus-Rechnung → Rechnungsart 381, alle Mengen und Beträge mit umgekehrtem Vorzeichen (Verleger Waldhoff). Das PDF bleibt wie von BSI gedruckt.
- Neue Felder `f_BestellNr`, `f_Hinweis` (legt der Code unten im Blatt Rechnung an, wenn sie fehlen). Neue Einstellung „MwSt-Satz Nullbeleg“ (optional, leer = 19).
- **Mappen-Änderungen:** keine nötig. Optional Zeile „MwSt-Satz Nullbeleg“ im Blatt Einstellungen.

## Paketaufbau (ab den nächsten Versionen)

- Der Ordner mit den Quelltexten im ZIP heißt `src/` statt `vba/` (auch `starter/src/`), Wunsch Frank 06.12.2026. Inhalt unverändert, VbaSync „Alle importieren“ einfach aus `src`.

## Starter 1.3.0 – 08.12.2026

Konzept: „Starter Online-Update – Konzept“, Schritt 2.

- **Update über das Internet:** Der Starter liest `<Produkt>.version.txt` von `https://www.office-dev.de/updates/<Kanal>/` (Eintrag „Update-URL“, leer = Standard, `aus` = nur Update-Ordner; Zeitlimit 3 s). Bei abweichender Version lädt er `<Produkt>_<Version>.bin`, prüft Größe und HMAC-SHA256 (bcrypt.dll) und legt sie als `.xlsm` samt Versionsdatei in den Update-Ordner (Zwischenspeicher für die anderen Plätze; Temp-Name, dann Umbenennen). Ohne Schreibrechte dort lädt jeder Platz direkt nach lokal. Ohne Internet weiter wie 1.2 über den Update-Ordner. Ohne Backend-Pfad kein Web-Update.
- Versionsdateien mit `Pruefsumme=` und `Signatur=` werden geprüft, auch im Update-Ordner. Von Hand geschriebene Versionsdateien ohne Prüfsumme gelten weiter.
- Selbst-Update des Starters ebenfalls übers Web (`Start.version.txt`, `Start_<Version>.bin`).
- Neues Skript `tools/veroeffentlichen/Veroeffentlichen.ps1` (FTPS-Upload, Prüfsumme, Kontrolle per HTTPS, Rückschritt mit `-Version`, Archiv der Versionsdateien) mit `Veroeffentlichen.ini`. `Schluessel.txt`, `ftp.cred.xml` und `Archiv/` sind nicht im Repo.
- Vorlage `Start.xlsx`: neue Zeile „Update-URL“ in Bereich 1, Bereich 2 eine Zeile tiefer. Bestehende Starter brauchen die Zeile nicht (fehlt = Standard).
- Mappen-Änderungen: keine (Programmmappen unverändert).
- Ungetestet in Excel: Web-Abruf, bcrypt, Zeitlimit, Skript (PowerShell 5.1).

## Starter 1.2.1 – 08.12.2026

- **Fehler behoben:** Selbst-Update brach mit „Typen unverträglich“ ab (Starter.log: „Einstellungen übernehmen“). Ursache: Beim Übertragen der Einträge wurde auch der lange Hinweistext in A2 (über 255 Zeichen) mit `Range.Find` gesucht, das bei so langen Texten Fehler 13 auslöst. Jetzt eigener Zeilenvergleich ab Zeile 4, Fehlerwerte in Zellen werden als leer behandelt.
- Protokoll beim Vorversionsstart ohne lokale Mappe: „bisher keine lokale Mappe“ statt „bisher “.
- Wichtig: Die Übertragung läuft im *bisherigen* Starter. Der Code 1.2.1 muss deshalb im Platz-Starter stehen, bevor das Selbst-Update klappt.
- Mappen-Änderungen: keine.

## Starter 1.2.0 / PDF2E 1.36.0 / XL2E 1.26.0 / TXT2E 1.6.0 – 07.12.2026

Konzept: „Starter Online-Update – Konzept“ (Schritt 1, noch ohne Web). Ziel: Updates und Rückschritte zentral über den Update-Ordner steuern, ohne TeamViewer an jedem Platz.

**Starter 1.2.0** (`src/starter/modStarter.bas`)

- **Eine Starter-Mappe für alle Produkte:** `Start.xlsm`, Produkt `PDF2E`, `XL2E` oder `TXT2E` im Blatt „Starter“ (TXT2E wurde bisher abgelehnt). Vorhandene `Start_PDF2E.xlsm` laufen mit dem neuen Code weiter, der Dateiname darf bleiben.
- **Versionsdatei** `<Produkt>.version.txt` im Update-Ordner (`Version=`, `Datei=`, `Groesse=`). Ist sie da, gilt ihre Version, **auch wenn sie niedriger ist** (Rückschritt bzw. Korrekturversion für alle Plätze). `Datei=` darf auf eine andere Mappe im Update-Ordner zeigen (z. B. `PDF2E_1.34.0.xlsm`). Ohne Versionsdatei wie bisher: nur eine neuere Mappe wird geholt.
- **Sicheres Ersetzen:** Kopie unter `~<Produkt>_neu.xlsm`, Prüfung von Größe und Version, erst dann wird die lokale Mappe ersetzt. Bei Abbruch bleibt die bisherige unverändert.
- **Vorversionen:** Die bisherige Mappe kommt nach `<lokal>\Vorversionen\<Produkt>_<Version>.xlsm`, die zwei neuesten bleiben. Ist eine Sicherung geöffnet oder schreibgeschützt, wird sie übersprungen (Eintrag in `Starter.log`), das Update läuft weiter. Eine alte `<Produkt>_alt.xlsm` wird einmalig dorthin übernommen.
- **Vorversion starten:** mit gedrückter Umschalt- oder Strg-Taste öffnen, Schaltfläche „Vorversion starten“ (legt der Starter selbst an). Läuft einmalig; der nächste normale Start lädt wieder die Vorgabe.
- **Gescheiterter Start:** Vor dem Programmstart schreibt der Starter den Merker `<Produkt>.start`, nach erfolgreichem `AnwendungStart` löscht er ihn. Steht er beim nächsten Start noch da, fragt der Starter, ob einmalig die Vorversion starten soll. Sonst bleibt der Starter unsichtbar.
- **Selbst-Update:** Liegen `Start.xlsm` und `Start.version.txt` im Update-Ordner und weicht die Version ab, ersetzt sich der Starter nach dem Programmstart (Mappe wird schreibgeschützt gesetzt, dann ausgetauscht) und übernimmt seine Einträge (Bereich 1 je Name, Bereich 2 vollständig). Fehler nur im Protokoll.
- **Protokoll** `Starter.log` im lokalen Programmordner (Zeit, Rechner, Benutzer, Ereignis).
- Makro `StarterVersionsdateiSchreiben` schreibt `Start.version.txt` neben die Starter-Mappe.
- `vorlage/build_starter.py` und `vorlage/pakete.py`: Vorlage heißt jetzt `starter/Start.xlsx`.

**PDF2E 1.36.0 / XL2E 1.26.0 / TXT2E 1.6.0** (gemeinsame Module)

- `modDaten`: Rückkehr zu einer Vorversion trotz neuerem Backend. Neue Systeminfo `SchemaMinLesen` (Konstante `SCHEMA_MIN_LESEN = 1`), geschrieben beim Anlegen und bei jeder Umstellung. Ein Programm mit kleinerer Schema-Version arbeitet weiter, solange `SchemaMinLesen` nicht größer ist als seine Schema-Version; bisherige Umstellungen haben nur ergänzt. Erst eine nicht abwärtsverträgliche Umstellung erhöht die Konstante. Wirkt ab diesen Versionen; ältere Versionen sperren ein neueres Backend weiterhin.
- `modEntwicklung`: Makro `VersionsdateiSchreiben` speichert die Mappe und schreibt `<Produkt>.version.txt` (Version, Dateiname, Größe, Stand) daneben.
- Mappen-Änderungen: keine. Starter-Mappe: keine (Schaltfläche „Vorversion starten“ legt der Code an).
- Ungetestet in Excel, insbesondere: Selbst-Update (`ChangeFileAccess` + Ersetzen der offenen Mappe), Versionslesen aus der Temp-Kopie, Rückfrage nach gescheitertem Start.

## TXT2E 1.5.1 / XL2E 1.25.1 – 06.12.2026

- Ist die Briefpapier-Vorlage (.xltx) in der Seitenlayout-Ansicht gespeichert, fragte Excel beim Erzeugen „Die von Ihnen ausgewählte Spaltenbreite ist breiter als eine Seite …“. Die neue PDF-Mappe wird jetzt gleich auf die Ansicht Normal umgeschaltet (`NormalAnsicht` in `modProdukt`).
- Mappen-Änderungen: keine.

## TXT2E 1.5.0 / PDF2E 1.35.0 – 06.12.2026

Aus Franks Prüfung der Gessner-E-Rechnungen (RE 2603539, 2603542), gemeinsamer `modParserBSI`:

- **Gratisware ohne Preis** („8003 Gessner Premium 30 l  1  30,000“, darunter „001 ** gratis **“ bzw. „für TK“ und „** gratis **“) wird eine eigene Position mit Menge Ka/Fa, Preis 0,00 und Betrag 0,00. Der Vermerk „** gratis **“ ohne Betrag hängt „(gratis)“ an ihre Bezeichnung. Bisher wurde die Zeile als Folgezeile an die Position davor angehängt.
- **„Zahlungsziel: 18 Tage, 2 % Skonto“** wird als Zahlungsfrist erkannt (`ZahlungszielLesen`), damit Fälligkeit und Zahlungstext (BT-20) der Rechnung entsprechen. Der Skonto steht nur im Text, nicht als strukturierte Skonto-Angabe (offene Frage 3 an Gessner).
- XL2E unverändert (Parser nicht enthalten).
- Mappen-Änderungen: keine.

## TXT2E 1.4.1 – 06.12.2026

- `modProdukt.QuellPdfErstellen`: schaltet vor dem Aufbau der PDF-Mappe auf den Drucker „Microsoft Print to PDF“ (Anschluss Ne00–Ne30 wird gesucht, „auf“/„on“) und danach zurück. Excel richtet auch „Als PDF speichern“ am aktiven Drucker aus; mit Franks HP lag das Briefpapier 4 mm tiefer. Fehlt der Drucker, bleibt alles wie bisher (Info im Protokoll).
- Mappen-Änderungen: keine.

## TXT2E 1.4.0 / PDF2E 1.34.0 / XL2E 1.25.0 – 06.12.2026

Franks Wunsch: keine unnötigen Klicks bei Rechnungen, die schon erzeugt wurden.

- Neue Einstellung **Rückfrage bei erzeugter Rechnung** (gemeinsam `modDaten.ErzeugtRueckfrage`): leer/Nein = keine Rückfrage, nur Info im Protokoll (beim Einlesen) bzw. vorhandene E-Rechnung wird ersetzt (beim Erzeugen); Ja = immer fragen (bisheriges Verhalten); Andere Plätze = nur fragen, wenn die Rechnung laut Verarbeitungsprotokoll an einem anderen Rechner erzeugt wurde oder ihre Herkunft unbekannt ist.
- `VerarbeitungInfo` liefert zusätzlich, ob der Rechner ein anderer war.
- **Mappen-Änderung (optional):** Zeile „Rückfrage bei erzeugter Rechnung“ im Blatt Einstellungen. Fehlt sie, gilt „keine Rückfrage“. Empfehlung für Krug (4 Plätze): `Andere Plätze`.

## TXT2E 1.3.5 – 06.12.2026

Befund aus Franks Tests (RE 2603538): Excel zeichnet Kopfzeilenbilder beim PDF-Export 2,5 % breiter und 5,1 % höher (unabhängig vom Drucker; geprüft mit HP PageWide und Microsoft Print to PDF). Mit Bildgröße 20,48 × 28,26 cm in der Vorlage liegt das Briefpapier genau auf A4 (gemessen im PDF: 595,3 × 842,4 pt).

- `modProdukt.TextSetzen`: setzt die Bildgröße der Folgeseiten nicht mehr auf 21 × 29,7 cm; beide Größen kommen aus der Vorlage.
- Vorgabe linker Rand 14 mm (Text bündig mit der Absenderzeile bei 15,9 mm).
- **Vorlage anpassen:** beide Kopfzeilenbilder auf 28,26 × 20,48 cm, Seitenverhältnis nicht gesperrt (siehe ANLEITUNG_TXT2E.md). Druckfeste Briefpapier-Bilder (Balken 5 mm vom Rand) im Projektordner `txt2e/briefpapier/v2/`.

## TXT2E 1.3.4 – 06.12.2026

Franks Wunsch (RE 2603546, zwei Seiten mit viel Platz und Übertrag):

- `modProdukt.SeitenZusammenfassen`: Endet eine Seite mit „ÜBERTRAG:“ und passt der Rest der Folgeseite (ab ihrer Übertrag-Zeile) noch auf die PDF-Seite, wird er angehängt; wiederholter Kopf, beide Übertrag-Zeilen und eine doppelte Trennlinie entfallen. Passt es nicht, bleibt der Seitenwechsel von BSI. Echte Spool-Datei (Nachbau): 10 von 11 mehrseitigen Rechnungen werden einseitig, die dreiseitige zweiseitig.
- Vorgabe unterer Rand 45 statt 29 mm (Fußzeile des Gessner-Briefpapiers beginnt bei ca. 254 mm). Gilt nur bei leerer Einstellung „Briefpapier-Ränder (mm)“.
- Nur das PDF-Bild ändert sich, die E-Rechnung (XML) nicht. Mappen-Änderungen: keine.

## TXT2E 1.3.3 / PDF2E 1.33.9 / XL2E 1.24.6 – 06.12.2026

Franks Wunsch: Eine schon erzeugte Rechnung erneut einzulesen ist kein Datenproblem.

- `modEinlesen` (gemeinsam): Nach der bestätigten Rückfrage „Rechnung … wurde am … erzeugt. Trotzdem fortfahren?“ steht der Vermerk als **Info** im Protokoll statt als Warnung. Prüfen zeigt danach OK, im Stapelfenster bleibt die Zeile grün bzw. „OK“. Die Rückfrage selbst bleibt (Schutz gegen doppelten Versand an mehreren Plätzen).
- Mappen-Änderungen: keine.

## TXT2E 1.3.2 – 06.12.2026

- PDF: Leerzeilen zwischen den Anschriftzeilen (BSI druckt sie für das vorgedruckte Papier) entfallen; eine Leerzeile vor „R E C H N U N G“ bleibt.
- Vorlage: Hinweistexte „Quellcode-Ordner“ und „Anwendungslogo“ nennen das jeweilige Produkt statt immer PDF2E (nur neue Mappen; in bestehenden Mappen ist es nur Text).
- Mappen-Änderungen: keine.

## TXT2E 1.3.1 – 06.12.2026

Anlass: erste E-Rechnung auf Gessner-Briefpapier (RE 2603538, Mustang gültig): „An“ klebte an der Absenderzeile, Anschrift rund 3 cm eingerückt.

- `modProdukt.TextEinzugEntfernen`: gemeinsamer Einzug aller Zeilen entfällt; auf Seite 1 wird die Anschrift (vor „R E C H N U N G“) bündig nach links gerückt, die Zeile „An“ entfällt.
- Neue Vorgaben (nur bei leerer Einstellung): Briefpapier-Ränder 12;20;30;29 (links 12 statt 25 mm), Briefpapier-Anschrift ab 55 statt 50 mm.
- Mappen-Änderungen: keine. Steht in den Einstellungen ein eigener Wert, gilt dieser.

## TXT2E 1.3.0 – 06.12.2026

Franks Wunsch: im Stapelfenster alles erledigen, ohne das Fenster zu verlassen.

- Klick in der Liste lädt die Rechnung (Blatt Rechnung, Positionen, Protokoll), Doppelklick öffnet die Teildatei `RE_….txt` im Editor (Notepad). Neue Schaltfläche **Datei anzeigen** dafür.
- Zwei Schaltflächenreihen: Nächste Rechnung, Ausgewählte laden, Datei anzeigen, Zurückstellen, Schließen; darunter Alle neu prüfen, Prüfen, E-Rechnung erzeugen, E-Mail erstellen (rufen dieselben Abläufe wie die Schaltflächen im Blatt).
- Geändert: `frmStapel`, `modStapel`, `clsStapelListe`. PDF2E/XL2E unverändert. Mappen-Änderungen: keine.

## TXT2E 1.2.6 / PDF2E 1.33.8 – 06.12.2026

- `modParserBSI.EmpfaengerSetzen`: gleiche Anschriftzeilen direkt hintereinander nur einmal (Franks Wunsch, RE 2603569: zweimal „Abteilung Streckenfaktura“). Ergebnis: Name „EDEKA … Thüringen“, Straße „Abteilung Streckenfaktura“, 97227 Rottendorf.
- Mappen-Änderungen: keine.

## TXT2E 1.2.5 / PDF2E 1.33.7 – 06.12.2026

Anlass: RE 2603569 (EDEKA-Streckenrechnung, Lieferort Diska): Fehler „Rechnungsnummer fehlt“, „Rechnungsdatum fehlt“. Kopf „Kunden-Nr. Rechnung-Nr. Rech.Datum“ steht rechts neben „Wir lieferten an:“, die Werte in der Zeile des Lieferort-Namens. Mit `kopfAusLayout` brach die Kopfschleife beim Lieferort-Block ab, bevor sie diese Zeile las.

- `modParserBSI` (PDF2E/TXT2E, nur mit `kopfAusLayout`): nach dem Lieferort-Block weiter nach der Kopfzeile suchen; 13-stellige GLN ohne Beschriftung unter der Anschrift → GLN Rechnungsempfänger (f_KGLN), unter dem Lieferort → f_LGLN.
- Nachbau und Test in `tests/spool_test.py` (erfundener Kopf nach RE 2603569).
- XL2E unverändert. Mappen-Änderungen: keine.

## TXT2E 1.2.4 / PDF2E 1.33.6 / XL2E 1.24.5 – 06.12.2026

Anlass: RE 2603549 (Franks TXT2E-Test): Warnung „enthält einen Betrag“ bei „Zahlungsziel: 30 Tage, 4,45 % Skonto“.

- `modEinlesen.NichtUebernommenAuswerten`: Zahl mit folgendem „%“ zählt nicht als Betrag (Regex mit `(?!\s*%)`).
- Mappen-Änderungen: keine.

## TXT2E 1.2.3 – 06.12.2026

Anlass: Doppelklick lädt weiter nicht (Franks Test).

- `clsStapelListe.Verbinden` bekommt die Hülle (`Me.Controls("lvStapel")`) und probiert `.Object` und das Objekt selbst, genau wie `clsDateiAblage` (dort funktioniert das Ablegen).
- Protokoll: „Stapelfenster: Doppelklick verbunden“ bzw. Warnung mit Grund beim Öffnen des Fensters, „Doppelklick empfangen“ beim ersten Doppelklick. Damit lässt sich sehen, an welcher Stelle es hängt.
- Mappen-Änderungen: keine.

## TXT2E 1.2.2 / PDF2E 1.33.5 / XL2E 1.24.4 – 06.12.2026

- Stapelfenster unter den Schaltflächen im Blatt Rechnung, linksbündig (Franks Screenshot); eine Sekunde später noch einmal ausgerichtet wie das Ablagefenster. Sind die Schaltflächen nicht sichtbar, gilt die letzte Position.
- Gemeinsames `modAblage`: Lage der Schaltflächen in Bildschirm-Punkten als `SchaltflaechenBereich` (aus `NebenSchaltflaechen` herausgelöst, Ablagefenster unverändert).
- Mappen-Änderungen: keine.

## TXT2E 1.2.1 – 06.12.2026

Anlass: Frank meldet, der Doppelklick in der Liste lädt die Rechnung nicht (1.1.0/1.2.0).

- `clsStapelListe.DblClick` merkt die Zeile, geladen wird per `Application.OnTime` (`StapelDoppelklickLaden`), wie `AblageVerarbeiten` beim Ablagefenster. Einlesen direkt im ActiveX-Ereignis lief nicht.
- `StapelKlasseVerbinden` liefert bei Fehlschlag den Grund, `frmStapel` schreibt ihn als Warnung ins Protokoll.
- **Unsicher:** Ursache nicht in Excel nachgestellt; falls es weiter nicht geht, zeigt das Protokoll, ob das Ereignis verbunden ist.
- Mappen-Änderungen: keine.

## TXT2E 1.2.0 / PDF2E 1.33.4 / XL2E 1.24.3 – 06.12.2026

Anlass: Frank möchte das Stapelfenster wie das Ablagefenster nur beim Blatt Rechnung sehen.

- `modStapel`: `StapelAuffrischen` (Blattwechsel, Mappe aktiviert), `StapelVerbergen` (merkt Position), `StapelGeschlossen` (Schließen/X: verborgen bis „Stapel anzeigen“), `StapelEntladen`. „Stapel anzeigen“ wechselt ins Blatt Rechnung. Beim Start mit offenem Stapel erscheint das Fenster erst im Blatt Rechnung.
- Gemeinsames `DieseArbeitsmappe.doccls` ruft diese Makros über `ProduktAufruf` (in PDF2E/XL2E ohne Wirkung).
- Mappen-Änderungen: keine. Wichtig: `DieseArbeitsmappe` muss mit importiert werden (VbaSync „Alle importieren“ bzw. Text von Hand einfügen).

## TXT2E 1.1.0 / PDF2E 1.33.3 / XL2E 1.24.2 – 06.12.2026

Anlass: Franks Test des Stapelfensters (18 Rechnungen).

- Doppelklick auf eine Rechnung lädt sie (= „Ausgewählte laden“). Ereignis über neue Module `clsStapelListe` (WithEvents ListView) und `modStapelKlasse` (Application.Run wie bei der Ablage, damit `frmStapel` ohne MSComctlLib-Verweis kompiliert).
- Neue Schaltfläche **Prüfen** im Stapelfenster (ruft `PruefenStarten` wie die Schaltfläche im Blatt Rechnung).
- Nach Prüfen (Blatt oder Fenster) führt `StapelGeprueft` die Zeile nach (gemeinsames `modAnwendung` ruft es über `ProduktAufruf`, in PDF2E/XL2E ohne Wirkung).
- Das ListView zeigte ✓ und ► als „?“ (kann nur Zeichen der Windows-Codepage). Jetzt „OK“, „Warnung“, Uhrzeit und „>“ für die aktuelle Rechnung.
- Mappen-Änderungen: keine. Neue Module `clsStapelListe.cls` und `modStapelKlasse.bas` kommen mit „Alle importieren“.

## TXT2E 1.0.2 / PDF2E 1.33.2 – 06.12.2026

Anlass: Franks TXT2E-Test, RE 2603540: Warnung „Pfand nicht in Lieferung und Rücknahme aufteilbar“ bei `202 Fass 30,00 EU   1   37   2   39   2   30,00   60,00`. Die „1“ gehört zur Bezeichnung und wurde als alter Saldo gelesen.

- `modParserBSI.LeergutAufteilen` (gemeinsam PDF2E/TXT2E): Ohne eindeutige Zuordnung werden die vorderen Werte nacheinander weggelassen (höchstens ALT, LIEFERUNG, ZURÜCK vor NEU). Nachbau und Test in `tests/parser_test.py` / `tests/spool_test.py`.
- XL2E unverändert (nutzt modParserBSI nicht). Mappen-Änderungen: keine.

## TXT2E 1.0.1 / PDF2E 1.33.1 / XL2E 1.24.1 – 06.12.2026

Anlass: Franks erster TXT2E-Test, Backend-Pfad nur als Ordner eingetragen (`D:\…\Daten`): Access legte `Daten.accdb` an, danach wollte das Programm den Ordner öffnen (Fehler 3051 „Backend anlegen“).

- `modDaten.BackendPfad`: Ordner → `<Ordner>\<Produkt>_Daten.accdb`; Pfad ohne Endung → `.accdb` angehängt. Hinweis im Protokoll beim Start. Hinweistext im Blatt Arbeitsplatz ergänzt.
- Mappen-Änderungen: keine.

## TXT2E 1.0.0 / PDF2E 1.33.0 / XL2E 1.24.0 – 06.12.2026

Neues drittes Produkt **TXT2E** für BSI-Druckdateien (Spool, ESC/P, Codepage 437) mit vielen Rechnungen je Datei (Franks OK 06.12.2026, Variante 2 mit Listenfenster). Anleitung: `ANLEITUNG_TXT2E.md`.

- `src/txt2e/`: gemeinsame Module plus `modProdukt` (Quelle Spool, PDF aus dem Rechnungstext auf Briefpapier-Vorlage oder Text-Briefkopf), `modSpool` (aufteilen in `%TEMP%\TXT2E\<Spool>\RE_<Nr>.txt`, Duplikate und Seiten ohne Rechnungsnummer übersprungen), `modStapel` + `frmStapel` (Stapelfenster, nicht modal, ListView mit Farben, Rückfall ListBox; Nächste Rechnung mit Halt, Ausgewählte laden, Zurückstellen, Alle neu prüfen). Kein Massenversand.
- `modParserBSI` jetzt gemeinsam für PDF2E und TXT2E (`src/gemeinsam.txt` kennt Modulgruppen: `datei produkt …`, `tools/abgleich.py` gleicht nur innerhalb der Gruppe ab).
- Parser (wirkt auch in PDF2E, Layout Flaschen/Liter): neuer Parameter `kopfAusLayout` (Anschrift, ILN-Kopf, „An“, Lieferort-Block „Wir lieferten an:“ mit ILN-Nr. aus dem Layout-Text); Teilkästen als Bruchteil (Flaschen / Packgröße, z. B. 10 von 20 = 0,5); Pfand-Saldo als eine Position, wenn kein LEERGUT-KONTO auf der Rechnung steht; Leergutzeilen mit Rest der Bezeichnung; Liefertag-Zeile mit vorangestellter Nummer; Flaschen/Liter-Erkennung ohne Groß-/Kleinschreibung; Skonto-Basis darf auch der Warenwert vor Rückvergütung sein.
- Gemeinsame Module: `ProduktAufruf` nach Einlesen, Erzeugen und Mail (`StapelEingelesen`, `StapelErzeugt`, `StapelMail`) und beim Start (`ProduktStart`), ohne Wirkung in PDF2E/XL2E. Ablagefenster und Selbsttest verstehen `ABLAGE_ENDUNGEN = "*"` (jede Datei).
- Build: `vorlage/build_xlsx.py`, `build_starter.py`, `pakete.py` und `doku/anwenderhilfe_pdf.py` kennen `txt2e`; Produktmarker der Anwenderhilfe erlauben mehrere Produkte (`<!-- nur xl2e txt2e -->`).
- Tests: `tests/spool_test.py` mit erfundener Musterdatei `tests/spool/L400_muster` (erzeugt von `muster_erzeugen.py`), echte Spool-Datei über Umgebungsvariable `TXT2E_SPOOL` (12 Rechnungen, Summen und Anschriften stimmig). Die echte Datei liegt nicht im Repo.
- Mappen-Änderungen: TXT2E ist eine neue Mappe (`TXT2E.xlsx` im ZIP). Blatt „Stapel“ und Schaltfläche „Stapel anzeigen“ legt der Code selbst an. PDF2E und XL2E: nur Code tauschen, keine Mappen-Änderung.
- **Unsicher:** TXT2E ist in Excel noch nicht getestet (Python-Nachbau geprüft).

## PDF2E 1.32.0 / XL2E 1.23.0 – 05.12.2026

Robustheit Punkte 6, 7 und 8 (Franks OK 05.12.2026).

- **Diagnose exportieren** (neues gemeinsames Modul `modDiagnose`): Schaltfläche im Blatt Start (bei älteren Mappen beim Start ergänzt) und Makro `<Produkt>_DiagnoseExportieren`. Textdatei mit Programm, Excel, Rechner, Benutzer, Ergebnis von „Einrichtung prüfen“ (still neu ausgeführt), Einstellungen, VBA-Verweisen, Kopfdaten der letzten Rechnung, letzten 300 Protokolleinträgen. Keine Bank- und Kundenstammdaten.
- **Selbsttest** (neues gemeinsames Modul `modSelbsttest`): Makro `<Produkt>_Selbsttest`. Liest alle Dateien im Ordner der neuen Einstellung „Musterrechnungen-Ordner“ mit dem echten VBA-Code ein und prüft sie, ohne E-Rechnung. Ergebnis im Blatt „Selbsttest“, Vergleich mit `Erwartung.csv` (wird beim ersten Lauf nach Rückfrage angelegt, neue Dateien werden angehängt). Schließt die Lücke zwischen Python-Nachbau und VBA (siehe XL2E 1.16.1).
- `modEinlesen`: Einlesen aufgeteilt in Dateiauswahl und `RechnungEinlesenPfad(pfad, selbsttest)`; im Selbsttest ohne Rückfrage „schon erzeugt“ und ohne MsgBox (Fehler gehen an den Aufrufer).
- **Einrichtung prüfen:** Warnung bei Internet-Markierung (Mark of the Web, `InternetMarkierung` in `modHilfen`) der Mappe und aller per `EinrichtungDatei` geprüften Dateien. Unsicher, ob VBA den Datenstrom überall lesen kann (sonst kein Hinweis).
- **Backend-Sperre:** `PfadFehlerHinweis` erklärt DAO-Fehler 3006/3008/3045/3734 (in Access gesperrt), 3050/3051 (Sperrdatei, Rechte), 3188/3197/3218/3260 (Datensatz an anderem Platz gesperrt), 3043/3044 (Netzwerk). Auch in den Meldungen „Daten konnten nicht geladen werden“, „Löschen/Übernahme fehlgeschlagen“.
- Änderungen an der Mappe: keine Pflicht. Neue Einstellung „Musterrechnungen-Ordner“ nur für den Selbsttest (Zeile von Hand ergänzen). Schaltfläche „Diagnose exportieren“ legt der Code selbst an. Neue Module `modDiagnose`, `modSelbsttest` kommen mit „Alle importieren“.

## XL2E 1.22.0 – 05.12.2026

Anlass: Franks PDF RE 2602571 (Kaiserhof Neudorf, zwei BSI-Seiten mit ÜBERTRAG): drei Seiten, Seite 2 nur mit dem Rest von BSI-Seite 1 und dem Übertrag, Seite 3 mit wiederholter Anschrift mitten auf der Folgeseite.

- Ursache: BSI-Seite 1 (Zeilen 1–52) ist ohne Verkleinerung rund 26 cm hoch. Mit dem Briefpapier (Anschrift ab 57 mm, Fußzeile ab 271 mm) passt das nicht, Excel brach zusätzlich vor dem manuellen Umbruch um.
- Jetzt: Höhe jeder BSI-Seite (zwischen den manuellen Umbrüchen) wird gemessen, der Zoom so gewählt, dass jede auf eine Seite passt (2 % Reserve, kleinster Zoom aus Breite und Höhe, Warnung unter 50 %). Bei 2602571 rechnerisch 80 %.
- Auf Folgeseiten werden die Zeilen zwischen Umbruch und Kun-Nr-Kasten ausgeblendet (Anschrift, RECHNUNG), außer der Zeile mit „Blatt“.
- Vorgabe Ränder 25;20;30;29: oben 30 mm, damit Folgeseiten unter der Kopflinie (im PDF bei 24 mm) beginnen, unten 29 mm (Fußzeilenlinie im PDF bei 271 mm). Seite 1 ändert sich dadurch nicht, sie beginnt mit der Anschrift.

## XL2E 1.21.1 – 05.12.2026

Anlass: Franks PDF RE 2602570 mit 1.21.0: Anschrift berührt die Rücksendezeile, steht eingerückt (Spalte D), € und Linien aus Spalte M wieder auf Seite 2.

- Gemessen: Excel setzt das Briefpapier-Bild rund 4 mm tiefer als entworfen (Rücksendezeile 52,7 statt 48,9 mm). Vorgabe „Briefpapier-Anschrift ab (mm)“ jetzt 57.
- Anschrift wird an den linken Textrand gerückt (Zellen der Anschriftzeilen von Spalte D in die erste Inhaltsspalte, linksbündig).
- Breite: Die Rechnung war fast genau so breit wie der Platz (100 %), Excel druckt Spalten aber etwas breiter. Jetzt 3 % Reserve.

## XL2E 1.21.0 – 05.12.2026

Anlass: Franks PDF RE 2602556 mit Vorlage (Briefpapier auf beiden Seiten da): Anschrift zu hoch (über der Rücksendezeile), Euro-Spalte M wieder auf Seite 2, rechter Rand unruhig.

- **Neu `BriefpapierLayout`:** Ränder kommen nicht mehr aus der Vorlage, sondern aus der Einstellung „Briefpapier-Ränder (mm)“ (Vorgabe 25;20;25;31). Leere Randspalten (Spalte A) ragen in den linken Rand, sodass der Text bei 25 mm beginnt wie im Briefpapier. Zoom = Platz zwischen den Rändern / Breite der Spalten mit Inhalt (höchstens 100 %), damit auch Spalte M (€) auf die Seite passt.
- **Anschrift:** Zeile 1 wird so hoch gesetzt, dass die erste Anschriftzeile bei „Briefpapier-Anschrift ab (mm)“ beginnt (Vorgabe 52 mm, unter der Rücksendezeile).
- **Grafik:** `ScaleWithDocHeaderFooter` und `AlignMarginsHeaderFooter` aus, Bild der Folgeseiten per Code auf 21 × 29,7 cm. Im PDF von Frank waren beide Bilder 21,5 × 31,2 cm groß (unterste Fußzeilenzeile abgeschnitten).
- **Standardschrift:** Angleichen über das Format einer leeren Zelle statt `Styles("Normal")` (im PDF war die Anschrift noch in Aptos).
- Druckbereich ohne Vorgabe in der BSI-Datei: bis zur letzten Spalte/Zeile mit sichtbarem Inhalt.

## XL2E 1.20.3 – 05.12.2026

Anlass: Franks erstes PDF mit Briefpapier-Vorlage (RE 2602556): Seite 1 ohne Briefpapier, Seite 2 mit Briefpapier und nur €-Zeichen und Linienresten.

- **Spaltenbreiten:** Excel misst Spaltenbreiten in Zeichen der Standardschrift der Mappe. Die BSI-Datei hat Arial 10, eine neue Vorlage Aptos bzw. Calibri 11. Dadurch wurden alle Spalten breiter, Spalte M (€) und die Linien aus Spalte L rutschten auf eine zweite Seite. `InhaltUebertragen` setzt jetzt die Standardschrift der neuen Mappe auf die der BSI-Datei, bevor kopiert wird.
- **Sicherheitsnetz:** Ist die Rechnung danach immer noch breiter als die nutzbare Seitenbreite der Vorlage, wird auf eine Seite Breite verkleinert (Info im Protokoll).
- Seite 1 ohne Briefpapier liegt an der Vorlage: Bild in der normalen statt in der Kopfzeile „Erste Seite“ (siehe Anleitung).
- Änderungen an der Mappe: keine.

## XL2E 1.20.2 – 05.12.2026

- PDF ohne Briefpapier-Vorlage (Briefkopf als Text): Die mittlere Kopfzeile der BSI-Datei (`&A` = Blattname „PA400_00“) stand im PDF zwischen Absender und Logo. Sie wird jetzt geleert. Gefunden in Franks PDF 2602256_ZUGFeRD.pdf.
- Änderungen an der Mappe: keine.

## XL2E 1.20.1 und PDF2E 1.31.1 – 05.12.2026

Anlass: Frank, Warnung „Zahlungskondition … ist eine Lastschrift … ohne Bankkonto der Brauerei“ bei Fiedler-Rechnungen mit „Betrag wird durch SEPA-Basislastschrift erhoben“.

- Steht die Lastschrift im Zahlungstext der Rechnung, ist sie gewollt: nur noch **Info** (Zahlungsart 59, ohne Bankkonto der Brauerei, Mandatsreferenz nicht auf der Rechnung). Die Warnung bleibt, wenn die Lastschrift nur aus der beim Empfänger hinterlegten Kondition kommt. „Gläubiger-ID fehlt“ bleibt Warnung.
- Änderungen an der Mappe: keine.

## XL2E 1.20.0 und PDF2E 1.31.0 – 05.12.2026

Anlass: Frank, Robustheit Punkt 5 (unbekannte Rechnungszeilen deutlicher melden).

- Ausgangslage: Fehlende oder falsch gelesene Beträge fängt der Summenabgleich schon ab (Warenwert, Pfand, Netto, MwSt, Rechnungsbetrag; fehlt ein Wert der Rechnung, ist das ein Fehler). Nicht zugeordnete Zeilen standen aber nur als „Info“ im Protokoll.
- **Nach dem Einlesen** (`modEinlesen.NichtUebernommenAuswerten`, gemeinsam): Alle Einträge „Nicht übernommen: …“ dieses Einlesens werden gezählt. Enthält einer einen Betrag (z. B. `12,50`, `1.234,56-`), wird er zur **Warnung** mit Hinweis „bitte prüfen, ob er in der E-Rechnung fehlt“, dazu eine Zusammenfassung. Ohne Betrag nur eine Info-Zusammenfassung.
- **Prüfstatus:** „OK - bereit zum Erzeugen (n Warnungen im Protokoll)“, wenn seit dem Einlesen Warnungen anfielen (gleiche Meldungen einmal gezählt).
- **XL2E-Parser:** Beträge in Spalte L, die bisher still übergangen wurden, erzeugen jetzt „Nicht übernommen: Zeile n (Leergut | CO2-Miete | Summenblock) … | Betrag …“; Meldungen nennen die Excel-Zeile. Trennlinien in Spalte L zählen nicht als Betrag (`HatZahl`). Python-Nachbau zieht mit; alle 9 Excel-Muster weiter OK und ohne neue Warnung. PDF2E: 144 nicht übernommene Zeilen der Testtexte, keine mit Betrag, also keine neuen Warnungen.
- Änderungen an der Mappe: keine.

## XL2E 1.19.0 und PDF2E 1.30.0 – 05.12.2026

Anlass: Frank, Robustheit Punkte 2, 3 und 4.

- **Hülle je Schaltfläche** (modHilfen: `AktionBeginnen`, `AktionBeenden`, `AktionFehler`, `ExcelZuruecksetzen`): Einlesen, Prüfen, E-Rechnung erzeugen, E-Mail erstellen und Einrichtung prüfen rufen ihren Ablauf (`…Ablauf`, privat) über eine öffentliche Hülle mit gleichem Makronamen auf. Die Schaltflächen bleiben unverändert.
  - Punkt 3: Läuft schon eine Aktion, wird ein zweiter Start (Doppelklick, PDF/Excel ins Ablagefenster während des Laufs) mit „… läuft noch“ abgewiesen. Eine Sperre, die älter als 10 Minuten ist, gilt als hängengeblieben.
  - Punkt 2: Nach jeder Aktion und nach unerwarteten Fehlern wird Excel zurückgesetzt (ScreenUpdating, EnableEvents, Berechnung automatisch, Statusleiste, Mauszeiger, Kopiermodus). Unerwartete Fehler kommen als Meldung mit Klartext und Protokolleintrag statt im Debugger.
- **Punkt 4, keine halbfertige E-Rechnung:** Die E-Rechnung entsteht zuerst als `~<Rechnungsnr><Zusatz>_in_Arbeit.pdf` im Ausgabeordner und wird erst nach Smart-Tools-Prüfung, PDF/A-Korrektur und Existenzkontrolle in den endgültigen Namen umbenannt (`DateiUmbenennen`: bis 10 s Wiederholung, sonst Kopie). Bei einem Fehler wird nur die Arbeitsdatei gelöscht; eine schon fertig umbenannte E-Rechnung bleibt erhalten (bisher wurde bei einem späteren Fehler auch die fertige Datei gelöscht). STUB: `.daten.xml` wird mit umbenannt.
- Änderungen an der Mappe: keine.

## XL2E 1.18.0 und PDF2E 1.29.0 – 05.12.2026

Anlass: Frank, Robustheit Punkt 1 „Einrichtung beim Start prüfen“.

- **Neues gemeinsames Modul `modEinrichtung`** (in `src/gemeinsam.txt`): Schaltfläche **Einrichtung prüfen** im Blatt Start (fehlt sie, legt der Start sie an, ohne die Mappe als geändert zu markieren), Makros `PDF2E_EinrichtungPruefen` / `XL2E_EinrichtungPruefen`. Ergebnis im Blatt **Einrichtung** (wird angelegt): Bereich, Prüfung, Ergebnis (OK/Hinweis/Warnung/Fehler, farbig), Wert, Abhilfe.
- Geprüft: Version, Excel-Version/Bitness, Speicherort, Dezimaltrennzeichen; VBA-Verweise „NICHT VORHANDEN“ (braucht Vertrauen in das VBA-Projektobjektmodell, sonst Hinweis); Ausgabeordner (gültig, Laufwerk erreichbar, vorhanden, Schreibprobe), Eingangsordner; Backend (Pfad, Laufwerk, Ordner, Schreibrechte für die Sperrdatei, ACE installiert, Datei öffnen, Schema-Version), Backup-Ordner; E-Rechnung-Adapter (STUB = Warnung), Smart-Tools-Lizenz (`SmartToolsEinrichtung`, Aufruf per Application.Run); klassisches Outlook (nur Registry, Outlook wird nicht gestartet); Ablagefenster (MSCOMCTL); Logos; Stammdaten (Anschrift, USt-IdNr./Steuernummer, Standard-Bankkonto mit IBAN, Standard-Zahlungskondition, Sammelkundennummern, Gläubiger-ID). PDF2E zusätzlich pdftotext und Layout, XL2E Briefpapier-Vorlage, Briefkopf-Logo, Quellblatt (`modProdukt.EinrichtungProdukt`).
- **Beim Start** (nach dem Splash) läuft die Prüfung still; nur bei Fehlern eine Meldung mit „Blatt anzeigen?“. Abschalten: Einstellung „Einrichtung beim Start prüfen“ = Nein (fehlt die Zeile, gilt Ja).
- Die Prüfung ändert nichts außer dem Blatt Einrichtung; Schreibproben werden sofort gelöscht.
- Anwenderhilfe: Abschnitt „Einrichtung prüfen“.
- Änderungen an der Mappe: keine nötig. Blatt „Einrichtung“ und die Schaltfläche legt der Code selbst an. Optional Zeile „Einrichtung beim Start prüfen“ im Blatt Einstellungen (Ja/Nein).

## XL2E 1.17.0 und PDF2E 1.28.0 – 05.12.2026

Anlass: Frank, beide Anwendungen sollen bei allen Pfadzugriffen vorher prüfen und verständliche Meldungen ausgeben statt Excel-/VBA-Fehlern.

- **Neue gemeinsame Pfadfunktionen (modHilfen):** `PfadBereinigt` (Leerzeichen, Anführungszeichen aus „Als Pfad kopieren“, Backslash am Ende), `PfadEinstellung`, `DateiVorhanden`/`OrdnerVorhanden` (ohne Laufzeitfehler, auch bei nicht verbundenem Netzlaufwerk; `Dir$` meldete dort Fehler 52/68 und lieferte bei leerem Pfad irgendeine Datei), `PfadGueltig`, `LaufwerkErreichbar`, `DateinameBereinigt`, `OrdnerBereit`, `FehlerMitHinweis` (Klartext zu Fehler 52, 53, 55, 57, 61, 67, 68, 70, 71, 75, 76).
- **E-Rechnung erzeugen:** Quelldatei noch vorhanden? Ausgabeordner: leer, ungültiger Pfad, Laufwerk/Freigabe nicht erreichbar, fehlt (Rückfrage und Anlegen), Schreibprobe (fehlende Rechte). Rechnungsnummer leer wird gemeldet, unzulässige Zeichen im Dateinamen (`/ : * ? " < > |`) werden durch `_` ersetzt. Fehlermeldung nennt die Datei.
- **Einlesen:** gewählte Datei wird geprüft. Eingangsordner fehlt: Hinweis, Dateiauswahl öffnet im zuletzt benutzten Ordner. XL2E: Excel-Rechnung mit gleichem Namen bereits in Excel geöffnet wird gemeldet (sonst Excel-Fehler 1004). PDF2E: pdftotext-Pfad leer oder falsch mit Hinweis auf die Einstellung; TEMP-Ordner geprüft; Löschen der Textdatei bricht nie das Einlesen ab.
- **XL2E Briefpapier-Vorlage nicht gefunden:** Meldung mit OK (ohne Briefpapier weiter) / Abbrechen. Bisher nur Warnung im Protokoll.
- **Backend:** ungültiger Pfad, nicht erreichbares Laufwerk und fehlender Ordner werden unterschieden. Sicherung: nicht erreichbares Laufwerk vs. fehlende Rechte. `OrdnerAnlegen` liefert bei ungültigem Pfad False statt Laufzeitfehler.
- **Smart Tools:** fehlender Lizenzordner in %APPDATA% wird klar gemeldet.
- E-Mail-Anhang, Doppelklick auf Dateifelder, Logo im Info-Fenster: Prüfung ohne Laufzeitfehler.
- **Starter 1.1.1** (`src/starter/modStarter.bas`): lokaler Programmordner, der nicht angelegt werden kann, wird gemeldet; Dateiprüfung ohne Laufzeitfehler; Klartext zu Fehler 52/53/68/70/75/76. Optional: nur nötig, wenn der Starter neu importiert wird.
- Änderungen an der Mappe: keine.

## XL2E 1.16.9 und PDF2E 1.27.5 – 05.12.2026

- Ausgabeordner mit Backslash am Ende (`d:\PRJ\…\E-Rechnungen\`) ergab `…\E-Rechnungen\\2602256_ZUGFeRD.pdf`. Ein Backslash am Ende wird jetzt entfernt. (Korrektur: Die eigentliche Ursache bei Frank war der fehlende Ordner, siehe 1.16.8.) Ebenso beim Eingangsordner für die Dateiauswahl. Gemeinsamer Code, daher PDF2E 1.27.5.
- Änderungen an der Mappe: keine.

## XL2E 1.16.8 und PDF2E 1.27.4 – 05.12.2026

Anlass: Frank, „E-Rechnung erzeugen“ in XL2E meldet „PDF aus der Excel-Rechnung: Das Dokument wurde nicht gespeichert …“.

- **Fehlender Ausgabeordner:** „E-Rechnung erzeugen“ prüft vorher, ob der Ausgabeordner existiert. Fehlt er, Rückfrage „Jetzt anlegen?“ (Ja legt ihn samt übergeordneter Ordner an, Nein bricht ab mit Hinweis auf das Blatt Einstellungen). Excels PDF-Export meldet bei fehlendem Ordner nur „Das Dokument wurde nicht gespeichert“; die neutrale Mappe hat als Vorgabe `C:\Rechnungen\ZUGFeRD`. Gemeinsamer Code (modZugferd, modDaten.OrdnerAnlegen jetzt öffentlich), daher PDF2E 1.27.4.
- XL2E: Fehlermeldung des PDF-Exports nennt den Zielpfad.
- Änderungen an der Mappe: keine.

## XL2E 1.16.7 – 05.12.2026

Anlass: Fiedler RE 2602572 (Pension Edelweiß, Gutschrift Kohlensäure-Restinhalt).

- Eine Zeile mit Preis und Betrag direkt nach einem Block „Leergutrückgabe:“ (ohne neue Lieferschein-Zeile) ist eine Ware und beendet den Leergut-Block. Bisher galt sie als Leergut-Information (hier „501 Kohlensäure - Co2, −1 × 25,97 = −25,97“, Gutschrift für Restinhalt 5,4 kg). Negative Menge bleibt negativ.
- Python-Nachbau: RE 2602572 stimmt (Warenwert −25,97, Pfand −30,00, Netto −55,97, MwSt −10,63, Gutschrift −66,60), die übrigen acht Muster weiter OK.
- Änderungen an der Mappe: keine.

## XL2E 1.16.6 – 05.12.2026

Anlass: Fiedler RE 2602571 (Gaststätte Kaiserhof, zwei Seiten, sieben Lieferscheine, CO2-Miete).

- **CO2-Mietabrechnung** nach NETTOWERT („Nr | geliefert am | zurück | … | Tage | Satz | Betrag“): je Flasche eine Position „CO2-Miete Flasche 22008523, 31.07.2026-30.11.2026“, Menge = Tage, Einheit DAY, wie in PDF2E. Sie steht nach NETTOWERT und wird für den Abgleich zum Warenwert addiert. Bisher wurde die Zeile als Skonto missverstanden (Basis −30.112.026).
- Nachlass mit Zusatz wie „Vergütungssortiment“, dessen Basis kleiner als der Warenwert ist (hier ohne Reinigung, CO2 und Fassbrause), meldet die Abweichung nur noch als Info statt Warnung.
- Python-Nachbau: RE 2602571 stimmt (Netto 1.330,66 inkl. Pfand 6,20 und CO2-Miete 0,66, MwSt 252,83, Betrag 1.583,49), die übrigen sieben Muster weiter OK.
- Änderungen an der Mappe: keine.

## XL2E 1.16.5 und PDF2E 1.27.3 – 05.12.2026

Anlass: Fiedler RE 2602562 (Getränke Fischer GmbH, zwei Seiten, Rabattzeilen, Lastschrift).

- **Mehrseitige Rechnung:** Von „ÜBERTRAG“ am Seitenende bis zum Kopf der nächsten Seite wird nichts ausgewertet; auf der Folgeseite werden „Art-Nr“ und „ÜBERTRAG“ übersprungen, der Abschnitt der Vorseite läuft weiter. Die Anschrift kommt nur von Seite 1 (bisher hätte XL2E alle Texte der Spalte D bis zum Kopf von Seite 2 als Anschrift gelesen).
- **Rabattzeile unter einer Position** („./. 2,00% Rabatt“, nur Betrag −3,70): Nachlass auf Belegebene mit Bezug auf den Artikel darüber; im WARENWERT ist er schon abgezogen.
- Neu angelegte Zahlungskondition mit „Lastschrift“ im Text heißt „SEPA-Lastschrift“ statt „Zahlbar sofort (2)“ (gemeinsamer Code, daher PDF2E 1.27.3). Bereits angelegte Konditionen bleiben, wie sie sind.
- Python-Nachbau: RE 2602562 stimmt (Warenwert 3.068,51 − 61,37 = 3.007,14, Pfand −394,00, Netto 2.613,14, MwSt 496,50, Betrag 3.109,64), die übrigen sechs Muster weiter OK.
- Änderungen an der Mappe: keine. Optional im Blatt „Zahlungskonditionen“ die Zeile „Zahlbar sofort (2)“ (Text SEPA-Basislastschrift) in „SEPA-Lastschrift“ umbenennen; dann auch im Blatt „Empfaenger“ bei den betroffenen Kunden.

## XL2E 1.16.4 und PDF2E 1.27.2 – 05.12.2026

Anlass: Fiedler RE 2602561 (Deutsches Eck Thalheim, drei Lieferscheine, Rückware, Lastschrift).

- **Positionen nach „Leergutrückgabe:“ fehlten:** Eine neue Zeile „Lieferschein: …“ beendet jetzt den Block „Leergutrückgabe:“. Bisher galten die Fässer des dritten Lieferscheins (5 × Orgelpfeifenbräu, 4 × Magisterbräu) als reine Leergut-Information.
- **Rückware:** Position mit negativem Betrag und Artikelnummer (Menge positiv gedruckt, Zeile „** Rückware **“ darunter) geht mit negativer Menge in die E-Rechnung, auch bei Fassbier je hl (−0,3 hl × 184,00 = −55,20).
- **Lastschrift:** Hinweis wie „Betrag wird durch SEPA-Basislastschrift erhoben“ ergibt eine Zahlungskondition mit diesem Text (fällig sofort), damit Zahlungsart 59 (SEPA-Lastschrift). Die Standard-Kondition „Sofort“ bleibt dann nicht stehen (gemeinsamer Code modEinlesen, daher PDF2E 1.27.2; in PDF2E ohne Wirkung, solange der Zahlungstext kein „Lastschrift“ enthält). Gläubiger-ID aus Blatt „Brauerei“, Zeile „Gläubiger-ID“ (Prüfung warnt, wenn sie fehlt); eine Mandatsreferenz steht nicht auf der Rechnung.
- Zahlungsfrist-Erkennung nur in Zeilen ohne Betrag (sonst hätte „Lastschriftvergütung … -8,83“ gegriffen).
- Python-Nachbau: RE 2602561 stimmt (Warenwert 441,60 − 8,83 = 432,77, Pfand 0,00, MwSt 82,23, Betrag 515,00), die übrigen fünf Muster weiter OK.
- Änderungen an der Mappe: keine. Für Lastschrift-Rechnungen im Blatt „Brauerei“ die Zeile „Gläubiger-ID“ füllen (wird bei Bedarf angelegt).

## XL2E 1.16.3 – 05.12.2026

- **Lieferort ohne Kennwort:** Zeile wie „GW 77 Eibenstock, Schneeberger Str. 13c“ (Spalte D zwischen WARENWERT und Leergutkonto, RE 2602557: Filiale 77 der Getränkewelt, Rechnungsempfänger Muldentaler Getränke GmbH) wird Lieferort: Name, Straße, Ort = letztes Wort des Namens (Eibenstock). Die Rechnung nennt keine PLZ. Nur wenn kein „Lieferort:“ gelesen wurde und der Teil nach dem Komma eine Hausnummer enthält. Bei Fiedler noch zu bestätigen.
- Änderungen an der Mappe: keine (VbaSync „Alle importieren“).

## XL2E 1.16.2 – 05.12.2026

Anlass: Fiedler RE 2602557 (Muldentaler Getränke, Skontoabzug).

- **Nachlass unter WARENWERT:** Zeile wie „Skontoabzug 14 Tage | Vergütungssortiment | 470,00 | EU | 2,00 | -9,40“ wird Nachlass auf Belegebene (BG-20), wie Skonto/Vergütung in PDF2E; Prüfung von Basis × Prozent und Basis = Warenwert (Warnung bei Abweichung). „NETTOWERT:“ ersetzt den Warenwert für den Abgleich.
- **Zahlungsfrist:** „Zahlbar innerhalb 14 Tagen nach Rechnungsdatum“, „Zahlbar sofort …“ und „… nach n Tagen … fällig“ ergeben die Zahlungskondition wie in PDF2E 1.26.0 (Standard passt → bleibt, sonst Kondition suchen/anlegen und beim Empfänger hinterlegen).
- Python-Nachbau: RE 2602557 stimmt (Warenwert 470,00 − 9,40 = 460,60, Pfand 124,00, Netto 584,60, MwSt 111,07, Betrag 695,67), die übrigen vier Muster weiter OK.
- Änderungen an der Mappe: keine (VbaSync „Alle importieren“).

## XL2E 1.16.1 – 05.12.2026

Anlass: erster Excel-Test mit Fiedler RE 2602556 (Gutschrift FFW Kaufungen), Protokoll: Warenwert 0,00, Pfand und Rechnungsbetrag „fehlt“.

- **Positionen fehlten:** Nach der Zeile „Kun-Nr. RechNr“ sprang der Code drei statt zwei Zeilen weiter und übersprang die Kopfzeile „Art-Nr“, die bei allen bisherigen Mustern direkt darunter steht. Ohne sie wurde keine Warenposition gelesen.
- **Erste Leergutzeile fehlte:** Nach „LEERGUT-KONTO:“ ebenso eine Zeile zu weit (dadurch Netto −160,00 statt −110,60).
- Ursache beider Fehler: Der VBA-Code wich vom Python-Nachbau (tests/xl_parser_test.py) ab, `GoTo naechste` zählt selbst eine Zeile weiter. XL2E war bisher noch nie mit echten Dateien in Excel gelaufen.
- **Gutschrift:** Summenzeile „G U T - S C H R I F T“ (auch „MINUS-RECHNUNGSBETRAG“) wird wie „RECHNUNGSBETRAG“ gelesen. Negative Pfandsumme „(incl. -197,50 Pfand)“ wird erkannt. Die E-Rechnung bleibt Rechnungsart 380 mit negativen Beträgen, wie die Minus-Rechnung in PDF2E.
- Python-Nachbau: gleiche Erkennung; RE 2602556 und die drei bisherigen Muster stimmen (Warenwert 86,90, Pfand −197,50, Netto −110,60, MwSt −21,01, Gutschrift −131,61).
- Änderungen an der Mappe: keine (VbaSync „Alle importieren“).

## PDF2E 1.27.1 und XL2E 1.16.0 – 05.12.2026

Wunsch Frank (Einrichtung XL2E für Fiedler).

- **XL2E: Ablagefenster** wie in PDF2E. Excel-Rechnung (`.xlsx`, `.xlsm`, `.xls`) aus dem Explorer in das schwebende Fenster „XL2E - Excel ablegen“ ziehen, dann läuft derselbe Ablauf wie mit „Excel einlesen“ (einlesen, Vorgaben, prüfen). Excel-Sperrdateien (`~$…`) werden ignoriert. Abschalten mit Einstellung **Excel-Ablagefeld** = `Nein` (keine Zeile = an). Diagnose: Alt+F8 > `XL2E_AblageDiagnose`.
- Die Ablage-Module (`modAblage`, `modAblageKlasse`, `clsDateiAblage`, `frmAblage`) sind jetzt gemeinsam (src/gemeinsam.txt). Dateiart, Endungen und Name der Einstellung stehen je Produkt in `modProdukt` (`ABLAGE_DATEIART`, `ABLAGE_ENDUNGEN`, `ABLAGE_EINSTELLUNG`). PDF2E 1.27.1: nur diese Umstellung, Ablauf und Einstellung „PDF-Ablagefeld“ unverändert.
- **Änderungen an der Mappe:**
  - XL2E: VbaSync „Alle importieren“ bringt vier neue Teile (`modAblage.bas`, `modAblageKlasse.bas`, `clsDateiAblage.cls`, `frmAblage.frm`/`.frx`). Danach im VBA-Editor einmal *Extras > Verweise* > **Microsoft Windows Common Controls 6.0 (SP6)** anhaken, sonst Kompilierfehler in `clsDateiAblage`. Speichern, schließen, neu öffnen. Trust Center ActiveX darf nicht auf „Alle Steuerelemente ohne Benachrichtigung deaktivieren“ stehen (wie PDF2E).
  - PDF2E: VbaSync „Alle importieren“, sonst nichts.

## PDF2E 1.27.0 und XL2E 1.15.0 – 05.12.2026

- Auslieferungsmappe kundenneutral (Wunsch Frank, für Erstinstallationen): `PDF2E.xlsx` und `XL2E.xlsx` im ZIP enthalten keine Krug- bzw. Fiedler-Daten mehr. Blatt Brauerei nur mit Angaben ohne Werte (Land = DE), Bankkonten und Empfaenger leer, Sammelkundennummern leer. Zahlungskonditionen (Sofort, 14/30 Tage) bleiben als allgemeine Vorgaben. pdftotext-Vorgabe jetzt `C:\PDF2E\xpdf\pdftotext.exe`.
- Starter 1.1.0: Update-Ordner, Programmordner lokal und Pfade aus Bereich 2 (Einträge mit „Pfad“ oder „Ordner“) dürfen relativ zum Ordner der Starter-Mappe angegeben werden, z. B. `Programm`, `Daten\PDF2E_Daten.accdb`, `..\Update`. Absolute Pfade (`C:\…`, `\\SERVER\…`) gehen weiter.
- Neu: `doku/installation.md`, Installationsanleitung mit Checkliste für Entwickler (nicht im ZIP).
- Änderungen an der Mappe: keine. Bestehende Kundenmappen und Backends bleiben unberührt; die neutrale Mappe betrifft nur Neuinstallationen. Den Starter bei Bedarf neu importieren (`modStarter.bas`), alte Starter 1.0.0 laufen weiter mit absoluten Pfaden.

## PDF2E 1.26.4 und XL2E 1.14.4 – 05.12.2026

- Anwenderhilfe: Abschnitt „Noch offen“ entfernt (Klärungen mit Kunden gehören nicht in die Hilfe, Wunsch Frank), ebenso „noch mit Hoffmann zu klären“ bei der Lieferanten-GLN. Der Hinweis „nur ein Wert in Vorgaben“ steht jetzt bei „Was braucht welcher Empfänger?“.

## PDF2E 1.26.3 und XL2E 1.14.3 – 05.12.2026

- Anwenderhilfe: Einstellung „E-Rechnung-Adapter“ (SMARTTOOLS/STUB) entfernt, sie dient nur Entwicklung und Test (Wunsch Frank). Bleibt in ANLEITUNG.md beschrieben; tests/anwenderhilfe_test.py führt sie unter TECHNISCH.

## PDF2E 1.26.2 und XL2E 1.14.2 – 05.12.2026

- Anwenderhilfe: Getränke Ziegler gehört zur G5 (seit 2023 Ziegler-Gruppe) und ist G5-Anschlusshaus; Tabelle „Was braucht welcher Empfänger?“ führte Ziegler fälschlich als normalen Kunden. Vorgaben `G5` und ZR-Nummer werden über die Mitgliedsnummer automatisch gesetzt (seit 1.25.0), auch in der Tabelle so beschrieben. Hinweis Frank. Kein Codeänderung außer Versionsnummer.

## PDF2E 1.26.1 und XL2E 1.14.1 – 05.12.2026

- Gläubiger-ID von einer Rechnung mit SEPA-Lastschrift („… und mit der Gläubiger-ID DE31ZZZ… am … ein“) wird ins Blatt „Brauerei“, Zeile „Gläubiger-ID“, übernommen. Fehlt die Zeile, wird sie angelegt; steht dort eine andere ID, Warnung (die der Rechnung geht in die E-Rechnung). Damit ist sie auch für Kunden mit Lastschrift-Kondition ohne Mandat auf der Rechnung vorhanden. Hinweis Frank. Gemeinsamer Code (modEinlesen).

## PDF2E 1.26.0 und XL2E 1.14.0 – 05.12.2026

Wunsch Frank nach der Proberechnung Saalfeld RE 2621941 (REWE Markt GmbH -Ost-).

- **Zahlungsfrist von der Rechnung:** „Rechnung wird nach n Tagen auch ohne Mahnung fällig“ und „Zahlbar sofort …“ werden gelesen (modParserBSI.ZahlungszielLesen, alle BSI-Layouts). Passt die Standard-Kondition (gleiches Zahlungsziel, keine Lastschrift), bleibt sie. Sonst wird eine Kondition mit dem Text der Rechnung gesucht bzw. im Blatt „Zahlungskonditionen“ angelegt („Fällig nach 27 Tagen“, Zahlungsziel 27) und beim Empfänger in Spalte F eingetragen, wenn dort nichts steht. Steht dort eine Kondition mit anderem Zahlungsziel, gilt das Blatt, Warnung im Protokoll. Fälligkeit (BT-9) = Rechnungsdatum + n Tage; die Einstellung „Zahlungsfrist Zusatztage“ (optional, fehlt = 0) verschiebt das für neu angelegte Konditionen, z. B. 1 = Rechnungsdatum + n + 1 (Auslegung „nach 27 Tagen“ wird mit dem Kunden geklärt).
- **Zahlungsart passt zur Kondition:** Enthält Bezeichnung oder Text der Zahlungskondition „Lastschrift“, schreibt die E-Rechnung Zahlungsart 59 (SEPA-Lastschrift) ohne Bankverbindung der Brauerei statt 58 (Überweisung). Mandatsreferenz nur, wenn sie auf der Rechnung steht; Gläubiger-ID von der Rechnung oder aus dem Blatt „Brauerei“, Zeile „Gläubiger-ID“ (optional). Prüfen warnt bei Lastschrift ohne Mandat und bei fehlender Gläubiger-ID. Gemeinsamer Code (modHilfen, modAdapterSmartTools, modAdapterStub, modPruefen, modEinlesen).
- Testmuster RE 2621941 (tests/pdftotext, tests/pdftotext_raw), Test der Fristerkennung über alle Muster.
- Mappe: keine Pflichtänderung. Optional Zeile „Gläubiger-ID“ im Blatt Brauerei und Einstellung „Zahlungsfrist Zusatztage“.

## PDF2E 1.25.0 und XL2E 1.13.0 – 04.12.2026

Wunsch Frank.

- G5: Mitgliedsnummer in der Anschrift der BSI-Rechnung („Mitgl. Nr: 270 0040“, RE 2604311 an Getränke Ziegler) wird beim Einlesen als ZR-Nummer (BT-10) ins Blatt „Empfaenger“ übernommen, wenn die Spalte leer ist, und steht nicht mehr im Käufernamen. Bei einer G5-Nummer (27xxxxx) und leerer Spalte „Vorgaben“ wird dort `G5` eingetragen. Abweichung zum Blatt: Warnung, das Blatt gilt.
- G5: Prüfung warnt, wenn das Leistungsdatum (BT-72) fehlt; laut G5-Guideline Pflicht.
- XL2E: dieselbe Erkennung der Mitgliedsnummer in der Anschrift (Spalte D, modParserXL). Gilt für alle Brauereien (Krug, Saalfeld, Fiedler, künftige) und alle BSI-Layouts, weil alle Anschriften über EmpfaengerSetzen bzw. AnschriftLesen laufen.

## PDF2E 1.24.3 und XL2E 1.12.3 – 04.12.2026

- G5: Die G5-Lieferantennummer (BT-29, `ram:SellerTradeParty/ram:ID` ohne Schema) wird jetzt vor der GLN (`ram:GlobalID`) angelegt. Smart Tools schreibt die Kennungen in der Reihenfolge von `AddId`; mit GLN lag `ram:ID` bisher hinter `ram:GlobalID`, das CII-Schema verlangt sie davor. Folge war der xsd-Schema-Fehler „SellerTradeParty … ungültiges untergeordnetes Element ID“ und keine Datei (Meldung Frank, RE 2604311). Gemeinsamer Code (modAdapterSmartTools).

## PDF2E 1.24.2 und XL2E 1.12.2 – 03.12.2026

- „E-Mail erstellen“: Eine Adresse zählt nur als vorhanden, wenn sie gültig aussieht (name@domain.tld, ohne Leerzeichen; mehrere mit ; oder , getrennt, jede muss passen). Sonst Meldung „Keine gültige E-Mail-Adresse vorhanden (Kunde …: '…'). Bitte im Blatt 'Empfaenger' eintragen.“ mit Rückfrage „E-Mail-Entwurf trotzdem erstellen?“. Wunsch Frank. Gemeinsamer Code (modMail).

## PDF2E 1.24.1 und XL2E 1.12.1 – 03.12.2026

- Barrechnung ohne Käufer und ohne E-Mail-Adresse: „E-Mail erstellen“ zeigt eine gemeinsame Rückfrage (keine E-Rechnung nötig, Adresse fehlt, Entwurf mit Original-PDF trotzdem erstellen?) statt zwei Meldungen nacheinander. Wunsch Frank. XL2E nur gemeinsamer Code.

## PDF2E 1.24.0 und XL2E 1.12.0 – 03.12.2026

Wunsch Frank.

- **E-Mail erstellen** prüft zuerst die E-Mail-Adresse. Fehlt sie: Meldung „E-Mail-Adresse fehlt … Bitte im Blatt 'Empfaenger' eintragen.“ mit Rückfrage „E-Mail-Entwurf trotzdem erstellen?“ (Ja/Nein). Warnung im Protokoll wie bisher; die Meldung nach dem Entwurf entfällt.
- Mail mit der **Original-PDF** (Barrechnung): Absätze der Mailvorlage, die „E-Rechnung“ oder „ZUGFeRD“ enthalten, entfallen.
- Zeilen wie „Lieferung an:“ ohne Wert (leerer Platzhalter) entfallen im Mailtext (gilt für alle Mails).
- Gemeinsamer Code (modMail), daher auch XL2E 1.12.0.

## PDF2E 1.23.6 und XL2E 1.11.2 – 03.12.2026

Anlass: Frank: „Prüfung ohne Fehler. Die E-Rechnung kann erzeugt werden.“ ist bei einer Barrechnung ohne Käufer falsch.

- „Prüfen“ meldet bei einer Kleinbetragsrechnung ohne Käufer jetzt: Prüfung ohne Fehler, aber die Käuferangaben fehlen für eine E-Rechnung; nötig ist sie bis 250 EUR nicht. Gemeinsamer Code (modAnwendung), daher XL2E 1.11.2 (ohne Wirkung).

## PDF2E 1.23.5 – 03.12.2026

Anlass: Protokoll bei Frank: „Fenster nicht neben den Schaltflächen: Fehler 438“.

- Fensterbereiche (`ActiveWindow.Panes`) werden über den Index statt mit `For Each` durchlaufen (vermutete Ursache, unsicher). Die Meldung nennt jetzt zusätzlich den Schritt (Schaltflächen, Fensterbereich, DPI, Umrechnung, Fenster setzen).

## PDF2E 1.23.4 – 03.12.2026

Anlass: Frank: Mit 1.23.3 stand das Fenster wieder rechts oben (Ersatzposition), nicht neben den Schaltflächen.

- Position wird eine Sekunde nach dem Anzeigen noch einmal berechnet (`AblageAusrichten` per OnTime), falls Excel Blattwechsel und Bildlauf noch nicht abgeschlossen hatte.
- Gelingt es nicht, steht der Grund im Protokoll („Ablagefeld: Fenster nicht neben den Schaltflächen: …“) und in PDF2E_AblageDiagnose. XL2E unverändert (1.11.1).

## PDF2E 1.23.3 und XL2E 1.11.1 – 03.12.2026

Wunsch Frank: Funktionen nicht mischen.

- Barrechnung ohne Käufer: „E-Rechnung erzeugen“ zeigt nur noch den Hinweis (Käuferangaben fehlen, nicht nötig bis 250 EUR) und fragt nicht mehr nach einer E-Mail. Die E-Mail mit der Original-PDF gibt es weiter über „E-Mail erstellen“. Gemeinsamer Code, daher XL2E 1.11.1 (ohne Wirkung).

## PDF2E 1.23.2 – 03.12.2026

Wunsch Frank: Fenster neben den Schaltflächen statt rechts oben.

- Das Ablagefenster steht beim Anzeigen rechts neben den Schaltflächen im Blatt „Rechnung“ und ist so hoch wie der Schaltflächenblock. Sind die Schaltflächen nicht sichtbar (weggescrollt), gilt die bisherige Position. Umrechnung Bildschirmpixel → Punkte über die Bildschirm-DPI (Windows-API `GetDeviceCaps`).
- XL2E unverändert (1.11.0).

## PDF2E 1.23.1 – 03.12.2026

Anlass: Frank: Laufzeitfehler 13 „Typen unverträglich“ beim Wechsel ins Blatt Rechnung, Zeile `mAblage.Verbinden lv` (modAblageKlasse).

- Die Klasse bekommt jetzt die Hülle des Steuerelements und probiert sie und deren `.Object`. Fehler beim Verbinden fängt sie selbst ab (Fehler in Makros, die per `Application.Run` laufen, landen sonst trotz Fehlerbehandlung im Debugger).
- Gelingt keines von beiden, erscheint das Fenster nicht; im Protokoll steht „Ablagefeld: Ereignis nicht verbunden … (Typ …)“ mit den Objekttypen.
- `AblageKlasseAktiv` meldet nur noch „aktiv“, wenn das Ereignis wirklich verbunden ist. XL2E unverändert (1.11.0).

## PDF2E 1.23.0 und XL2E 1.11.0 – 03.12.2026

Anlass: Franks Tests mit 1.20.2 bis 1.22.1: Das Feld im Blatt zeigte immer wieder nur „PDF hier“ (Bild statt aktives Steuerelement), Ablegen landete bei Excel („Dateiformat und Dateierweiterung passen nicht“). Entscheidung Frank: schwebendes Fenster.

- **Ablagefenster** `frmAblage` (neue UserForm, ohne Steuerelemente; die ListView wird zur Laufzeit hinzugefügt). Erscheint rechts oben über Excel, sobald das Blatt „Rechnung“ angezeigt wird, verschwindet bei anderen Blättern und anderen Mappen. Position merkt es sich bis zum Schließen. X verbirgt es bis zum nächsten Öffnen der Mappe.
- Das alte Feld im Blatt wird beim Start und vor dem Speichern entfernt.
- Der Verweis auf MSComctlLib bleibt in der Mappe (wird nicht mehr vor dem Speichern entfernt), weil das Fenster ihn nicht selbst setzt.
- Gemeinsamer Code (`DieseArbeitsmappe`): Aufruf bei jedem Blattwechsel, beim Wechsel zu einer anderen Mappe und beim Schließen. XL2E 1.11.0 nur deshalb.

## PDF2E 1.22.1 und XL2E 1.10.1 – 03.12.2026

- Barrechnung ohne Käufer, „E-Rechnung erzeugen“: Die Meldung sagt zuerst (Franks Text): „Bei dieser Barrechnung fehlen die Angaben zum Käufer. Wenn diese ergänzt werden, kann eine E-Rechnung erzeugt werden.“ Danach die Frage nach der E-Mail mit der Original-PDF. XL2E nur gemeinsamer Code.

## PDF2E 1.22.0 und XL2E 1.10.0 – 03.12.2026

Anlass: Barverkauf RE 2625576 (69,98 EUR, kein Käufer) meldete 3 Fehler, obwohl keine E-Rechnung nötig ist.

- **Kleinbetragsrechnung ohne Käufer** (Name, PLZ und Ort leer, Rechnungsbetrag laut PDF bis 250 EUR brutto, § 33/§ 34a UStDV): „Prüfen“ meldet keine Fehler mehr, sondern einen Hinweis; Status „OK - keine E-Rechnung nötig (Kleinbetrag ohne Käufer)“.
- „E-Rechnung erzeugen“ und „E-Mail erstellen“ fragen dann per Ja/Nein, ob eine E-Mail mit der **Original-PDF** erstellt werden soll. Ja = Outlook-Entwurf mit der Original-PDF (Mailvorlage wie sonst, im Protokoll vermerkt). Nein = nichts; für eine E-Rechnung Name, PLZ und Ort eintragen.
- Werden die Käuferdaten von Hand eingetragen, läuft alles wie bei jeder Rechnung (E-Rechnung möglich).
- Hinweis des Einlesens zum Barverkauf ist jetzt Info statt Warnung.
- XL2E 1.10.0: nur gemeinsamer Code, ohne Wirkung (gilt nur bei PDF-Quelle).

## PDF2E 1.21.2 – 03.12.2026

Anlass: Frank: Mit 1.21.1 zeigte das Feld wieder nur die erste Zeile, Ablegen öffnete die PDF in Excel.

- Ablagefeld wird nach dem Wechsel ins Blatt Rechnung und nach jedem Einlesen per `Application.OnTime` aktiviert statt direkt im Ereignis. Schlägt das fehl, steht der Grund im Protokoll. XL2E unverändert (1.9.1).

## PDF2E 1.21.1 und XL2E 1.9.1 – 03.12.2026

- **USt-IdNr. des Empfängers:** Steht sie auf der Rechnung, fehlt aber im Blatt „Empfaenger“ (z. B. Empfänger, die vor 1.19.0 mit der P.IVA im Namen angelegt wurden), wird sie dort eingetragen. Steht im Blatt eine andere, gilt weiterhin die aus dem Blatt, mit Warnung im Protokoll. Gemeinsamer Code, daher auch XL2E 1.9.1.
- Warnung bei steuerfreier innergemeinschaftlicher Lieferung ohne Hinweis auf der BSI-Rechnung: Fundstellen korrigiert (Hinweis: § 14 Abs. 4 Nr. 8 UStG, beide USt-IdNrn.: § 14a Abs. 3 UStG) und Zusatz, dass die E-Rechnung den Befreiungsgrund enthält.

## PDF2E 1.21.0 und XL2E 1.9.0 – 03.12.2026

Anlass: Frank: Ablegen funktioniert mit 1.20.2; Wunsch, Quell- und Ausgabedatei per Doppelklick zu öffnen.

- **Doppelklick** auf Quelldatei oder Ausgabedatei im Blatt Rechnung öffnet die Datei mit dem zugehörigen Programm. Fehlt die Datei, kommt eine Meldung. Beide Produkte (gemeinsamer Code).
- Ablagefeld: kurze Textzeilen „PDF hier / ablegen: / wird eingelesen / und geprüft“ (längere schnitt die Listenansicht ab). Die Diagnose-Einträge bei Klick und Ziehen sind wieder raus; „Abgelegt: n Datei(en)“ bleibt.

## PDF2E 1.20.2 – 03.12.2026

Anlass: Frank (Excel 32-Bit, ActiveX im Trust Center erlaubt): Feld da, Ereignis verbunden, aber Ablegen ohne Wirkung; von drei Textzeilen war nur die erste zu sehen.

- Feld wird nach dem Anlegen einmal aktiviert. Vermutung (unsicher): Excel zeigte das Steuerelement nur als Bild, das echte Fenster und damit das Ablageziel entstehen erst bei Aktivierung.
- Diagnose im Protokoll: „Klick ins Feld erkannt“, „Ziehen über dem Feld erkannt“, „Abgelegt: n Datei(en)“.

## PDF2E 1.20.1 – 03.12.2026

Anlass: Frank sieht das Ablagefeld nach dem Import von 1.20.0 nicht.

- Grund, warum das Feld nicht angelegt wurde (Einstellung, nicht registriert mit Hinweis auf System32/SysWOW64 je Excel-Bitness, Excel lehnt ActiveX ab, Blatt geschützt, Verweis fehlt), steht im Blatt Protokoll als „Ablagefeld: …“.
- Neues Makro **PDF2E_AblageDiagnose** (Alt+F8): zeigt alles auf einen Blick und bietet an, das Feld sofort anzulegen.
- XL2E unverändert (1.8.4).

## PDF2E 1.20.0 und XL2E 1.8.4 – 03.12.2026

Anlass: Franks Wunsch, PDFs per Drag&Drop direkt im Blatt einzulesen.

- **Ablagefeld im Blatt „Rechnung“** rechts neben den Schaltflächen: PDF aus dem Explorer hineinziehen = derselbe Ablauf wie „PDF einlesen“ (einlesen, Vorgaben, Prüfen). Bei mehreren PDFs wird die erste eingelesen, die Meldung nennt die übrigen.
- Das Feld (ListView aus MSCOMCTL.OCX) wird nach dem Start angelegt, nur wenn das Steuerelement für diese Excel-Bitness registriert ist. Sonst bleibt alles wie bisher.
- Nie mitgespeichert: vor dem Speichern entfernt (samt Verweis, falls der VBA-Projektzugriff erlaubt ist), danach neu angelegt. Bei schreibgeschützter Programmmappe keine Speicherabfrage.
- Ereigniscode in eigenem Klassenmodul `clsDateiAblage`, nur über `Application.Run` erreichbar: Fehlt das OCX, wird er nie kompiliert.
- Einstellung **PDF-Ablagefeld** = Nein schaltet das Feld ab (optional).
- Gemeinsamer Rahmen (`modAnwendung`, `DieseArbeitsmappe`): `ProduktAufruf`, `Workbook_AfterSave`. XL2E 1.8.4 nur deshalb, ohne Änderung für Anwender.
- `tests/vba_struktur_test.py` prüft auch Klassenmodule (`*.cls`).

## PDF2E 1.19.0 – 03.12.2026

Anlass: Tests mit RE 2619917 (Veranstaltung, 20 Seiten) und RE 2615039 (Lieferung nach Italien).

- **Stückartikel ohne Liter** im Layout Flaschen/Liter: Leihgeräte mit Mietpreis („8821 Doppelspüle 2 27,00 54,00“), CO2-Flaschen („712 CO2-Flasche 10 kg 1 28,00 28,00“), fehlende Gläser, „Vergütung Co2 voll zurück 8- 28,00 224,00-“ (negative Menge).
- **Artikel ohne Betrag** (Leihgerät, Ausgabe, Rücknahme, z. B. „8860 Schanktisch 3“) und ihre Zusatzzeilen: nur Protokoll „Ohne Betrag, nicht in die E-Rechnung“. Bisher wurden sie teils an die vorige Position angehängt.
- „006 ** leihweise / vermietet **“, „Rückgabe-Datum: …“ und „Nr: …“ werden übersprungen.
- „001 ** gratis ** 48,45-“ unter einer Position: Nachlass auf Belegebene.
- Mehrere Folgezeilen hintereinander werden alle an die Bezeichnung angehängt („mit Premix-Anlage“, „mit innenliegender Bar“, „SLF-BS 131“).
- Anrede „Herren“.
- **Ausland:** USt-IdNr. als eigene Namenszeile („P.IVA IT00404990681“) wird USt-IdNr. des Empfängers statt Teil des Namens. Land als Name hinter dem Ort („65026 Popoli (PE) - Italy“) wird Land IT, der Ort ohne Zusatz.
- **Keine MwSt und kein Befreiungshinweis**, Empfänger in einem anderen EU-Land mit USt-IdNr.: steuerfreie innergemeinschaftliche Lieferung (K, VATEX-EU-IC) mit Warnung. Die BSI-Rechnung enthält den nach § 14a Abs. 3 UStG nötigen Hinweis nicht.
- Neue Muster 2619917 und 2615039. XL2E unverändert (1.8.3).

## PDF2E 1.18.4 – 03.12.2026

Anlass: Test von 1.18.0 in Excel mit RE 2621600 (EDEKA Hessenring).

- Die Vergütung je Kasten („Vergütung Flaschenbier 10 Ka 0,35 3,50-“) liest PDF2E seit 1.18.1. Im Nachbau stimmen Warenwert (501,30) und Summen.
- Hinweiszeilen mit Doppelpunkt („Wochenendbereitschaftstelefon: 0151-…“) werden nicht mehr als Folgezeile an die Bezeichnung der Vergütung angehängt.
- Neues Muster 2621600. XL2E unverändert (1.8.3).

## PDF2E 1.18.3 – 03.12.2026

Anlass: Test von 1.18.0 in Excel mit RE 2622627 (Kaufland).

- Die Vergütung je Kasten („Vergütung Flaschenbier 35 Ka 0,62 21,70-“) war schon mit 1.18.1 behoben; Summen im Nachbau jetzt korrekt (Warenwert 450,68 nach Marketingrabatt und Vergütung).
- **Hinweissätze** wie „Es gelten die Konditionen aus der Konditionsvereinbarung.“ (Zeile endet mit Punkt) werden nicht mehr als Folgezeile an die Bezeichnung der Vergütung angehängt, sondern wie bisher protokolliert.
- **Kaufland-Postfachanschrift:** Die Zeile „Lieferanten Nr 415518“ zwischen Name und Postfach gehört nicht zur Anschrift (bisher wurde sie zur Straße). Sie wird als Info protokolliert, Straße ist jetzt „Postfach 1155“.
- Neues Muster 2622627.
- XL2E unverändert (1.8.3).

## PDF2E 1.18.2 – 03.12.2026

Anlass: Tests von 1.18.0 in Excel mit RE 2623455 (Minus-Rechnung mit Rückware) und RE 2623257 (Frachtkostenaufschlag).

- **Rückware:** „010 ** Rückware **“ unter jeder Position wird übersprungen (bisher nur „** Rückware **“). Fassbier-Rückware je hl hat jetzt eine negative Menge (Zeile 8: Menge x Preis).
- **Vergütung, Aufschlag und Skonto mit Vorzeichen:** Auf Minus-Rechnungen stehen sie umgekehrt („Vergütung Fassbier 0,90000-hl 13,00 11,70“, „Aufschlag Rückw. je hl Zustell 13,94000-hl 10,00- 139,40“, „Skonto 1.248,29-EU 2,00 24,97“). Negativ = Nachlass auf Belegebene (BG-20). Positiv erhöht den Betrag und wird eine Position mit Menge 1, Einheit pauschal, weil ein Abschlag nur mit positivem Betrag zulässig ist. Das gilt auch für „Frachtkostenaufschlag 20,15600 hl 7,00 141,09“ (RE 2623257). Danach passt die Skonto-Basis zum Warenwert.
- CO2-Mietabrechnung mit Rückgabedatum („2534991 5.06.2024 4.11.2026 22.10.2026- 4.11.2026 14 0,10 1,40“).
- Trennlinie aus „-“ und „Nr.: …“ unter „Rückgabe CO2-Flasche“ werden nicht mehr protokolliert.
- **Anschrift aus dem `-raw`-Text:** Xpdf `-layout` setzte „GmbH“ in die Zeile „Herr“, der Name wurde so „Falko Tiesel Fahrgastschifffahrt“ ohne GmbH.
- Windows-`-raw`-Ausgaben von Franks PC für alle Saalfeld-Muster: im Rumpf identisch mit Poppler, nur Kopfzeilen sind anders zusammengefasst. Neues Muster 2624214 (Netto, nur Windows-Ausgaben).
- XL2E unverändert (1.8.3).

## PDF2E 1.18.1 – 03.12.2026

Anlass: Test von 1.18.0 in Excel mit RE 2623955 (4 Fehler).

- **Fehlerbehebung:** „Vergütung Flaschenbier 15 Ka 0,35 5,25-“ (je Kasten statt je hl) wurde nicht erkannt. Steht sie direkt unter einer Position, ist sie im WARENWERT schon abgezogen und wird nur als Nachlass übernommen; unter WARENWERT mindert sie ihn wie bisher. Die Folgezeile „Aktion BV KW46“ wird an die Vergütung angehängt.
- Die Windows-Ausgabe von `pdftotext -raw` (Xpdf) ist für diese Rechnung bis auf die Kopfzeilen identisch mit Poppler; sie liegt als Testmuster im Repo.
- XL2E unverändert (1.8.3).

## PDF2E 1.18.0 und XL2E 1.8.3 – 03.12.2026

Anlass: weitere Testrechnungen desselben Kunden (2625469, 2625393, 2625340, 2625058, 2624958) mit Kundenanschrift, Leergut, Vergütungen, CO2-Miete und Gutschriftzeilen. Mit 1.16/1.17 bis zu 16 Fehler je Rechnung.

- **Neue Funktion: Layout mit Spalten Flaschen/Liter.** Erkannt am Tabellenkopf. Unter Windows (Xpdf) verschiebt `pdftotext -layout` die Positionsspalten (Bezeichnung, Mengen und Beträge in verschiedenen Zeilen). Kopf, Anschrift und Lieferort werden deshalb aus dem `-layout`-Text gelesen, Positionen, Leergut und Summen aus dem `-raw`-Text. Mit „Textdatei behalten = Ja“ entstehen zwei Textdateien.
- Positionen: Ka/Fa ist die Menge, Flaschen/Liter steht in der Info-Spalte. Bei Fassbier (Preis je hl) ist die Menge Liter/100 in hl (Einheit HLT). Rücknahmen mit nachgestelltem Minus.
- Folgezeilen unter einer Position oder Vergütung („5 Flaschen mit Glas“, „6 auf einen Streich“, „Preisausgleich“) werden an die Bezeichnung angehängt.
- „Vergütung Flaschenbier 6,83000 hl 9,90 67,62-“ wird ein Nachlass auf Belegebene. Wie Skonto mindert sie den Warenwert laut Rechnung, weil dieses Layout keine NETTOWERT-Zeile hat.
- CO2-Mietabrechnung: je Flasche eine Position „CO2-Miete Flasche <Nr>, <Zeitraum>“, Menge Tage, Einheit DAY (neu im Smart-Tools-Adapter, Code 460).
- Leergut-Konto mit kurzen Artikelnummern (6, 10, 136) und negativen Salden; „Nr: …“ unter „Rückgabe CO2-Flasche“ wird übersprungen.
- „Lieferung an:“ ergibt Name, Straße, Marktnummer, Ort und GLN des Lieferorts. Die PLZ steht nicht auf der Rechnung und bleibt leer.
- „ILN: <13 Ziffern>“ links im Kopf wird die GLN des Rechnungsempfängers (BT-46).
- Eine Anrede-Zeile („Herr“, „Frau“, „Firma“) über dem Namen gehört nicht mehr zum Namen.
- Zeile „Liefertag: … Lf-Nr: …“ wie „Nr:“.
- XL2E 1.8.3: nur der gemeinsame Adapter (Einheit DAY).
- Test: 5 neue Muster (Linux und Windows `-layout`, Poppler `-raw`), `test_flaschen_liter`. Die `-raw`-Ausgabe von Xpdf unter Windows ist noch nicht gegengeprüft.

## PDF2E 1.17.0 – 03.12.2026

Anlass: erste Testrechnung des neuen Kunden (RE 2625576, Barverkauf). BSI druckt dort ein etwas anderes Layout als bei Krug. Fehler beim Einlesen: Anschrift nicht erkannt, Warenwert „laut Rechnung 1,35“ statt 58,81, Lieferscheinzeile und Trennlinien als „Nicht übernommen“ im Protokoll.

- **Neue Funktion:** Kopfzeile „1034927 Liefertag: 3.12.2026 Nr: 27630 4000“ ergibt Lieferschein-Nr. 27630 und Lieferdatum 3.12.2026 (wie „Lieferschein: … vom …“ bei Krug).
- **Fehlerbehebung:** In der Zeile WARENWERT steht in diesem Layout zuerst die Litersumme (1,350), dann der Betrag (58,81). Gelesen wird jetzt die letzte Zahl mit zwei Nachkommastellen.
- Trennlinien aus „_“ und „=“ gelten als Trennlinien (bisher nur Rahmenlinien) und erscheinen nicht mehr im Protokoll.
- **Barverkauf ohne Anschrift** („-Barverkauf-“ ohne PLZ/Ort): Warnung mit Hinweis statt „Anschrift nicht erkannt“. Die Prüfung meldet fehlenden Namen/PLZ/Ort weiter als Fehler, weil eine E-Rechnung einen Käufer mit Anschrift braucht.
- Erkennung ohne eigene Layout-Variante: Einstellung „Layout-Variante“ bleibt STANDARD. Alle Krug-Muster unverändert OK.
- Test: Muster `tests/pdftotext/Rechnung_2625576.txt` und `_windows.txt` (Windows-Ausgabe von Franks PC), neuer `test_liefertag_layout`.
- XL2E unverändert (1.8.2).

## PDF2E 1.16.2 und XL2E 1.8.2 – 30.11.2026

- **Dokumentation:** Anwenderhilfe mit Briefkopf nur auf Seite 1 (Wunsch Frank), Folgeseiten ohne Kopf. Fußzeile auf jeder Seite mit Dokument, Version, Stand und „Seite x von y“. 6 statt 8 Seiten.
- Programmcode unverändert, nur Versionsnummer und Versionshistorie.

## PDF2E 1.16.1 und XL2E 1.8.1 – 30.11.2026

Anlass: Frank möchte für die Sachbearbeiter eine Beschreibung, was in welches Blatt gehört und welche Angaben Getränke Hoffmann, EDEKA, REWE, G5 usw. verlangen, als PDF im Layout seines Briefpapiers, das bei jeder Version automatisch mitwächst.

- **Dokumentation:** Anwenderhilfe als PDF. Quelle `doku/anwenderhilfe.md` (ein Text für beide Produkte, Abschnitte nur für PDF2E oder XL2E), Erzeugung `doku/anwenderhilfe_pdf.py` (reportlab, pypdf). Kopfbereich aus `doku/briefkopf.pdf` (aus dem Office-Dev-Briefbogen mit `--briefkopf` erzeugt: ohne Absenderzeile, Datum und Fußzeile mit Bank und Steuernummer; der vollständige Briefbogen liegt nur im Projektordner).
- `vorlage/pakete.py` legt `Anwenderhilfe_<Produkt>_<Version>.pdf` in jedes ZIP und daneben in den Zielordner.
- Neuer Test `tests/anwenderhilfe_test.py` (läuft vor jedem Paketbau): Jede Spalte der Blätter Empfaenger, Lieferorte, Pfandartikel, jede Zeile im Blatt Brauerei, jedes Feld der Mailvorlage, jeder Vorgaben-Wert aus dem Code und jede nicht technische Einstellung muss in der Hilfe stehen. Sonst entsteht kein Paket.
- Programmcode unverändert, nur Versionsnummer und Versionshistorie.

## PDF2E 1.16.0 und XL2E 1.8.0 – 30.11.2026

Anlass: Getränke Hoffmann kann die E-Rechnung 2604302 nicht verarbeiten: (a) Käufer-GLN 4326325000003 fehlt in `BuyerTradeParty`, Firmierung enthält „OT Groß Kienitz“; (b) Lieferanten-GLN 4399902610858 ist Hoffmann unbekannt; (c) Name des Warenempfängers enthält „Gruppe KG OT Groß Kienitz“.

- **Neue Funktion:** Spalte **Käufer-GLN** im Blatt „Empfaenger“ (Spalte 11, legt das Programm an). Wird als BT-46 mit Schema 0088 übergeben (`GlobalID`), wenn auf der Rechnung keine RE-GLN steht. Backend Schema-Version 5 (Feld Empfaenger.KGLN).
- **Fehlerbehebung:** Ortsteil-Zeile („OT …“, „Ortsteil …“) im Anschriftenblock war Teil des Namens (BT-44). Jetzt Adresszusatz (BT-51, neues Feld `f_KZusatz` „Adresszusatz Empfänger“, wird unten im Blatt „Rechnung“ angelegt). Übergabe an Smart Tools über `AddressLine2` mit später Bindung; fehlt die Eigenschaft, nur Warnung. Gilt für PDF2E (beide Layouts) und XL2E.
- **Neue Funktion:** Name des Warenempfängers (BT-70) aus Blatt „Lieferorte“, Spalte Name, wenn gepflegt (auch nachträglich beim „Prüfen“).
- „Prüfen“ warnt bei GLN-Kunden ohne Käufer-GLN.
- (b) Lieferanten-GLN: keine Codeänderung, Wert im Blatt „Brauerei“ (Zeile GLN) ist mit Krug/Hoffmann zu klären.
- Test: `tests/parser_test.py` prüft Name/Adresszusatz aller Muster (neu `test_empfaenger`).
- In Excel noch nicht getestet.

## XL2E 1.7.0 – 27.11.2026

Anlass: Briefpapier Fiedler mit drei Bankverbindungen, Steuernummer, USt-IdNr. und ILN passt nicht mehr in die Excel-Kopf-/Fußzeile (Textlänge). Tests mit Kopfzeilen-Grafik (Hintergrundtest 1.0.3–1.0.5): ganzseitiges Bild in der Kopfzeile funktioniert, das Bild der Kopfzeile „Erste Seite“ übernimmt Excel per VBA aber nicht, von Hand eingefügt schon.

- **Neue Funktion:** Einstellung **Briefpapier-Vorlage** (Pfad zu einer .xltx). Gesetzt: PDF aus einer neuen Mappe nach der Vorlage, Inhalt der BSI-Rechnung wird hineinkopiert (modProdukt.QuellPdfErstellen, InhaltUebertragen). Nicht gesetzt: wie bisher Briefkopf als Text. Datei fehlt: Warnung im Protokoll, Briefkopf als Text.
- Mappe: neue Zeile „Briefpapier-Vorlage“ im Blatt „Einstellungen“ (build_xlsx.py). Bestehende Mappen: Zeile von Hand ergänzen (Anleitung).
- Nur modProdukt (XL2E) geändert, keine gemeinsamen Module; PDF2E bleibt 1.15.3.
- In Excel noch nicht getestet.

## PDF2E 1.15.3 – 27.11.2026

Anlass: Bei RE 2604142 (Getränke Hoffmann) fehlten Rechnungsnummer, Rechnungsdatum und Kundennummer, die Summen stimmten.

- **Fehlerbehebung:** Die Kopfzeile „Kunden-Nr. RE-Nr. Datum“ wurde nur mit zweistelligem Tag und Monat erkannt. BSI druckt Tage unter 10 ohne führende Null („8.11.2026“). Jetzt sind ein- und zweistellige Tage und Monate erlaubt (beide Layouts). Keine Folge der Layout-Erkennung aus 1.15.0: Der Fehler bestand schon vorher und fiel nur bei Rechnungen vom 1. bis 9. eines Monats auf.
- Test: Kopf wird in allen Mustern geprüft, neues Muster RE 2604142 (Linux und Windows).
- XL2E bleibt 1.6.7 (keine gemeinsamen Module geändert).

## PDF2E 1.15.2 und XL2E 1.6.7 – 27.11.2026

Anlass: Test bei Krug mit 1.15.1. Dieselbe Rechnung (2604315) ließ sich erst nach einem Neustart von Excel neu erzeugen (Fehler 75). Die alte Datei war noch offen, nach Franks Test vermutlich durch Excel/Smart Tools selbst, und nach dem Löschen nur zum Löschen vorgemerkt.

- `DateiLoeschen` (modHilfen) benennt die vorhandene Datei zuerst in `…pdf.alt-Zeitstempel` um und löscht sie dann. Der Name ist damit sofort frei. Die umbenannte Datei verschwindet, sobald das andere Programm sie freigibt, spätestens beim Schließen von Excel.
- Die Fehlerbehandlung in modZugferd räumt ebenfalls über `DateiLoeschen` auf (bisher `Kill`, was einen gesperrten Rest hinterlassen konnte).
- Die Meldung bei Fehler 70/75 nennt als letzte Abhilfe, Excel neu zu starten.

## PDF2E 1.15.1 und XL2E 1.6.6 – 27.11.2026

Anlass: Bei Krug (Ausgabeordner F:\PDF2E\E-Rechnungen auf dem Netzlaufwerk) wurde die E-Rechnung angelegt und verschwand sofort wieder. Protokoll: „PDF/A-Korrektur nicht möglich (Fehler beim Zugriff auf Pfad/Datei)“, danach trotzdem „ZUGFeRD erzeugt“. Ein zweiter Versuch brach mit einem Zugriffsfehler ab.

- **Ursache:** Die PDF/A-Korrektur (seit 1.14.0) schrieb `…pdf.tmp`, löschte das Original (`Kill`) und benannte die Hilfsdatei um (`Name`). Hält ein anderes Programm die frisch gespeicherte Datei offen (Virenscanner, Explorer-Vorschau, Indexdienst; auf Netzlaufwerken häufig), ist sie nach `Kill` nur zum Löschen vorgemerkt. Das Umbenennen auf diesen Namen scheitert dann mit Fehler 75, und die Fehlerbehandlung löschte zusätzlich die `.tmp`. Sobald das andere Programm die Datei freigab, war sie weg. Beim zweiten Versuch stand die vorgemerkte Datei noch im Ordner, `Kill` ohne Fehlerbehandlung brachte den Laufzeitfehler.
- **Korrektur:** modPdfA baut das inkrementelle Update vollständig im Speicher auf und schreibt dann direkt in die vorhandene Datei (kein Löschen, kein Umbenennen, keine Hilfsdatei). Ist die Datei gesperrt, wird bis ca. 5 Sekunden erneut versucht; danach bleibt die Datei, wie Smart Tools sie gespeichert hat (Warnung im Protokoll).
- Smart-Tools-Objekt wird vor der Nachbearbeitung freigegeben.
- modZugferd: Überschreiben einer vorhandenen Datei wartet bis ca. 10 Sekunden, bis sie wirklich gelöscht ist (neue Prozedur `DateiLoeschen` in modHilfen), sonst verständliche Meldung statt Laufzeitfehler. Nach dem Erzeugen Kontrolle, dass die Datei noch existiert, Protokollzeile „Gespeichert: … (n Byte)“. Fehlerbehandlung löst beim Aufräumen keinen zweiten Laufzeitfehler mehr aus.
- XL2E 1.6.6: dieselben gemeinsamen Module.

## PDF2E 1.15.0 – 27.11.2026

Anlass: Testrechnung RE 2604269 an REWE Markt GmbH Zweig NL. Süd lieferte keine Positionen, keinen MwSt-Satz und keine Summen.

- **Neu: Tabellen-Layout der BSI-Rechnung** (Spalten Pos., ArtNr., Bezeichnung, Ka/Fa, Hl./Fl., Preis, Betrag, zzgl. MwSt.; Summenblock mit Pfand, Rundungsdifferenz MwSt., Summe 19% MwSt.). Erkennung am Tabellenkopf, Einlesen mit `pdftotext -raw` (`-layout` verschiebt unter Windows den Summenblock). Neue Prozeduren `IstBSITabelle` und `ParseBSITabelle` in modParserBSI, `PdfZuText` mit optionalem Modus.
- Empfängername ohne angehängtes „RE-“; die folgende Zeile „GLN: …“ wird GLN des Rechnungsempfängers.
- Pfand in diesem Layout als Saldo laut Rechnung (eine Position), da kein Leergut-Konto gedruckt wird.
- Versionshistorie im Programm um 1.14.2 bis 1.14.5 ergänzt.
- XL2E bleibt 1.6.5 (keine gemeinsamen Module geändert).

## PDF2E 1.14.5 und XL2E 1.6.5 – 27.11.2026

- **Backend-Abgleich je Tabelle und Feld:** Nach jeder Umstellung und bei jedem Start (nur lesend) prüft PDF2E, ob alle Tabellen und Felder vorhanden sind, die das Programm erwartet. Fehlt etwas, wird es ergänzt (mit Sicherung vorher, alle anderen Plätze müssen geschlossen sein). Vorhandene Felder werden nicht geändert, gelöscht oder umbenannt.
- **Fehlerbehebung:** Nach einer Schema-Umstellung wurden neue Einstellungen der Programmversion nicht ins Backend übernommen. Bei einem Fehler während der Umstellung bleibt das Backend nicht mehr exklusiv gesperrt.
- XL2E 1.6.5: dieselben gemeinsamen Module.

## PDF2E 1.14.4 und XL2E 1.6.4 – 27.11.2026

- **Fehlerbehebung:** Die Schema-Umstellung brach mit „Tabelle 'Lieferorte' ist bereits vorhanden“ ab, wenn eine frühere Umstellung teilweise gelaufen war (Tabelle schon da, Schema-Version nicht hochgesetzt). Die Schritte sind jetzt wiederholbar: vorhandene Tabellen und Felder werden übersprungen, fehlende Felder einer vorhandenen Tabelle ergänzt.
- XL2E 1.6.4: dieselben gemeinsamen Module.

## PDF2E 1.14.3 und XL2E 1.6.3 – 27.11.2026

- **Fehlerbehebung (eigentliche Ursache des Startfehlers nach Update):** Beim Start wird das Backend migriert und vorher gesichert, *bevor* das Blatt „Einstellungen“ aus dem Backend geladen ist. Der Backup-Ordner kam deshalb aus der ausgelieferten Programmmappe statt aus den Einstellungen des Kunden. Steht dort ein Pfad, den es beim Kunden nicht gibt, scheitert die Sicherung mit „Pfad nicht gefunden“, die Umstellung läuft nicht, und dem Backend fehlen neue Felder. Jetzt liest die Sicherung „Backup-Ordner“ und „Backup behalten“ direkt aus dem Backend (Zeile des Arbeitsplatzes vor gemeinsamer Zeile), das Blatt nur noch als Rückfall.
- XL2E 1.6.3: dieselben gemeinsamen Module.

## PDF2E 1.14.2 und XL2E 1.6.2 – 27.11.2026

Anlass: Bei Krug meldete PDF2E nach dem Update auf 1.14.1 beim Start „Problem mit dem Backend: Pfad nicht gefunden“, obwohl das Backend vorhanden war; danach im Blatt „Empfaenger“ „Element in dieser Auflistung nicht gefunden“.

- **Fehlerbehebung:** Vor der Umstellung des Backends auf ein neues Schema wird eine Sicherung angelegt. Ist der Backup-Ordner nicht erreichbar oder fehlt mehr als eine Ordnerebene, brach `MkDir` mit Fehler 76 („Pfad nicht gefunden“) ab. Jetzt werden fehlende Ordner mehrstufig angelegt; ist der Backup-Ordner trotzdem nicht nutzbar, sichert PDF2E vor der Umstellung in den Unterordner `Sicherung` neben dem Backend und protokolliert eine Warnung.
- **Fehlermeldungen:** Die Startmeldung nennt den Schritt, in dem der Fehler auftrat, und bei Fehler 76 den Hinweis auf einen fehlenden Ordner; die Sicherung nennt den betroffenen Ordner. Fehlt im Backend ein Feld, nennt die Meldung Feld und Tabelle statt „Element in dieser Auflistung nicht gefunden“. Eine fehlgeschlagene Tagessicherung wird jetzt angezeigt, nicht nur protokolliert.
- Beim Aktivieren eines Stammdatenblatts wird eine ausstehende Schema-Umstellung nachgeholt.
- XL2E 1.6.2: dieselben gemeinsamen Module.

## PDF2E 1.13.0 und XL2E 1.5.0 – 26.11.2026

- **Neue Funktion:** Warenempfänger-GLN auch als **Standard je Kunde**: neue Spalte „Warenempfänger-GLN“ im Blatt „Empfaenger“. Reihenfolge für BT-71: GLN aus dem Rechnungstext, dann GLN des Lieferorts im Blatt „Lieferorte“, dann der Standard des Kunden. Gilt auch, wenn die Rechnung keinen eigenen Lieferort hat (Lieferort-Name = Rechnungsempfänger). Anlass: bei Getränke Hoffmann ist noch offen, ob eine GLN für alle Filialen gilt.
- **GLN nur für Kunden, die sie verlangen:** Neuer Wert `GLN` in der Spalte „Vorgaben“ (z. B. Getränke Hoffmann). Als GLN-Kunde gilt ein Empfänger mit Vorgaben `GLN`, `REWE` oder `EDEKA` oder mit gepflegter Warenempfänger-GLN. Nur für diese Kunden legt das Programm Lieferorte im Blatt „Lieferorte“ an und meldet fehlende Warenempfänger-GLN oder Brauerei-GLN. Gastronomie und kleine Kunden brauchen keine Pflege und bekommen keine Hinweise. Die Brauerei-GLN wird immer mitgeschickt, wenn sie eingetragen ist.
- **Prüfung:** „Prüfen“ übernimmt Lieferort- und Kunden-GLN auch nachträglich.
- **Backend:** Schema-Version 4 (Spalte `WEGLN` in der Tabelle Empfaenger). Ältere Blätter bekommen fehlende Spalten vor den Verwaltungsspalten eingefügt, auch mehrere auf einmal.

## PDF2E 1.12.0 und XL2E 1.4.0 – 26.11.2026

Anlass: Getränke Hoffmann (Test-Rechnung 2604302) kann die E-Rechnung nicht automatisch verarbeiten, weil Warenempfänger-GLN und Lieferanten-GLN fehlen.

- **Neue Funktion:** Die Zeile `+ Lieferfiliale: 95233 Helmbrechts, Frankenstr. 13 *` unter dem Nettowert wird als Lieferort gelesen (bisher nur protokolliert). Name des Lieferorts = Name des Rechnungsempfängers.
- **Neue Funktion:** Blatt **Lieferorte** (Lieferort, Name, GLN, Bemerkung). Jeder Lieferort ohne GLN auf der Rechnung wird dort beim Einlesen angelegt (Schlüssel `Kundennr. / PLZ Ort, Straße`). Die GLN trägt der Anwender einmal ein; sie geht als Lieferort-GLN (BT-71, Schema 0088) in die E-Rechnung. „Prüfen“ übernimmt eine nachträglich eingetragene GLN.
- **Prüfung:** Warnung bei Lieferort ohne GLN und bei Lieferort-GLN ohne eigene GLN der Brauerei (Blatt „Brauerei“, Zeile „GLN“ → BT-29 mit Schema 0088, schon seit 1.5.0 vorhanden).
- **Backend:** Schema-Version 3 (Tabelle Lieferorte). Umstellung automatisch beim ersten Start, dabei dürfen keine anderen Plätze geöffnet sein.
- Testfall `tests/pdftotext/Rechnung_2604302.txt`.
- XL2E 1.4.0: dieselben gemeinsamen Module. Die Nummer 1.3.0 ist übersprungen (ein kurz bereitgestelltes ZIP 1.3.0 beruhte auf einem veralteten Stand und wurde zurückgezogen).

## PDF2E 1.11.7 und XL2E 1.2.3 – 25.11.2026

- **Fehlerbehebung:** Wurde nach dem Einlesen die USt-IdNr. (oder E-Mail, Konto, Kondition) im Blatt „Empfaenger“ nachgetragen, meldete „Prüfen“ weiter „REWE: USt-IdNr. fehlt“, weil die Prüfung das Blatt „Rechnung“ liest. Jetzt übernimmt „Prüfen“ solche Angaben in leere Felder des Blatts „Rechnung“. Von Hand im Blatt „Rechnung“ Eingetragenes bleibt unverändert.
- XL2E 1.2.3: dieselben gemeinsamen Module.

## PDF2E 1.11.6 – 25.11.2026

- **Fehlerbehebung:** RE 2604315 (Barverkauf, Kd. 10026): Die Position `59 Rabatt  1-  15,000  15,00-*` (negative Menge, `*` direkt am Betrag) wurde nicht übernommen; Warenwert 104,87 statt 90,00. Jetzt Position mit Menge −1.
- **Fehlerbehebung:** Bei Bruttobeträgen verteilte 1.11.4 auch eine große Differenz (hier −14,87) teilweise auf die Preise. Jetzt werden nur echte Rundungsdifferenzen verteilt (höchstens 1 Cent je Position); eine größere Differenz bleibt stehen, wird gewarnt und von der Prüfung als Fehler gemeldet.
- Testfall `tests/pdftotext/Rechnung_2604315.txt`. XL2E unverändert.

## PDF2E 1.11.5 – 25.11.2026

- **Fehlerbehebung:** RE 2604314 (Verona Birre, Italien) schreibt den Hinweis anders als RE 2604264: `** Steuerfreie Lieferung nach Italien ab Brauereihof **` und `UST - ID: IT04962160232`. Beides wurde nicht erkannt, daher „Kein MwSt-Satz“. Jetzt reichen „Steuerfreie Lieferung“ bzw. „Steuerfreie innergemeinschaftliche Lieferung“ und USt-ID mit beliebigen Leerzeichen/Bindestrichen. Kategorie K wird nur gesetzt, wenn das Land des Empfängers ein anderes EU-Land ist; sonst (z. B. Schweiz, Ausfuhr) eine klare Fehlermeldung.
- Testfall `tests/pdftotext/Rechnung_2604314.txt`. XL2E unverändert.

## PDF2E 1.11.4 – 25.11.2026

- **Änderung (Vorgabe Frank):** Bei Bruttobeträgen sollen die Beträge der E-Rechnung denen der Rechnung entsprechen. Die Rundungsdifferenz zur Nettosumme laut Rechnung (Rechnungsbetrag − enthaltene MwSt) wird jetzt centweise auf die Positionen mit dem größten Rundungsrest verteilt, deren Nettopreis passend neu berechnet. Nettosumme, MwSt und Zahlbetrag stimmen damit genau (RE 2603475: −649,16 / −123,34 / −772,50; RE 2603531: 205,38 / 39,02 / 244,40). Der Rundungsbetrag BT-114 bleibt nur als Rückfall, wenn sich ein Cent nicht verteilen lässt.
- XL2E unverändert.

## PDF2E 1.11.3 – 25.11.2026

- **Fehlerbehebung:** RE 2603531 (Barverkauf ab Rampe, Bruttobeträge, positiver Betrag): Die Summenzeile `RECHNUNGSBETRAG (incl. 43,40 Pfand) EUR 244,40` mit Klammer wurde nicht erkannt; Pfand, Nettosumme und Rechnungsbetrag fehlten.
- **Fehlerbehebung:** Eine Telefonnummer im Anschriftenblock (`0170-4383514`) wurde Teil des Empfängernamens. Sie wird jetzt übergangen und im Protokoll genannt.
- Testfall `tests/pdftotext/Rechnung_2603531.txt`. XL2E unverändert.

## PDF2E 1.11.2 – 25.11.2026

- **Fehlerbehebung:** Bei Bruttobeträgen (RE 2603475) stand der Nettopreis in Excel nur mit 2 Stellen im Blatt Positionen (11,76 statt 11,7647). Die Prüfung meldete deshalb „Menge x Preis“ bei 5 Zeilen. Der Preis wird jetzt als Double mit Zahlenformat `#,##0.0000` geschrieben. XL2E unverändert (nur `modParserBSI` und `modProdukt` geändert).

## PDF2E 1.11.1 und XL2E 1.2.2 – 25.11.2026

- **Fehlerbehebung:** Nach dem Import neuer Module in eine geöffnete ältere Mappe (ohne Neustart) brach „PDF einlesen“ mit „Element in dieser Auflistung nicht gefunden“ ab (DAO-Fehler 3265). Die Migration des Backends auf Schema-Version 2 (Spalte ZRNummer) läuft nur beim Öffnen der Mappe; beim Einlesen fehlte die Spalte. Jetzt werden Schema-Version und neue Einstellungen auch vor jedem Laden der Stammdaten geprüft und bei Bedarf nachgeholt.

## PDF2E 1.11.0 und XL2E 1.2.1 – 25.11.2026

- **Neue Funktion:** Minus-Rechnung mit Rückware und Bruttobeträgen (RE 2603475, J & J Festbedarf): Summenblock `MINUS-RECHNUNGSBETRAG incl. … Pfand) EUR …` und `ENTHALTENE MWSt. … (aus …)` werden gelesen. Bisher brach die Prüfung mit 26 Fehlern ab (kein MwSt-Satz, Menge × Preis bei jeder Rückware-Zeile, Pfand/Netto/Rechnungsbetrag fehlten).
  - Rückware (negativer Betrag) bekommt eine negative Menge.
  - Bruttobeträge: Preise auf 4 Stellen netto umgerechnet, Betrag = Menge × Nettopreis; Rundungsdifferenz als Rundungsbetrag BT-114 (neues Feld `f_Rundung`, wird in älteren Mappen angehängt), Zahlbetrag BT-115 = Rechnungsbetrag laut PDF.
  - Prüfung bei Bruttobeträgen: Warenwert und Pfand brutto, Netto und MwSt mit Toleranz 1 Cent je Position.
  - Zeilen unter „Leergutrückgabe:“ im Positionsteil erscheinen nicht mehr als „Nicht übernommen“.
- **Fehlerbehebung:** Der Rechnungsbetrag im Verarbeitungsprotokoll (Backend) wurde mit `Val()` gelesen und verlor bei deutschen Ländereinstellungen vermutlich die Nachkommastellen. Jetzt Zahlbetrag als Currency, ebenso `{Betrag}` in der E-Mail.
- Testfall `tests/pdftotext/Rechnung_2603475.txt`. XL2E 1.2.1: dieselben gemeinsamen Module.

## PDF2E 1.10.0 und XL2E 1.2.0 – 25.11.2026

- **Neue Funktion:** Vorgaben der G5-Zentralregulierung (SGH Service GmbH, Merkblatt 11/2026 und E-Rechnung-Guideline EN 16931 V1.1, gültig ab 01.12.2026). Gilt nur für Empfänger mit `G5` in der Spalte „Vorgaben“ (von Hand eintragen), REWE, EDEKA und alle anderen Empfänger bleiben unverändert.
  - ZR-Nummer des Händlers (7 Ziffern, beginnt mit 27) aus der neuen Spalte „ZR-Nummer“ im Blatt „Empfaenger“ als Käuferreferenz BT-10 (`ram:BuyerReference`).
  - G5-Lieferantennummer der Brauerei (7 Ziffern, 27…0) aus der neuen Einstellung „G5 Lieferantennummer“ als Verkäuferkennung BT-29 ohne Schema (`ram:SellerTradeParty/ram:ID`), zusätzlich zur GLN.
  - E-Mail-Entwurf an die zentrale Adresse aus der Einstellung „G5 E-Mail“ (Vorgabe `g5.e-invoice@documents.sgh-net.de`).
  - Prüfung: beide Nummern Pflicht und im richtigen Aufbau.
- **Backend:** Schema-Version 2 (Spalte `ZRNummer` in der Tabelle Empfaenger). Die Umstellung läuft beim ersten Start der neuen Version automatisch, mit Sicherung vorher; dabei dürfen keine anderen Plätze PDF2E geöffnet haben. Ältere Mappen bekommen die Spalte vor den Verwaltungsspalten eingefügt; die Übernahme aus einer älteren Mappe liest nur deren Datenspalten.
- XL2E 1.2.0: dieselben gemeinsamen Module.

## PDF2E 1.9.1 – 23.11.2026

- **Fehlerbehebung:** Positionen ohne Angabe in der Spalte Hl./Fl. und mit `*` am Zeilenende (RE 2604307: `136 EURO-Palette  29  12,000  348,00 *`) wurden nicht übernommen; Netto fehlte um 348,00. Der Ort „Hamburg (Deutschland)“ wird ohne Zusatz übernommen.
- Testfall `tests/pdftotext/Rechnung_2604307.txt`. XL2E unverändert (nur `modParserBSI` und `modProdukt` von PDF2E geändert).

## PDF2E 1.9.0 und XL2E 1.1.7 – 23.11.2026

- **Neue Funktion:** Steuerfreie innergemeinschaftliche Lieferung (RE 2604264, Empfänger in Italien): Hinweistext erkannt, USt-Kategorie K mit 0 %, Befreiungsgrund VATEX-EU-IC (BT-120/121), USt-IdNr. des Empfängers aus der Zeile „USt-ID:“, Lieferort/Lieferland aus der Empfängeranschrift, wenn kein Lieferort angegeben ist. Prüfung: USt-IdNr. Pflicht, Land ungleich DE, Lieferland vorhanden.
- **Neue Funktion:** Anschriften mit Länderkennzeichen vor der PLZ (`I- 39012 Meran`), weitere Ländercodes im Smart-Tools-Adapter.
- **Fehlerbehebung:** WARENWERT ohne Betrag (reine Leergutrückgabe) wird als 0 gelesen. Ohne MwSt-Zeile und ohne Steuerbefreiung gibt es eine klare Meldung statt „USt-Satz fehlt“ je Zeile.
- Testfall `tests/pdftotext/Rechnung_2604264.txt`.

## PDF2E 1.8.3 und XL2E 1.1.6 – 23.11.2026

- **Fehlerbehebung:** Kompilierfehler in `modHilfen`: Die Konstante `UST_PRAEFIXE` stand zwischen den Prozeduren statt im Deklarationsteil (von Frank gemeldet und lokal korrigiert).
- **Neu:** `tests/vba_struktur_test.py` prüft alle VBA-Dateien darauf, dass Const/Dim/Declare/Type/Enum auf Modulebene vor der ersten Prozedur stehen.

## PDF2E 1.8.2 und XL2E 1.1.5 – 23.11.2026

- **Fehlerbehebung:** Beim Kunden stand im Blatt „Empfaenger“ der Kundenname in der Spalte USt-IdNr. Beim Einlesen wird das jetzt erkannt, das Feld geleert und im Protokoll gemeldet; andere ungültige USt-IdNr. werden gemeldet. Neue Empfänger bekommen nur eine gültige USt-IdNr.
- **Neu:** Prüfung der Feldnamen im Blatt „Rechnung“ vor dem Einlesen (fehlende Namen, zwei Namen auf derselben Zelle) mit klarer Meldung. Die Ursache beim Kunden ist noch nicht bestätigt; ein falsch verknüpfter Name `f_KUstId` würde genau dieses Bild ergeben.

## PDF2E 1.8.1 und XL2E 1.1.4 – 23.11.2026

- **Fehlerbehebung:** USt-IdNr. ohne Länderkennzeichen fiel erst im Smart-Tools-Validierungsbericht auf (BR-CO-09, RE 2604306). Jetzt wird die USt-IdNr. von Brauerei und Rechnungsempfänger bereinigt (Leerzeichen, Punkte, Bindestriche, Schrägstriche, Großbuchstaben) und beim Prüfen auf Länderkennzeichen und Form geprüft, mit Hinweis auf Blatt und Kundennummer. Bei der Eingabe im Blatt „Empfaenger“ wird sie sofort bereinigt und geprüft.

## PDF2E 1.8.0 und XL2E 1.1.3 – 23.11.2026

- **Neue Funktion:** Skonto- bzw. Nachlasszeile zwischen WARENWERT und NETTOWERT (z. B. `Skonto  Gesamtes Vergütung  299,75 EU  3,00  8,99-`) wird als Nachlass übernommen und in der E-Rechnung als Abschlag auf Belegebene (BG-20) übergeben. Der Warenwert-Abgleich nutzt den NETTOWERT. Auslöser: RE 2604304 (Prüffehler Netto 333,95 statt 324,96).
- **Neue Funktion:** SEPA-Lastschrift aus dem Rechnungstext: Mandatsreferenz, Gläubiger-ID und Einzugsdatum werden gelesen (neue Felder im Blatt „Rechnung“, in älteren Mappen automatisch angelegt). E-Rechnung mit Zahlungsart 59, BT-89, BT-90, Einzugsdatum als BT-9 und Einzugshinweis als BT-20; ebenso im Stub und in der E-Mail.
- Testfall `tests/pdftotext/Rechnung_2604304.txt`.
- XL2E 1.1.3: nur die gemeinsamen Module aktualisiert, keine Änderung im Ablauf.

## PDF2E 1.7.2 und XL2E 1.1.2 – 19.11.2026

- **Fehlerbehebung:** Das Blatt „Versionshistorie“ wird beim Start aus dem Programm nachgeführt (Funktion `Versionen` in `modProdukt`). Bisher befüllte es nur die Vorlage, deshalb fehlten in bestehenden Mappen die Versionen ab 1.5.0. Das Datum steht jetzt als echtes Datum statt als Text.

## PDF2E 1.7.1 und XL2E 1.1.1 – 19.11.2026

- **Fehlerbehebung:** Änderungen an vorhandenen Zeilen der Datenblätter werden über das Recordset gespeichert. Vorher lehnte Access Änderungen im Blatt Einstellungen ab („Sie müssen einen Wert in das Feld 'Einstellungen.Arbeitsplatz' eingeben“).
- **Fehlerbehebung:** Die nicht mehr genutzten Einstellungen Entwickler, Firma und Kontakt werden beim Start aus dem Backend entfernt.

## PDF2E 1.7.0 und XL2E 1.1.0 – 19.11.2026

Mehrplatzbetrieb (gemeinsame Module, in XL2E noch nicht getestet). Anleitung: Abschnitt „Mehrplatz- und Einzelplatzbetrieb“.

- **Neue Funktion:** Backend `.accdb` (DAO, späte Bindung) für Einstellungen, Mailvorlage, Brauerei, Bankkonten, Zahlungskonditionen, Empfänger, Pfandartikel und das Verarbeitungsprotokoll. Wird beim ersten Start angelegt und aus den Blättern vorbelegt; Tabelle Systeminfo mit Schema-Version, Migration mit vorheriger Sicherung.
- **Neue Funktion:** Stammdatenblätter laden beim Aktivieren und vor jedem Einlesen frisch; Änderungen werden sofort pro Zeile gespeichert, Konfliktprüfung über Änderungszähler; Datensatz löschen über das Kontextmenü.
- **Neue Funktion:** Rückfrage beim Einlesen einer bereits erzeugten Rechnung und vor dem Überschreiben, jeweils mit wer und wann.
- **Neue Funktion:** Tägliche Sicherung des Backends (Einstellungen „Backup-Ordner“, „Backup behalten“); Makro `StammdatenAusMappeUebernehmen`.
- **Neue Funktion:** Starter-Mappe (`src/starter`): Versionsprüfung aus der geschlossenen Mappe (Start!Z1), Kopie neuer Versionen, platzbezogene Werte ins neue Blatt „Arbeitsplatz“.
- **Neue Funktion:** Einstellungen je Arbeitsplatz: Spalte „Arbeitsplatz“ (Computername) im Blatt Einstellungen, leer = alle Plätze. Der Computername steht im Info-Fenster.
- **Geändert:** Entwickler, Firma und Kontakt im Info-Fenster sind fest im Programm (Einstellungen „Entwickler“, „Firma“, „Kontakt“ entfallen). „Lizenziert für“ kommt aus den Stammdaten (Brauerei, Name) im Backend, die beim Start vor dem Splash geladen werden.
- Ohne Eintrag „Backend-Pfad“ verhält sich das Programm wie 1.6.0.

## XL2E 1.0.0 – 17.11.2026

Erstversion für Brauereien, deren BSI-Software Rechnungen als Excel-Datei ausgibt. Anleitung: [ANLEITUNG_XL2E.md](ANLEITUNG_XL2E.md).

- Liest das Blatt `PA400_00`: Kopf, Anschrift, Lieferschein, Lieferort, Positionen, Leergutkonto und Summen zum Abgleich.
- Fassbier wird je Hektoliter übergeben (Einheit HLT). Pfand getrennt nach Lieferung und Rücknahme.
- Erzeugt das PDF selbst aus einer Kopie des Rechnungsblatts, mit Briefkopf aus den Stammdaten (Kopfzeile: Absender und Logo; Fußzeile: Register, Steuer, Bank).
- ZUGFeRD EN16931 mit Smart Tools, E-Mail-Entwurf, Prüfung und Info-Fenster aus dem gemeinsamen Kern mit PDF2E.

## PDF2E 1.6.0 – 17.11.2026

- **Umbau:** PDF2E und XL2E nutzen dieselben gemeinsamen Module. Im Repository hat jede Mappe ihren vollständigen Ordner (`src/pdf2e`, `src/xl2e`), die gemeinsamen Module sind identische Kopien (Liste `src/gemeinsam.txt`, Abgleich mit `tools/abgleich.py`). Produktspezifisch ist nur `modProdukt` mit Name, Version und Datenquelle. `modPDF2E` heißt jetzt `modAnwendung`, `PDF2E_Start` ruft `AnwendungStart` auf. Update-Schritte in der Anleitung.
- **Neue Funktion:** Einstellung „Sammelkundennummern“. Bei diesen Kundennummern legt das Programm je Kunde einen eigenen Empfänger an (Schlüssel Kundennr. / Name / PLZ).
- **Neue Funktion:** Die Prüfung erkennt Platzhalter in den Stammdaten (z. B. `DE123456789`, BIC `TESTDEFFXXX`). Mit Smart Tools ist das ein Fehler, im Testmodus eine Warnung.
- **Geändert:** E-Mail an REWE mit neutralem Text ohne Rechnungsdaten (neue Zeile „Text REWE“ im Blatt Mailvorlage, sonst eingebauter Standard). Kein Hinweisfenster mehr.
- **Neue Funktion:** Absender der E-Mail wählbar (Feld „Absenderkonto“ im Blatt Mailvorlage, Auswahl aus den Outlook-Konten). Ein gemeinsames Postfach wie rechnung@firma.de geht auch ohne eigenes Konto (Versand im Namen des Postfachs, Recht „Senden als“ nötig).
- **Pfand mit Differenz 0:** Sind Lieferung und Rückgabe eines Leerguts gleich (z. B. 5 geliefert, 5 zurück), steht im PDF kein Pfandbetrag. Bisher fiel die Zeile weg. Jetzt entstehen zwei Positionen, +5 und −5 zum Pfandsatz, wie EDEKA und REWE es verlangen.
- **Neues Blatt „Pfandartikel“** (Leergut-Nr., Bezeichnung, GTIN): Pfandartikel werden beim Einlesen automatisch angelegt, der Anwender trägt nur die GTIN ein. Sie geht als BT-157 (Schema 0160) in die E-Rechnung; die Prüfung kontrolliert die Prüfziffer.
- **EDEKA-Vorgaben:** Spalte „Vorgaben“ = `EDEKA` (automatisch, wenn der Empfängername „EDEKA“ enthält). Dann sind getrenntes Pfand und eine GTIN für jeden Pfandartikel Pflicht.
- Beim Öffnen ist immer das Blatt „Start“ aktiv, nicht das zuletzt bearbeitete.
- Quellen im VbaSync-Format: UserForm als `frmInfo.frm` + `.frx`, Dokumentmodule als `.doccls`.
- Beschriftungen „laut PDF“ heißen in der Prüfung jetzt „laut Rechnung“.

## PDF2E 1.5.0 – 04.11.2026

- **Neue Funktion: echte E-Rechnung mit Smart Tools.** Mit der Einstellung „E-Rechnung-Adapter“ = `SMARTTOOLS` erzeugt PDF2E eine ZUGFeRD-Rechnung im Profil EN16931. Die Bibliothek bettet `factur-x.xml` in eine Kopie der BSI-PDF ein und wandelt sie in PDF/A-3. Vor dem Speichern prüft die Bibliothek die Rechnung (`Validate`). Bei Regelverletzungen entsteht keine Datei, die Meldungen stehen im Protokoll und im Prüfbericht.
- Übergeben werden unter anderem: GLN von Rechnungsempfänger und Lieferort mit Schema 0088, USt-IdNr. des Empfängers, Lieferschein, Lieferdatum, Bankverbindung, Zahlungsbedingung und Fälligkeit. Aktionen gehen als Abschlag auf Belegebene in die Rechnung. Pfandpositionen sind als Pfand gekennzeichnet (DEPOSIT_SYSTEM / RETURNABLE).
- **Neue Funktion:** Leergut wird in Lieferung (positive Menge) und Rücknahme (negative Menge) aufgeteilt, statt nur die Differenz zu übernehmen. REWE verlangt das. Einstellung „Pfand aufteilen“ (Standard Ja).
- **Neue Funktion:** REWE-Vorgaben je Empfänger (Blatt „Empfaenger“, neue Spalte „Vorgaben“). Ein REWE-Empfänger mit RE-GLN wird beim Einlesen erkannt und markiert. Dann gilt: Hinweis auf Entgeltminderungen (Code AAK) in der Rechnung; RE-GLN, Lieferort-GLN und USt-IdNr. sind Pflicht; beim E-Mail-Entwurf erscheint ein Hinweis, wenn der Text Betrag, Fälligkeit oder Zahlungsbedingung enthält.
- Die Prüfung kontrolliert GLN auf 13 Ziffern und Prüfziffer.
- Neue optionale Einträge: Brauerei „GLN“; Einstellungen „Pfand aufteilen“, „Pfandart“, „Prüfbericht anzeigen“, „REWE Hinweis AAK“. Fehlen sie, gelten die Standardwerte.

## 1.4.0 – 26.10.2026

- **Neue Funktion:** Schaltfläche „E-Mail erstellen“ (vor „Info“). Outlook öffnet einen Entwurf an die E-Mail-Adresse des Empfängers, mit der E-Rechnung als Anhang. Die Mail wird nicht automatisch gesendet.
- Betreff, Text, CC, BCC, Signatur und Absenderkonto stehen im neuen Blatt „Mailvorlage“ mit Platzhaltern wie `{Rechnungsnummer}` oder `{Betrag}`. Fehlt das Blatt, legt das Programm es mit einer Standardvorlage an.
- Im Testmodus (Adapter STUB) beginnt der Betreff mit „TEST - keine gültige E-Rechnung“.
- Voraussetzung: klassisches Outlook für Windows.

## 1.3.0 – 26.10.2026

- **Neue Funktion:** Das Firmenlogo steht im Info-Fenster standardmäßig links, bündig mit dem Anwendungslogo. Mit der Einstellung „Firmenlogo-Position“ = RECHTS steht es wie bisher rechts.
- Anwendungslogo `assets/pdf2e_logo.jpg` durch Franks Entwurf ersetzt.

## 1.2.0 – 26.10.2026

- **Neue Funktion:** Ein Rechnungsempfänger, der noch nicht im Blatt „Empfaenger“ steht, wird beim Einlesen automatisch angelegt (Kundennr., Name, E-Mail, USt-IdNr.). Konto und Kondition bleiben leer, dann gilt der Standard-Eintrag. Nur Abweichungen trägt der Anwender ein.
- **Fehlerbehebung:** Die Korrektur aus 1.0.1 beruhte auf einer Simulation. In der echten Ausgabe von pdftotext unter Windows steht der Teil mit dem Pfandbetrag *vor* der Artikelzeile (RE 2603587: Pfand fehlte erneut). Beide Teile werden jetzt spaltengenau übereinandergelegt; das funktioniert in beiden Reihenfolgen. Eine Teilzeile, die keinem Artikel zugeordnet werden kann, erscheint als Warnung im Protokoll.
- Test: echte Windows-Ausgabe `tests/pdftotext/Rechnung_2603587_windows.txt` ersetzt die Simulation.

## 1.1.0 – 26.10.2026

- **Neue Funktion:** Das Info-Fenster zeigt zwei Logos. Oben steht das Logo der Anwendung (Einstellung „Anwendungslogo“), unten rechts neben den Entwicklerangaben das Firmenlogo (Einstellung „Firmenlogo“).
- Der bisherige Schlüssel „Logo-Datei“ gilt weiter als Firmenlogo, wenn „Firmenlogo“ fehlt.
- Neu: Anwendungslogo `assets/pdf2e_logo.jpg` (Entwurf).

## 1.0.3 – 26.10.2026

- **Fehlerbehebung:** Kann das Info-Fenster die Logo-Datei nicht laden, steht der Grund jetzt im Protokoll. Bisher blieb die Fläche ohne Hinweis leer. Anlass: Eine WebP-Datei mit der Endung .gif wurde nicht angezeigt.

## 1.0.2 – 26.10.2026

- **Fehlerbehebung:** Die Schaltflächen wurden in neueren Excel-Versionen teils als „Das Bild kann nicht angezeigt werden“ dargestellt. Sie sind jetzt abgerundete Formen statt Formularsteuerelemente. `PDF2E_Einrichten` ersetzt die alten Schaltflächen.
- **Fehlerbehebung:** Im Blatt „Start“ stand fest „Version 1.0.0“. Die Zeile wird jetzt beim Öffnen und bei `PDF2E_Einrichten` aus der Programmversion nachgeführt.
- Vorlage: Firma („office & database development“) und Kontakt im Blatt „Einstellungen“ vorbelegt.

## 1.0.1 – 26.10.2026

- **Fehlerbehebung:** pdftotext unter Windows (Xpdf) bricht Leergutzeilen teilweise in zwei Zeilen um. Dadurch fehlte der Pfandbetrag, z. B. −49,60 bei RE 2603587. Der Parser fügt solche Zeilen jetzt zusammen.
- Neue Einstellung „Textdatei behalten“: Die pdftotext-Ausgabe bleibt zur Fehlersuche erhalten.
- Neu: `modEntwicklung` mit `PDF2E_Exportieren` für die Pflege des Quellcodes in Git.

## 1.0.0 – 26.10.2026

- **Erstversion**
- BSI-Rechnung (PDF) einlesen mit `modParserBSI`, Variante je Kunde als Parameter.
- Prüfung: Pflichtangaben, Menge × Preis, Summenabgleich mit dem PDF.
- Stammdaten mit Standard-Einträgen für Bankkonten und Zahlungskonditionen.
- Stub-Adapter statt Smart Tools, bis die Bibliothek vorliegt.
- Splash- und Info-Fenster, Schaltflächen per `PDF2E_Einrichten`.
