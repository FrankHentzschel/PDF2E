# PDF2E – Installationsanleitung neue Kunden

Stand 05.12.2026, geprüft gegen PDF2E 1.27.0 und Starter 1.1.0. Für Entwickler (Einrichtung beim Kunden), nicht für Anwender. Veröffentlichte Fassung mit Checkliste zum Abhaken: https://claude.ai/artifact/UATmruS5CktcMWcj26Dbny

## Überblick und Ordnerstruktur

Die Struktur funktioniert mit dem heutigen Code. Pfade im Starter dürfen ab Starter 1.1.0 **absolut** (`C:\...`, `\\SERVER\...`) oder **relativ zum Ordner der Starter-Mappe** sein (`Programm`, `Daten\PDF2E_Daten.accdb`, `.`, `..\Update`). Starter 1.0.0 kennt nur absolute Pfade. Im Netz immer den UNC-Pfad (`\\SERVER\PDF2E\...`) verwenden, keinen Laufwerksbuchstaben, weil die Zuordnung je Benutzer abweichen kann.

**Mehrplatz (z. B. Saalfeld, 2 Plätze)**

```
\\SERVER\PDF2E\
    Programm\        PDF2E.xlsm (Mastermappe, hier legst du Updates ab), logo\
    Daten\           PDF2E_Daten.accdb (Backend, legt PDF2E beim ersten Start an)
    Sicherung\       Tagessicherungen des Backends (Einstellung Backup-Ordner)

C:\PDF2E\  (auf jedem Platz)
    Start_PDF2E.xlsm  Starter, Desktop-Verknüpfung zeigt hierauf
    PDF2E.xlsm        lokale Kopie, legt der Starter an und aktualisiert sie
    PDF2E_alt.xlsm    Vorversion, legt der Starter beim Update an
    xpdf\pdftotext.exe
```

**Einzelplatz:** derselbe Aufbau, nur liegen `Programm`, `Daten` und `Sicherung` unter `C:\PDF2E\` statt im Netz. Der Starter kopiert dann von `C:\PDF2E\Programm` nach `C:\PDF2E`. Das ist eine doppelte Datei, hat aber zwei Vorteile: Updates laufen genau wie beim Mehrplatz, und der Starter hält die Vorversion als `PDF2E_alt.xlsm` bereit.

**So greifen die Teile ineinander**

| Teil | Wo | Wer setzt es | Gilt für |
| --- | --- | --- | --- |
| Starter-Einstellungen (Produkt, Update-Ordner, Programmordner lokal) | Blatt „Starter“ in `Start_PDF2E.xlsm` | Entwickler, einmal je Platz | diesen Platz |
| Backend-Pfad, pdftotext-Pfad | Starter Bereich 2, wird bei jedem Start ins Blatt „Arbeitsplatz“ der lokalen Mappe geschrieben | Entwickler, einmal je Platz | diesen Platz, Vorrang vor allem anderen |
| Einstellungen, Mailvorlage, Brauerei, Bankkonten, Zahlungskonditionen, Empfänger, Pfandartikel, Lieferorte, Verarbeitungsprotokoll | Backend `PDF2E_Daten.accdb` | beim ersten Start aus der Mappe, danach Anwender | alle Plätze (Einstellung je Platz über Spalte „Arbeitsplatz“ = Computername) |
| Smart-Tools-Lizenz | `%APPDATA%\SmartTools\Excel E-Rechnung VBA` | Entwickler | diesen Windows-Benutzer |

Eine eigene „Kennung der Brauerei“ gibt es im Code nicht. Die Brauerei ergibt sich aus dem Blatt „Brauerei“ im Backend (Name erscheint als „Lizenziert für“ im Splash) und aus den Einstellungen „Layout“ und „Layout-Variante“. Für Saalfeld reicht `BSI` / `STANDARD`, das Layout Flaschen/Liter erkennt PDF2E selbst (seit 1.18.0).

## Voraussetzungen je Arbeitsplatz

Vorher klären: Office-Bitness (Datei > Konto > Info zu Excel) und ob Office Click-to-Run (Microsoft 365) oder MSI ist.

| Baustein | Pflicht | Hinweis |
| --- | --- | --- |
| Excel (Desktop, Windows) | ja | Bitness notieren, sie bestimmt die ACE-Version |
| Smart Tools „XL-E-Rechnung VBA“ + Lizenzdatei | ja | Lizenzdatei nach `%APPDATA%\SmartTools\Excel E-Rechnung VBA` **des Windows-Benutzers**, der PDF2E bedient. Mehrere Windows-Benutzer an einem PC = Lizenzdatei je Benutzer. Ohne installierte Bibliothek fehlt der VBA-Verweis und die Mappe kompiliert nicht. |
| Access-Datenbank-Engine (ACE, `DAO.DBEngine.120`) | ja, auch beim Einzelplatz mit Backend | Access selbst muss nicht installiert sein. Bei Microsoft 365 (Click-to-Run) ohne Access: Microsoft 365 Access Runtime in derselben Bitness (https://support.microsoft.com/de-de/office/185c5a32-8ba9-491e-ac76-91cbe3ea09c9); laut Microsoft nicht kompatibel mit MSI-Office. Bei MSI-Office: Access Database Engine 2016 Redistributable in der Bitness von Office. Fehlt ACE, meldet PDF2E beim Start „DAO.DBEngine.120 nicht verfügbar“. |
| pdftotext (Xpdf command line tools, 64-Bit) | ja | nach `C:\PDF2E\xpdf\pdftotext.exe`, auf jedem Platz derselbe Pfad, dann reicht ein Eintrag in den Einstellungen |
| Outlook (klassisch) | nur für „E-Mail erstellen“ | das neue Outlook unterstützt kein VBA/COM |
| MSCOMCTL.OCX | nein | nur für das Ablagefeld (PDF hineinziehen); ohne es fehlt nur dieses Feld |

Unsicher: Ob ACE bei einem Microsoft-365-Paket, das Access bereits enthält, ohne Runtime für Excel-VBA verfügbar ist, hängt von der Installation ab. Nach der Installation den ersten Start abwarten: Kommt keine ACE-Meldung, passt es.

## Installation Mehrplatz Schritt für Schritt

Erst alles vorbereiten, dann **einen** Platz zuerst starten (er legt das Backend an), erst danach den zweiten.

### A. Vorbereitung im Büro

1. **Mastermappe bauen** aus der aktuellen Version: `PDF2E.xlsx` als `PDF2E.xlsm` speichern, mit VbaSync „Alle importieren“ aus `vba\`, Verweis „SmartTools E-Rechnung-Bibliothek“ setzen, kompilieren, Alt+F8 > `PDF2E_Einrichten`, speichern.
2. **Mastermappe aus der ZIP-Mappe bauen, nicht aus deiner Arbeitsmappe.** Ab PDF2E 1.27.0 ist `PDF2E.xlsx` kundenneutral (Brauerei ohne Werte, keine Bankkonten, keine Empfänger). Beim ersten Start übernimmt PDF2E den Inhalt der Blätter ins neue Backend; eine Mappe mit Daten eines anderen Kunden würde diese mitnehmen. Kundendaten kannst du vorab eintragen oder beim ersten Start.
3. **Einstellungen der Mastermappe vorbelegen** (sie wandern beim ersten Start ins Backend): `pdftotext-Pfad` = `C:\PDF2E\xpdf\pdftotext.exe`, `Layout` = `BSI`, `Layout-Variante` = `STANDARD`, `E-Rechnung-Adapter` = `SMARTTOOLS`, `Backup-Ordner` = `\\SERVER\PDF2E\Sicherung`, `Anwendungslogo`/`Firmenlogo` = `\\SERVER\PDF2E\Programm\logo\...` (BMP/JPG, kein PNG). Eingangs- und Ausgabeordner erst vor Ort.
4. **Alternative zu 2 und 3:** Backend im Büro mit Kundendaten fertig machen (Einzelplatz-Test mit eigenem Backend-Pfad) und die `.accdb` mitbringen. Vorher in Access die Tabelle Verarbeitung leeren (sonst fragt PDF2E bei gleichen Rechnungsnummern „bereits erzeugt“) und Einstellungszeilen mit dem eigenen Computernamen entfernen.
5. **Starter-Vorlage bauen** (einmalig, für alle Kunden wiederverwendbar): `starter\Start_PDF2E.xlsx` als `Start_PDF2E.xlsm` speichern, `modStarter.bas` und Code von `DieseArbeitsmappe.doccls` importieren, kompilieren, Alt+F8 > `StarterEinrichten`.
6. Mitnehmen: Mastermappe, Starter-Vorlage, `logo\` (inkl. `pdf2e.ico`), `pdftotext.exe`, Smart-Tools-Setup und Lizenzdatei(en), ACE-/Runtime-Installer in passender Bitness.

### B. Netzwerkordner (einmal, auf dem Server)

1. `\\SERVER\PDF2E\` mit `Programm`, `Daten`, `Sicherung` anlegen.
2. **Rechte:** `Daten` und `Sicherung` = **Ändern** für alle PDF2E-Benutzer (Access legt die Sperrdatei `.laccdb` an, ohne Schreibrecht kein Mehrplatzbetrieb). `Programm` = Lesen für Benutzer, Ändern für den Entwickler.
3. Mastermappe nach `Programm\PDF2E.xlsm`, Logos nach `Programm\logo\`.
4. **Mark of the Web entfernen** auf allen kopierten Dateien (nach jeder TeamViewer-Kopie): PowerShell `Get-ChildItem \\SERVER\PDF2E -Recurse | Unblock-File` oder Eigenschaften > „Zulassen“. Der Starter kopiert die Datei samt Kennzeichen auf den Platz.
5. Backend nur über LAN, nicht über WLAN oder VPN.

### C. Je Arbeitsplatz

1. Mit dem Windows-Benutzer anmelden, der später arbeitet (wegen `%APPDATA%`).
2. **Smart Tools installieren**, Lizenzdatei nach `%APPDATA%\SmartTools\Excel E-Rechnung VBA` kopieren.
3. **ACE bzw. Access Runtime** in der Bitness von Office installieren.
4. `C:\PDF2E\` anlegen, `pdftotext.exe` nach `C:\PDF2E\xpdf\`, `Start_PDF2E.xlsm` nach `C:\PDF2E\`, beides mit Unblock-File freigeben.
5. **Vertrauenswürdiger Speicherort:** Excel > Optionen > Trust Center > Einstellungen > Vertrauenswürdige Speicherorte > `C:\PDF2E\` (Unterordner einschließen). Laut Microsoft öffnen Dateien an einem vertrauenswürdigen Speicherort mit Makros, auch mit Mark of the Web (https://learn.microsoft.com/en-us/microsoft-365-apps/security/internet-macros-blocked). Den Netzwerkordner nicht eintragen, das Programm läuft lokal.
6. **Starter einstellen:** `Start_PDF2E.xlsm` mit gedrückter Umschalttaste öffnen, Blatt „Starter“, speichern:

   | Eintrag | Wert Mehrplatz |
   | --- | --- |
   | Produkt | `PDF2E` |
   | Update-Ordner | `\\SERVER\PDF2E\Programm` |
   | Programmordner lokal | `C:\PDF2E` |
   | Backend-Pfad | `\\SERVER\PDF2E\Daten\PDF2E_Daten.accdb` (vollständiger Dateiname, nicht nur Ordner) |
   | pdftotext-Pfad | leer, wenn er in den Einstellungen steht; sonst `C:\PDF2E\xpdf\pdftotext.exe` oder relativ `xpdf\pdftotext.exe` |

7. Desktop-Verknüpfung auf `C:\PDF2E\Start_PDF2E.xlsm`, Symbol `pdf2e.ico`.

### D. Erster Aufruf (nur am ersten Platz, zweiter Platz geschlossen)

1. Verknüpfung starten. Der Starter kopiert `PDF2E.xlsm` nach `C:\PDF2E`, schreibt den Backend-Pfad ins Blatt „Arbeitsplatz“ und startet PDF2E.
2. Meldung „Das Backend wurde neu angelegt“ muss kommen (bei mitgebrachter `.accdb` nicht). Bei ACE- oder Pfadmeldung: Stolpersteine.
3. Splash prüfen: „Lizenziert für“ zeigt den Brauerei-Namen. Info-Fenster: Computername notieren.
4. **Pflichtvorgaben** prüfen oder eintragen (gelten danach für alle Plätze):
   - Brauerei: Name, Straße, PLZ, Ort, Land, USt-IdNr, Steuernummer, Registernummer, Geschäftsführer, Kontakt Name, Telefon, E-Mail, ggf. GLN
   - Bankkonten: mindestens eins mit Standard `x`
   - Zahlungskonditionen: Standard `x` passend zur Rechnung
   - Einstellungen: Eingangsordner (wo BSI die PDFs ablegt), Ausgabeordner, Adapter `SMARTTOOLS`, Backup-Ordner, ggf. G5 Lieferantennummer
   - Mailvorlage: Absenderkonto, Texte
5. Probelauf mit einer echten Kundenrechnung: einlesen, Prüfen, E-Rechnung erzeugen, Ergebnis mit MustangCaller/veraPDF prüfen.
6. Danach zweiten Platz starten: Er findet das Backend und lädt alles. Weicht ein Wert je Platz ab (z. B. Eingangsordner), im Blatt Einstellungen eine zweite Zeile mit dem Computernamen in Spalte „Arbeitsplatz“.

## Unterschiede Einzelplatz

Ablauf wie oben, Abschnitt B entfällt, alles liegt unter `C:\PDF2E\`. Das Backend bleibt auch beim Einzelplatz empfohlen: Mit leerem Backend-Pfad stehen alle Stammdaten in der Programmmappe und gehen beim nächsten Update (Austausch der Mappe) verloren.

| Punkt | Mehrplatz | Einzelplatz |
| --- | --- | --- |
| Ordner | `\\SERVER\PDF2E\Programm`, `Daten`, `Sicherung` + lokal `C:\PDF2E` | `C:\PDF2E\Programm`, `C:\PDF2E\Daten`, `C:\PDF2E\Sicherung` + `C:\PDF2E` |
| Update-Ordner | `\\SERVER\PDF2E\Programm` | `C:\PDF2E\Programm` |
| Programmordner lokal | `C:\PDF2E` | `C:\PDF2E` |
| Backend-Pfad | `\\SERVER\PDF2E\Daten\PDF2E_Daten.accdb` | `C:\PDF2E\Daten\PDF2E_Daten.accdb` |
| Starter relativ (ab 1.1.0) | nur lokale Teile relativ, z. B. Programmordner lokal `.` | Update-Ordner `Programm`, Programmordner lokal `.`, Backend-Pfad `Daten\PDF2E_Daten.accdb`: dieselbe Starter-Datei passt für jeden Einzelplatz-Kunden, egal in welchem Ordner |
| Rechte | Ändern auf Daten/Sicherung für alle Benutzer | Schreibrecht in `C:\PDF2E` (nicht unter `C:\Programme` ablegen) |
| ACE | nötig | nötig (wegen Backend) |
| Backup-Ordner | `\\SERVER\PDF2E\Sicherung` | besser anderes Laufwerk, NAS oder synchronisierter Ordner |
| Update | neue `PDF2E.xlsm` nach `\\SERVER\PDF2E\Programm` | neue `PDF2E.xlsm` nach `C:\PDF2E\Programm` |

Variante ohne doppelte Datei: Update-Ordner leer, Programmordner lokal = `C:\PDF2E\Programm`. Funktioniert auch, dann gibt es aber kein `PDF2E_alt.xlsm` und das Update muss bei geschlossener Mappe erfolgen.

Später von Einzelplatz auf Mehrplatz: `Programm`, `Daten`, `Sicherung` ins Netz verschieben, im Starter Update-Ordner und Backend-Pfad umstellen, Backup-Ordner im Blatt Einstellungen anpassen. Die Daten bleiben erhalten.

## Updates und Stolpersteine

**Update:** neue `PDF2E.xlsm` (mit Smart-Tools-Verweis kompiliert) in den Ordner `Programm` kopieren, Unblock-File ausführen. Jeder Platz holt sie beim nächsten Start über den Starter. Ändert eine Version das Datenmodell (Schema), vorher alle Plätze PDF2E schließen lassen; eine Sicherung legt PDF2E vorher selbst an.

| Meldung / Symptom | Ursache | Abhilfe |
| --- | --- | --- |
| „DAO.DBEngine.120 nicht verfügbar“ | ACE fehlt oder falsche Bitness | Runtime/ACE in der Bitness von Office installieren |
| „Der Ordner des Backends ist nicht erreichbar“ | UNC-Pfad falsch, Server aus, Laufwerksbuchstabe statt UNC | Pfad im Explorer testen, im Starter korrigieren |
| Fehler beim Speichern einer Zeile, Backend nicht änderbar | kein Schreibrecht im Daten-Ordner (`.laccdb`) | Recht Ändern für alle Benutzer |
| Leiste „Makros blockiert“ | Mark of the Web, Ordner nicht vertrauenswürdig | `C:\PDF2E` als vertrauenswürdigen Speicherort, Unblock-File |
| Kompilierfehler „Benutzerdefinierter Typ nicht definiert“ in modAdapterSmartTools | Smart Tools fehlt, Verweis „NICHT VORHANDEN“ | Smart Tools installieren, Verweis prüfen |
| „Smart-Tools-Lizenzdatei nicht gefunden“ | Lizenz im Profil eines anderen Windows-Benutzers | Lizenzdatei in `%APPDATA%` des aktuellen Benutzers |
| Starter: „Update-Ordner nicht erreichbar“ | Netz weg | startet mit lokaler Kopie weiter |
| „Backend hat die Schema-Version x, dieses Programm kennt nur y“ | Platz läuft mit alter lokaler Kopie | über den Starter neu starten |
| Neues Backend enthält fremde Daten | Mastermappe aus einer Arbeitsmappe mit Daten statt aus der neutralen ZIP-Mappe gebaut | Backend löschen, Mastermappe bereinigen, neu starten (nur direkt nach der Installation) |

Starter selbst ändern: beim Öffnen Strg oder Umschalt gedrückt halten, dann startet nichts automatisch.

## Checkliste

### Vorab beim Kunden klären

- [ ] Mehrplatz oder Einzelplatz, Anzahl Plätze, Windows-Benutzer je Platz
- [ ] Office-Version, Bitness, Click-to-Run oder MSI; klassisches Outlook vorhanden
- [ ] Servername/Freigabe (UNC), wer setzt die Rechte (IT-Dienstleister?)
- [ ] Wohin speichert BSI die Rechnungs-PDFs (Eingangsordner je Platz oder zentral)
- [ ] Ausgabeordner für E-Rechnungen, Absender-Mailkonto
- [ ] Smart-Tools-Lizenzen: eine je Arbeitsplatz vorhanden

### Vorbereitung im Büro

- [ ] Mastermappe aus aktueller Version gebaut, Smart-Tools-Verweis gesetzt, kompiliert, `PDF2E_Einrichten` ausgeführt
- [ ] Mastermappe aus der neutralen ZIP-Mappe (ab 1.27.0), ggf. Kundendaten eingetragen – oder fertiges Backend vorbereitet (Verarbeitung geleert, eigene Arbeitsplatzzeilen entfernt)
- [ ] Einstellungen vorbelegt: pdftotext-Pfad, Layout `BSI`, Layout-Variante, Adapter `SMARTTOOLS`, Backup-Ordner, Logo-Pfade
- [ ] Starter-Vorlage `Start_PDF2E.xlsm` vorhanden (Schaltfläche „Jetzt starten“)
- [ ] Dabei: Smart-Tools-Setup, Lizenzdatei(en), ACE/Runtime passend zur Bitness, `pdftotext.exe`, Logos, `pdf2e.ico`

### Netzwerk (nur Mehrplatz)

- [ ] `\\SERVER\PDF2E\Programm`, `Daten`, `Sicherung` angelegt
- [ ] Recht Ändern auf `Daten` und `Sicherung` für alle PDF2E-Benutzer
- [ ] `PDF2E.xlsm` und `logo\` in `Programm` kopiert
- [ ] Unblock-File auf alle kopierten Dateien

### Je Arbeitsplatz

- [ ] Als späterer Windows-Benutzer angemeldet
- [ ] Smart Tools installiert, Lizenzdatei in `%APPDATA%\SmartTools\Excel E-Rechnung VBA`
- [ ] ACE/Access Runtime in Office-Bitness installiert
- [ ] `C:\PDF2E\` mit `Start_PDF2E.xlsm` und `xpdf\pdftotext.exe`, Unblock-File ausgeführt
- [ ] `C:\PDF2E\` als vertrauenswürdiger Speicherort (mit Unterordnern)
- [ ] Starter: Produkt, Update-Ordner, Programmordner lokal, Backend-Pfad (mit Dateiname), ggf. pdftotext-Pfad
- [ ] Desktop-Verknüpfung mit `pdf2e.ico`
- [ ] Computername aus dem Info-Fenster notiert

### Erster Start und Abnahme

- [ ] Erster Platz allein gestartet, Meldung „Backend neu angelegt“
- [ ] Splash zeigt richtigen Brauerei-Namen
- [ ] Brauerei-Pflichtangaben vollständig (inkl. USt-IdNr, Registerangaben)
- [ ] Bankkonto und Zahlungskondition mit Standard `x`
- [ ] Eingangs-, Ausgabe-, Backup-Ordner gesetzt und erreichbar
- [ ] Mailvorlage und Absenderkonto geprüft, Mailentwurf erzeugt
- [ ] Echte Rechnung: einlesen, Prüfen, E-Rechnung erzeugen ohne Fehler
- [ ] E-Rechnung mit MustangCaller/veraPDF geprüft
- [ ] Zweiter Platz gestartet, sieht dieselben Stammdaten; Änderung an Platz 1 erscheint an Platz 2
- [ ] Am nächsten Tag: Tagessicherung im Backup-Ordner vorhanden
