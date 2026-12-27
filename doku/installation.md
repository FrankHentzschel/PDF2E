# PDF2E – Installationsanleitung neue Kunden

Stand 08.12.2026, geprüft gegen PDF2E 1.27.0, ergänzt für Starter 1.4.0 (Update über das Internet mit Signatur, Kanal je Kunde). Für Entwickler (Einrichtung beim Kunden), nicht für Anwender. Veröffentlichte Fassung mit Checkliste zum Abhaken: https://claude.ai/artifact/UATmruS5CktcMWcj26Dbny

## Überblick und Ordnerstruktur

Die Struktur funktioniert mit dem heutigen Code. Pfade im Starter dürfen ab Starter 1.1.0 **absolut** (`C:\...`, `\\SERVER\...`) oder **relativ zum Ordner der Starter-Mappe** sein (`Programm`, `Daten\PDF2E_Daten.accdb`, `.`, `..\Update`). Starter 1.0.0 kennt nur absolute Pfade. Im Netz immer den UNC-Pfad (`\\SERVER\PDF2E\...`) verwenden, keinen Laufwerksbuchstaben, weil die Zuordnung je Benutzer abweichen kann.

**Mehrplatz (z. B. Saalfeld, 2 Plätze)**

```
\\SERVER\PDF2E\
    Programm\        PDF2E.xlsm (Mastermappe, hier legst du Updates ab), PDF2E.version.txt,
                     Start.xlsm + Start.version.txt (Starter-Update), logo\
    Daten\           PDF2E_Daten.accdb (Backend, legt PDF2E beim ersten Start an)
    Sicherung\       Tagessicherungen des Backends (Einstellung Backup-Ordner)

C:\PDF2E\  (auf jedem Platz)
    Start.xlsm        Starter, Desktop-Verknüpfung zeigt hierauf (ältere Plätze: Start_PDF2E.xlsm)
    PDF2E.xlsm        lokale Kopie, legt der Starter an und aktualisiert sie
    Vorversionen\     PDF2E_<Version>.xlsm, die zwei letzten Versionen (ab Starter 1.2.0)
    Starter.log       Protokoll des Starters (Updates, Fehler)
    xpdf\pdftotext.exe
```

**Einzelplatz:** derselbe Aufbau, nur liegen `Programm`, `Daten` und `Sicherung` unter `C:\PDF2E\` statt im Netz. Der Starter kopiert dann von `C:\PDF2E\Programm` nach `C:\PDF2E`. Das ist eine doppelte Datei, hat aber zwei Vorteile: Updates laufen genau wie beim Mehrplatz, und der Starter hält die Vorversionen in `C:\PDF2E\Vorversionen` bereit.

**So greifen die Teile ineinander**

| Teil | Wo | Wer setzt es | Gilt für |
| --- | --- | --- | --- |
| Starter-Einstellungen (Produkt, Update-Ordner, Programmordner lokal) | Blatt „Starter“ in `Start.xlsm` | Entwickler, einmal je Platz | diesen Platz |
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

1. **Mastermappe bauen** aus der aktuellen Version: `PDF2E.xlsx` als `PDF2E.xlsm` speichern, mit VbaSync „Alle importieren“ aus `src\`, Verweis „SmartTools E-Rechnung-Bibliothek“ setzen, kompilieren, Alt+F8 > `PDF2E_Einrichten`, speichern.
2. **Mastermappe aus der ZIP-Mappe bauen, nicht aus deiner Arbeitsmappe.** Ab PDF2E 1.27.0 ist `PDF2E.xlsx` kundenneutral (Brauerei ohne Werte, keine Bankkonten, keine Empfänger). Beim ersten Start übernimmt PDF2E den Inhalt der Blätter ins neue Backend; eine Mappe mit Daten eines anderen Kunden würde diese mitnehmen. Kundendaten kannst du vorab eintragen oder beim ersten Start.
3. **Einstellungen der Mastermappe vorbelegen** (sie wandern beim ersten Start ins Backend): `pdftotext-Pfad` = `C:\PDF2E\xpdf\pdftotext.exe`, `Layout` = `BSI`, `Layout-Variante` = `STANDARD`, `E-Rechnung-Adapter` = `SMARTTOOLS`, `Backup-Ordner` = `\\SERVER\PDF2E\Sicherung`, `Anwendungslogo`/`Firmenlogo` = `\\SERVER\PDF2E\Programm\logo\...` (BMP/JPG, kein PNG). Eingangs- und Ausgabeordner erst vor Ort.
4. **Alternative zu 2 und 3:** Backend im Büro mit Kundendaten fertig machen (Einzelplatz-Test mit eigenem Backend-Pfad) und die `.accdb` mitbringen. Vorher in Access die Tabelle Verarbeitung leeren (sonst fragt PDF2E bei gleichen Rechnungsnummern „bereits erzeugt“) und Einstellungszeilen mit dem eigenen Computernamen entfernen.
5. **Starter-Vorlage bauen** (einmalig, für alle Kunden und alle Produkte wiederverwendbar): `starter\Start.xlsx` als `Start.xlsm` speichern, `modStarter.bas` und Code von `DieseArbeitsmappe.doccls` importieren, kompilieren, Alt+F8 > `StarterEinrichten` (Schaltflächen „Jetzt starten“ und „Vorversion starten“). Das Produkt (`PDF2E`, `XL2E`, `TXT2E`) trägst du je Platz im Blatt „Starter“ ein. **Versionsdateien schreiben:** in der Mastermappe Alt+F8 > `VersionsdateiSchreiben` (schreibt `PDF2E.version.txt` daneben), in der Starter-Vorlage Alt+F8 > `StarterVersionsdateiSchreiben` (schreibt `Start.version.txt`). Beide Dateien kommen mit in den Ordner `Programm`.
6. Mitnehmen: Mastermappe mit `PDF2E.version.txt`, Starter-Vorlage mit `Start.version.txt`, `logo\` (inkl. `pdf2e.ico`), `pdftotext.exe`, Smart-Tools-Setup und Lizenzdatei(en), ACE-/Runtime-Installer in passender Bitness.

### B. Netzwerkordner (einmal, auf dem Server)

1. `\\SERVER\PDF2E\` mit `Programm`, `Daten`, `Sicherung` anlegen.
2. **Rechte:** `Daten` und `Sicherung` = **Ändern** für alle PDF2E-Benutzer (Access legt die Sperrdatei `.laccdb` an, ohne Schreibrecht kein Mehrplatzbetrieb). `Programm` = Lesen für Benutzer, Ändern für den Entwickler.
3. Mastermappe nach `Programm\PDF2E.xlsm`, dazu `PDF2E.version.txt`, `Start.xlsm` und `Start.version.txt`, Logos nach `Programm\logo\`.
4. **Mark of the Web entfernen** auf allen kopierten Dateien (nach jeder TeamViewer-Kopie): PowerShell `Get-ChildItem \\SERVER\PDF2E -Recurse | Unblock-File` oder Eigenschaften > „Zulassen“. Der Starter kopiert die Datei samt Kennzeichen auf den Platz.
5. Backend nur über LAN, nicht über WLAN oder VPN.

### C. Je Arbeitsplatz

1. Mit dem Windows-Benutzer anmelden, der später arbeitet (wegen `%APPDATA%`).
2. **Smart Tools installieren**, Lizenzdatei nach `%APPDATA%\SmartTools\Excel E-Rechnung VBA` kopieren.
3. **ACE bzw. Access Runtime** in der Bitness von Office installieren.
4. `C:\PDF2E\` anlegen, `pdftotext.exe` nach `C:\PDF2E\xpdf\`, `Start.xlsm` nach `C:\PDF2E\`, beides mit Unblock-File freigeben.
5. **Vertrauenswürdiger Speicherort:** Excel > Optionen > Trust Center > Einstellungen > Vertrauenswürdige Speicherorte > `C:\PDF2E\` (Unterordner einschließen). Laut Microsoft öffnen Dateien an einem vertrauenswürdigen Speicherort mit Makros, auch mit Mark of the Web (https://learn.microsoft.com/en-us/microsoft-365-apps/security/internet-macros-blocked). Den Netzwerkordner nicht eintragen, das Programm läuft lokal.
6. **Starter einstellen:** `Start.xlsm` mit gedrückter Umschalttaste öffnen, Blatt „Starter“, speichern:

   | Eintrag | Wert Mehrplatz |
   | --- | --- |
   | Produkt | `PDF2E` |
   | Update-Ordner | `\\SERVER\PDF2E\Programm` |
   | Programmordner lokal | `C:\PDF2E` |
   | Backend-Pfad | `\\SERVER\PDF2E\Daten\PDF2E_Daten.accdb` (vollständiger Dateiname; nur ein Ordner ergibt ab PDF2E 1.33.1 `PDF2E_Daten.accdb` darin) |
   | pdftotext-Pfad | leer, wenn er in den Einstellungen steht; sonst `C:\PDF2E\xpdf\pdftotext.exe` oder relativ `xpdf\pdftotext.exe` |

7. Desktop-Verknüpfung auf `C:\PDF2E\Start.xlsm`, Name „PDF2E“, Symbol `pdf2e.ico`. Nur diese eine Verknüpfung.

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

Variante ohne doppelte Datei: Update-Ordner leer, Programmordner lokal = `C:\PDF2E\Programm`. Funktioniert auch, dann gibt es aber keine Vorversionen und das Update muss bei geschlossener Mappe erfolgen.

Später von Einzelplatz auf Mehrplatz: `Programm`, `Daten`, `Sicherung` ins Netz verschieben, im Starter Update-Ordner und Backend-Pfad umstellen, Backup-Ordner im Blatt Einstellungen anpassen. Die Daten bleiben erhalten.

## Update über das Internet (ab Starter 1.4.0)

Ab Starter 1.4.0 holen sich die Plätze eines Kunden neue Versionen selbst von `https://office-dev.de/updates/<Kanal>/`. **Jeder Kunde hat einen eigenen Kanal.** So gibst du eine Version erst einem Kunden frei und später den anderen, und eine fehlerhafte Version trifft nie alle auf einmal. Du veröffentlichst mit `tools\veroeffentlichen\Veroeffentlichen.ps1`, ohne TeamViewer. Der Abschnitt „Beim Kunden: Update bereitstellen“ entfällt dann.

**Ablauf beim Start:** Der Starter liest `<Produkt>.version.txt` aus dem Kanal (Zeitlimit 3 Sekunden) und prüft deren Signatur mit dem öffentlichen Schlüssel im Starter. Weicht die lokale Version ab, lädt er `<Produkt>_<Version>.bin`, prüft Größe und SHA-256-Prüfsumme und legt sie als `<Produkt>_<Version>.xlsm` mit passender `<Produkt>.version.txt` in den Update-Ordner. Die anderen Plätze kopieren sie von dort. Ohne Schreibrechte im Update-Ordner lädt jeder Platz direkt in seinen Programmordner. Ohne Internet gilt der Update-Ordner wie bisher, ohne beides startet die lokale Mappe. Ohne eingetragenen Backend-Pfad lädt der Starter nichts aus dem Web. Das Web hat Vorrang vor einer Versionsdatei, die du von Hand in den Update-Ordner legst.

**Meldung nach dem Update (ab Starter 1.4.3):** Hat der Starter eine höhere Version geholt, ruft er in der Programmmappe `NeuerungenZeigen(bisher, neu)` auf. Ab PDF2E 1.64.0 / XL2E 1.56.0 / TXT2E 1.36.0 erscheint dann ein Fenster mit den Anwendertexten aller Versionen dazwischen, statt der Meldung „… wurde auf Version x umgestellt“. Ältere Programmversionen, eine Vorversion und ein Rückschritt behalten die bisherige Meldung; ein Fehler im Fenster steht nur in `Starter.log` und hält den Start nicht auf. Zum Ansehen ohne Update: Makro `<Produkt>_Neuerungen` (Alt+F8).

**Einstellung im Starter:** Eintrag „Update-URL“ im Blatt Starter. Dort steht der Kanal des Kunden, z. B. `k-7m2x9q4w8v3n5b6c` (oder die vollständige Adresse). **Leer oder `aus` = kein Internet-Update**, nur Update-Ordner. Bis Starter 1.3.3 bedeutete „leer“ einen gemeinsamen Kanal, den es nicht mehr gibt.

**Signatur:** Jede Versionsdatei ist mit deinem privaten Schlüssel unterschrieben (RSA-2048, SHA-256). Im Starter steht nur der öffentliche Schlüssel, der nichts verrät. Wer den Webspace oder dein FTP-Kennwort übernimmt, kann deshalb keine Mappe unterschieben. Der private Schlüssel liegt nur auf deinem Rechner, mit einem Kennwort verschlüsselt.

**Einmalig einrichten (dein Rechner):**

1. Ordner `veroeffentlichen` aus dem Paket an einen festen Ort kopieren, z. B. `C:\Work\Veroeffentlichen`.
2. Dort `.\SchluesselErzeugen.ps1` ausführen und ein Kennwort mit mindestens 12 Zeichen vergeben. Es entstehen `PrivaterSchluessel.dat` (geheim) und `OeffentlicherSchluessel.txt` (nicht geheim).
3. **Sicherung:** `PrivaterSchluessel.dat` auf einen USB-Stick und als Anhang in deinen Passwort-Manager, das Kennwort in den Passwort-Manager. Nie ins Repo, in ein ZIP, auf den Webspace oder per Mail. Geht der Schlüssel verloren, brauchen alle Plätze einmalig einen neuen Starter.
4. Den Inhalt von `OeffentlicherSchluessel.txt` an Claude schicken. Er kommt in `modStarter.bas` (Konstante `OEFFENTLICHER_SCHLUESSEL`). Solange sie leer ist, lädt der Starter nichts aus dem Web.
5. `Veroeffentlichen.ini` prüfen: `FtpPfad` ist der Ordner `/updates`, wie ihn dein FTP-Zugang sieht (beschränkter Zugang: meist `/`).
6. Beim ersten Lauf fragt das Skript das FTP-Kennwort in der Konsole ab und speichert es verschlüsselt für deinen Windows-Benutzer (`ftp.cred.xml`). Bei falschem Kennwort (530) löscht es die Datei und fragt beim nächsten Lauf neu.
7. Falls PowerShell Skripte blockiert: `powershell -ExecutionPolicy Bypass -File .\Veroeffentlichen.ps1 ...` oder `Unblock-File .\*.ps1`.

**Neuer Kunde:** `.\Veroeffentlichen.ps1 -NeuerKunde Gessner` erzeugt einen Kanal mit Zufallsnamen und trägt ihn in `Kanaele.txt` ein (nur auf deinem Rechner, mitsichern). Den angezeigten Kanal im Starter des Kunden bei „Update-URL“ eintragen. Vorher Programm und Starter in diesen Kanal veröffentlichen.

**Neue Version veröffentlichen:**

1. Mastermappe wie unter „Im Büro: Mastermappe aktualisieren“ fertig machen, `VersionsdateiSchreiben` ausführen.
2. `.\Veroeffentlichen.ps1 -Produkt PDF2E -Ordner C:\Work\PDF2E\Master -Kunde Krug` (Ordner mit Mappe und `PDF2E.version.txt`). Mehrere Kunden: `-Kunde Krug,Saalfeld`, alle: `-Kunde alle`. Das Skript fragt das Kennwort des privaten Schlüssels, unterschreibt, lädt je Kanal zuerst die `.bin`, dann die Versionsdatei hoch und prüft danach über HTTPS, dass beides stimmt.
3. Starter genauso: in der Starter-Vorlage `StarterVersionsdateiSchreiben`, dann `.\Veroeffentlichen.ps1 -Produkt Start -Ordner <Ordner mit Start.xlsm> -Kunde ...`.

**Rückschritt:** `.\Veroeffentlichen.ps1 -Produkt PDF2E -Version 1.38.0 -Kunde Krug` gibt eine früher für diesen Kunden veröffentlichte Version wieder vor (aus `Archiv\<Kanal>\`). Was gerade gilt: `-Anzeigen`. Die `.bin`-Dateien auf dem Webspace nie löschen.

**Vor der Einführung je Kunde prüfen:** Im Browser eines Arbeitsplatzes `https://office-dev.de/updates/<Kanal>/PDF2E.version.txt` öffnen (Firewall, Proxy). Ein Verzeichnis-Listing unter `https://office-dev.de/updates/` darf nicht erscheinen. Ereignisse stehen in `Starter.log` (Zeilen „Web: …“).

## Update auf eine neue Version

Ein Update tauscht nur die Programmmappe. Stammdaten, Einstellungen und Protokoll liegen im Backend und bleiben erhalten. Die ZIP-Mappe `PDF2E.xlsx` brauchst du dafür nicht, sie ist nur für Erstinstallationen.

### 1. Im Büro: Mastermappe aktualisieren

1. Deine Mastermappe `PDF2E.xlsm` (die Datei, die im Ordner `Programm` beim Kunden liegt) mit gedrückter Umschalttaste öffnen, damit der Programmstart nicht läuft und kein Backend angefasst wird.
2. VbaSync „Alle importieren“ aus `src\` des neuen ZIP.
3. Verweis „SmartTools E-Rechnung-Bibliothek“ prüfen, *Debuggen > Kompilieren VBAProject*.
4. Im CHANGELOG den Abschnitt „Änderungen an der Mappe“ lesen und umsetzen, falls dort etwas steht (meist legt der Code fehlende Blätter, Spalten und Einstellungen selbst an).
5. Speichern. Beim Speichern schreibt PDF2E die neue Version nach `Start!Z1`. Prüfen: Zelle Z1 im Blatt Start zeigt die neue Versionsnummer.
6. Alt+F8 > `VersionsdateiSchreiben`: speichert noch einmal und schreibt `PDF2E.version.txt` (Version, Datei, Größe) neben die Mappe. Ab Starter 1.2.0 gibt diese Datei die Version vor.
7. Schließen. Für XL2E und TXT2E genauso mit `XL2E.xlsm` bzw. `TXT2E.xlsm`.

### 2. Beim Kunden: Update bereitstellen

1. Steht im CHANGELOG eine Backend-Umstellung (Schema-Version), vorher alle Anwender PDF2E schließen lassen.
2. Bisherige Datei sichern: `Programm\PDF2E.xlsm` nach `Programm\PDF2E_<alte Version>.xlsm` kopieren (bleibt für einen Rückschritt im Ordner `Programm`).
3. Neue `PDF2E.xlsm` **und** `PDF2E.version.txt` per TeamViewer nach `Programm\` kopieren (überschreiben), zuerst die Mappe, dann die Versionsdatei. Einzelplatz: nach `C:\PDF2E\Programm\`.
4. Mark of the Web entfernen: `Unblock-File \\SERVER\PDF2E\Programm\PDF2E.xlsm`.

### 3. Erster Start nach dem Update

1. An einem Platz über die Desktop-Verknüpfung starten. Der Starter meldet „PDF2E wurde auf Version x aktualisiert (bisher y)“ und legt die bisherige lokale Mappe in `C:\PDF2E\Vorversionen` ab.
2. PDF2E stellt bei Bedarf das Backend um (vorher automatische Sicherung) und übernimmt neue Einstellungen und Mailvorlage-Zeilen ins Backend. Vorhandene Werte bleiben.
3. Info-Fenster: neue Version prüfen. Eine Rechnung einlesen, prüfen, E-Rechnung erzeugen.
4. Die anderen Plätze holen die neue Version bei ihrem nächsten Start selbst. Ein Platz, der während des Updates offen war, arbeitet bis zum Neustart mit der alten Version; nach einer Backend-Umstellung meldet er, dass er über den Starter neu starten soll.

### Zurück auf die alte Version

Ab Starter 1.2.0 gibt `PDF2E.version.txt` die Version vor, auch eine **ältere**. Rückschritt für alle Plätze:

1. In `Programm\PDF2E.version.txt` die Zeilen ändern: `Version=1.34.0`, `Datei=PDF2E_1.34.0.xlsm` (die gesicherte Mappe im Ordner `Programm`), die Zeile `Groesse=` löschen. Oder in der alten Mappe `VersionsdateiSchreiben` ausführen.
2. Beim nächsten Start holt jeder Platz diese Version. Eine Korrekturversion verteilst du genauso: neue Mappe und Versionsdatei hinein.
3. Notfall an einem Platz, ohne dich: Verknüpfung mit gedrückter Umschalttaste öffnen, „Vorversion starten“. Die vorige Version läuft einmalig, der nächste normale Start lädt wieder die vorgegebene. Scheitert ein Start (Merker `PDF2E.start` bleibt stehen), fragt der Starter beim nächsten Mal selbst, ob er die Vorversion starten soll.
4. Backend: Ab PDF2E 1.36.0 / XL2E 1.26.0 / TXT2E 1.6.0 arbeitet eine ältere Version auch mit einem Backend weiter, das eine neuere schon umgestellt hat, solange die Umstellung nur ergänzt hat (Systeminfo `SchemaMinLesen`). Ältere Versionen als diese melden „Backend hat die Schema-Version x“; dann das Backend aus `Sicherung` zurückspielen (Datei vor dem Update), alle Plätze geschlossen. Eingaben seit dem Update gehen dabei verloren.

Ohne `PDF2E.version.txt` verhält sich der Starter wie bisher: Er holt nur eine neuere Mappe aus `Programm`.

### Starter und Smart Tools

- Ab Starter 1.2.0 aktualisiert sich der Starter selbst: Liegen `Start.xlsm` und `Start.version.txt` im Ordner `Programm` (ab 1.3.0 auch im Web) und weicht die Version ab, ersetzt er sich nach dem Programmstart und übernimmt dabei seine Einträge (Produkt, Pfade, Bereich 2). Wirksam ab dem nächsten Start. Ereignisse stehen in `C:\PDF2E\Starter.log`.
- Einmalig auf Starter 1.2.0 umstellen (Plätze mit 1.0.x/1.1.x): `Start_PDF2E.xlsm` mit Umschalt öffnen, `modStarter.bas` neu importieren, kompilieren, speichern. Der Dateiname darf bleiben. Eine vorhandene `PDF2E_alt.xlsm` übernimmt der Starter beim ersten Start nach `Vorversionen`.
- Smart-Tools-Updates sind unabhängig von PDF2E: Setup auf jedem Platz ausführen, Lizenzdatei bleibt in `%APPDATA%`. Danach in der Mastermappe den Verweis prüfen und kompilieren.

## Stolpersteine

| Meldung / Symptom | Ursache | Abhilfe |
| --- | --- | --- |
| „DAO.DBEngine.120 nicht verfügbar“ | ACE fehlt oder falsche Bitness | Runtime/ACE in der Bitness von Office installieren |
| „Der Ordner des Backends ist nicht erreichbar“ | UNC-Pfad falsch, Server aus, Laufwerksbuchstabe statt UNC | Pfad im Explorer testen, im Starter korrigieren |
| Fehler beim Speichern einer Zeile, Backend nicht änderbar | kein Schreibrecht im Daten-Ordner (`.laccdb`) | Recht Ändern für alle Benutzer |
| Leiste „Makros blockiert“ | Mark of the Web, Ordner nicht vertrauenswürdig | `C:\PDF2E` als vertrauenswürdigen Speicherort, Unblock-File |
| Kompilierfehler „Benutzerdefinierter Typ nicht definiert“ in modAdapterSmartTools | Smart Tools fehlt, Verweis „NICHT VORHANDEN“ | Smart Tools installieren, Verweis prüfen |
| „Smart-Tools-Lizenzdatei nicht gefunden“ | Lizenz im Profil eines anderen Windows-Benutzers | Lizenzdatei in `%APPDATA%` des aktuellen Benutzers |
| Starter: „Update-Ordner nicht erreichbar“ | Netz weg | startet mit lokaler Kopie weiter |
| Starter: „Ungültiger Pfad im Blatt Starter … Laufwerk darf nur am Anfang stehen“ | beim Kopieren ist ein unsichtbares Zeichen vor den Pfad geraten, oder zwei Pfade stehen in einer Zelle | Zelle leeren, Pfad neu eintippen. Ab Starter 1.3.1 werden Tabulator, geschütztes Leerzeichen u. Ä. selbst entfernt |
| Starter.log: „Web: übersprungen, im Starter ist kein öffentlicher Schlüssel eingetragen“ | Starter ohne `OEFFENTLICHER_SCHLUESSEL` | Starter-Version mit Schlüssel einspielen |
| Starter.log: „Signatur der Versionsdatei ungültig“ bzw. „… im alten Format“ | Datei im Kanal verändert, mit anderem Schlüssel unterschrieben oder noch mit Skript vor 1.4.0 veröffentlicht | mit aktuellem `Veroeffentlichen.ps1` neu veröffentlichen; bei Verdacht auf Manipulation FTP-Kennwort ändern |
| Starter-Blatt ohne Schaltflächen oder ohne Zeile „Update-URL“ | Code in eine ältere Mappe importiert, `StarterEinrichten` nicht ausgeführt | Alt+F8 > `StarterEinrichten`, speichern |
| „Backend hat die Schema-Version x, dieses Programm kennt nur y“ bzw. „… von einer neueren Version umgestellt“ | Platz läuft mit alter lokaler Kopie, oder die Umstellung war nicht abwärtsverträglich | über den Starter neu starten |
| Starter: „Programmmappe unvollständig“ | Kopie in `Programm` noch nicht fertig oder Versionsdatei passt nicht zur Mappe | später erneut starten; Versionsdatei neu schreiben |
| Starter: „Programmmappe hat Version x, erwartet wird y“ | Versionsdatei und Mappe passen nicht zusammen | Versionsdatei neu schreiben (`VersionsdateiSchreiben`) |
| Neues Backend enthält fremde Daten | Mastermappe aus einer Arbeitsmappe mit Daten statt aus der neutralen ZIP-Mappe gebaut | Backend löschen, Mastermappe bereinigen, neu starten (nur direkt nach der Installation) |

Starter selbst ändern oder Vorversion starten: beim Öffnen Strg oder Umschalt gedrückt halten, dann startet nichts automatisch. Ablauf des Starters nachlesen: `C:\PDF2E\Starter.log`.

## Checkliste

### Vorab beim Kunden klären

- [ ] Mehrplatz oder Einzelplatz, Anzahl Plätze, Windows-Benutzer je Platz
- [ ] Office-Version, Bitness, Click-to-Run oder MSI; klassisches Outlook vorhanden
- [ ] Servername/Freigabe (UNC), wer setzt die Rechte (IT-Dienstleister?)
- [ ] Wohin speichert BSI die Rechnungs-PDFs (Eingangsordner je Platz oder zentral)
- [ ] Ausgabeordner für E-Rechnungen, Absender-Mailkonto
- [ ] Smart-Tools-Lizenzen: eine je Arbeitsplatz vorhanden
- [ ] Kunden mit SEPA-Lastschrift: Kunden darauf hinweisen, dass im Blatt Empfaenger je Lastschrift-Kunde die **Kunden-IBAN** einzutragen ist (am besten als Liste aus der Warenwirtschaft für den Empfänger-Import, Spalte „Kunden-IBAN“); Gläubiger-ID der Brauerei erfragen. Klären, ob eine fehlende IBAN nur als Info (Standard) oder als Warnung gemeldet werden soll (Einstellung „Kunden-IBAN bei Lastschrift“)

### Vorbereitung im Büro

- [ ] Mastermappe aus aktueller Version gebaut, Smart-Tools-Verweis gesetzt, kompiliert, `PDF2E_Einrichten` ausgeführt
- [ ] Mastermappe aus der neutralen ZIP-Mappe (ab 1.27.0), ggf. Kundendaten eingetragen – oder fertiges Backend vorbereitet (Verarbeitung geleert, eigene Arbeitsplatzzeilen entfernt)
- [ ] Einstellungen vorbelegt: pdftotext-Pfad, Layout `BSI`, Layout-Variante, Adapter `SMARTTOOLS`, Backup-Ordner, Logo-Pfade
- [ ] Starter-Vorlage `Start.xlsm` (1.2.0) vorhanden, `Start.version.txt` geschrieben
- [ ] `PDF2E.version.txt` zur Mastermappe geschrieben
- [ ] Dabei: Smart-Tools-Setup, Lizenzdatei(en), ACE/Runtime passend zur Bitness, `pdftotext.exe`, Logos, `pdf2e.ico`

### Netzwerk (nur Mehrplatz)

- [ ] `\\SERVER\PDF2E\Programm`, `Daten`, `Sicherung` angelegt
- [ ] Recht Ändern auf `Daten` und `Sicherung` für alle PDF2E-Benutzer
- [ ] `PDF2E.xlsm`, `PDF2E.version.txt`, `Start.xlsm`, `Start.version.txt` und `logo\` in `Programm` kopiert
- [ ] Unblock-File auf alle kopierten Dateien

### Je Arbeitsplatz

- [ ] Als späterer Windows-Benutzer angemeldet
- [ ] Smart Tools installiert, Lizenzdatei in `%APPDATA%\SmartTools\Excel E-Rechnung VBA`
- [ ] ACE/Access Runtime in Office-Bitness installiert
- [ ] `C:\PDF2E\` mit `Start.xlsm` und `xpdf\pdftotext.exe`, Unblock-File ausgeführt
- [ ] `C:\PDF2E\` als vertrauenswürdiger Speicherort (mit Unterordnern)
- [ ] Starter: Produkt, Update-Ordner, Programmordner lokal, Backend-Pfad (mit Dateiname), ggf. pdftotext-Pfad
- [ ] Desktop-Verknüpfung mit `pdf2e.ico`
- [ ] Computername aus dem Info-Fenster notiert

### Erster Start und Abnahme

- [ ] Erster Platz allein gestartet, Meldung „Backend neu angelegt“
- [ ] Splash zeigt richtigen Brauerei-Namen
- [ ] Brauerei-Pflichtangaben vollständig (inkl. USt-IdNr, Registerangaben)
- [ ] Bankkonto und Zahlungskondition mit Standard `x`
- [ ] Gläubiger-ID im Blatt Brauerei; Kunden-IBAN bei den Lastschrift-Kunden eingetragen (oder Liste beim Kunden angefordert)
- [ ] Eingangs-, Ausgabe-, Backup-Ordner gesetzt und erreichbar
- [ ] Mailvorlage und Absenderkonto geprüft, Mailentwurf erzeugt
- [ ] Echte Rechnung: einlesen, Prüfen, E-Rechnung erzeugen ohne Fehler
- [ ] E-Rechnung mit MustangCaller/veraPDF geprüft
- [ ] Zweiter Platz gestartet, sieht dieselben Stammdaten; Änderung an Platz 1 erscheint an Platz 2
- [ ] Am nächsten Tag: Tagessicherung im Backup-Ordner vorhanden

### Update auf eine neue Version

- [ ] CHANGELOG gelesen: Änderungen an der Mappe? Backend-Umstellung (alle Plätze schließen)?
- [ ] Mastermappe mit Umschalt geöffnet, VbaSync „Alle importieren“, Verweis geprüft, kompiliert, gespeichert
- [ ] `Start!Z1` zeigt die neue Version, `VersionsdateiSchreiben` ausgeführt
- [ ] Alte `PDF2E.xlsm` als `Programm\PDF2E_<alte Version>.xlsm` gesichert
- [ ] Neue `PDF2E.xlsm` und `PDF2E.version.txt` nach `Programm\` kopiert, Unblock-File ausgeführt
- [ ] Erster Platz gestartet: Meldung „aktualisiert auf Version …“, Info-Fenster zeigt neue Version
- [ ] Testrechnung eingelesen, geprüft, E-Rechnung erzeugt
- [ ] Neuer Starter? `Start.xlsm` und `Start.version.txt` nach `Programm\` (ab Starter 1.2.0 holt sich jeder Platz den Starter selbst)
