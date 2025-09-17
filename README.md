# THW Stechkarten-Generator

Dieses Python-Modul generiert Stechkarten für die Anwesenheitstafel, welche z. B. in die Etikettenhalter von [magnet-shop.net](https://www.magnet-shop.net/magnetfolie/magnetische-c-profile/magnetischer-etikettenhalter-fuer-labels/etiketten-85-x-40-mm-nr-meh-85x40-b) passen.

Ausgangsdaten für die Stechkarten sind verschiedene THWin-Exporte, welche als Excel-Tabelle dem Modul übergeben werden.

Dem Modul kann zusätzlich der bisherige Stand (die vorherige Excel-Tabelle) übergeben werden, sodass nur geänderte Stechkarten ersetzt werden müssen.

## Installation

Das Modul kann über pipx installiert werden:

```bash
pipx install git+https://github.com/silicht/thw-stechkarten-generator.git
```

## Verwendung

Das Modul muss beim Aufruf die Daten als Kommandozeilenparameter übergeben bekommen.

Mögliche Optionen sind:

- `-h`, `--help`: Zeigt eine Hilfe über alle erlaubten Parameter.
- `-i`, `--input INPUT`: Pfad zur Excel-Tabelle, welche die **aktuellen** Daten enthält.
- `-d`, `--diff INPUT`: Pfad zur Excel-Tabelle, welche die **vorherigen** Daten enthält.
  - Optional
- `-o`, `--output OUTPUT`: Pfad zum Ausgabeverzeichnis
  - Optional: Wenn nicht angegeben, wird der Pfad, welcher die Input-Datei enthält für die Ausgabe verwendet.

Das Modul generiert folgende Dateien:

- `stechkarten.pdf`: Alle Stechkarten.
- `geaenderte-stechkarten.pdf`: Die zum vorherigen Stand geänderten Stechkarten.
- `legende.pdf`: Legende der auf den Karten angezeigten Qualifikationen.
- `ueberblick.csv`: Übersichtstabelle über die auf den Karten angezeigten Qualifikationen.

### Beispiel

Erstelle die Stechkarten mit Vergleich zum vorherigen Datensatz:

```bash
thw-stechkarten-generator --input "Demo-OV/2025-07-26/input.xlsx" --diff "Demo-OV/2025-02-02/input.xlsx"
```

### Eingabedaten

Die Daten werden aus verschiedenen THWin-Exporten über eine Excel-Tabelle an das Modul übergeben. Als Grundlage für die Tabelle sollte die Datei `input.xlsx` aus dem Demo-OV-Ordner dieses Repositories verwendet werden.

> Die Namen der Tabellen dürfen nicht verändert werden!

Im Allgemeinen müssen die Abfragen in THWin aufgerufen werden und die Datensätze mittels Druck-Dialog in die Zwischenablage exportiert und im richtigen Tabellenblatt eingefügt werden.

Folgende Abfragen sind notwendig:

- `Helfer`:
  - Hier muss die "Liste aller angezeigten Personen" aus der Helferverwaltung eingefügt werden.
- `Funktionen`:
  - Hier muss der "Listenausdruck" der folgenden Abfrage eingefügt werden:
    - `Auswertungen & Abfragen` &rarr; `Helferverwaltung` &rarr; `Qualifikationen` &rarr; `Funktion`.
- `Berechtigungen`:
  - Hier muss der "Listenausdruck" der folgenden Abfrage eingefügt werden: 
    - `Auswertungen & Abfragen` &rarr; `Helferverwaltung` &rarr; `Qualifikationen` &rarr; `Ausbildung / Berechtigung / Gesundheitsvorsorge`.
    - Bei `Qualifikationsart` muss `Berechtigungen` ausgewählt werden.
- `Gesundheitsvorsorge`:
  - Hier muss der "Listenausdruck" der folgenden Abfrage eingefügt werden: 
    - `Auswertungen & Abfragen` &rarr; `Helferverwaltung` &rarr; `Qualifikationen` &rarr; `Ausbildung / Berechtigung / Gesundheitsvorsorge`.
    - Bei `Qualifikationsart` muss `Gesundheitsvorsorge` ausgewählt werden.
    - Aktuell wird hier nur die G26.3-Untersuchung zur Anzeige der Atemschutzberechtigung herangezogen, somit kann die Ausgabe auf die Qualifikation `Atemschutz Gruppe 3 (G26.3)` eingeschränkt werden.
- `Helferausweise`:
  - Hier muss der "Listenausdruck" der folgenden Abfrage eingefügt werden: 
    - `Auswertungen & Abfragen` &rarr; `Helferverwaltung` &rarr; `Ausweise`.
    - Bei `Ausweisart` müssen über die Mehrfachauswahl `THW-Ausweis` und `THW-Jugendausweis` ausgewählt werden.
- `Zusätzliche Helfernummern`:
  - Bei Helfern, die aktuell keinen gültigen THW-(Jugend-)Ausweis besitzen, enthält keine THWin-Abfrage die Helfernummer, welche zur Erstellung des Barcodes notwendig ist. Das Python-Modul gibt beim Ausführen auf der Kommandozeile die Helfer aus bei denen die Helfernummer fehlt. Diese Helfer müssen in diese Tabelle aufgenommen werden.
  - Die Helfernummer kann über die Funktion `Aktion` &rarr; `Barcode für Zeiterfassung drucken` und einer Barcode-Scanner-App auf dem Smartphone ermittelt werden.
- `Symbolzuordnung`:
  - Hier findet die Zuordnung der Abkürzung der zugeordneten Einheit des Helfers (z. B. `B`) zum jeweiligen taktischen Zeichen der Einheit (hier: `Bergunsgruppe.png`) statt. 
  - Die verfügbaren taktischen Zeichen sind im Ordner `magnet_generator/THW_Einheiten`.
- `Qualifikationszuordnung`:
  - Hier findet die Konfiguration der auf die Stechkarten gedruckten Qualifikationen statt.
  - Pro Qualifikation stehen folgende Parameter zur Verfügung:
    - `Quelle` und `Qualifikation`: Welche Tabelle die angegebene Qualifikation für den aktuellen Helfer enthalten muss.
    - Die Abkürzung, welche auf die Stechkarte gedruckt wird.
    - Die Hintergrundfarbe der Abkürzung.
    - Die Textfarbe der Abkürzung.
    - Welche Kategorie (für die Legende)
    - Welche Qualifikation ergänzt wird (Beispiel: ist die Qualifikation `CE` vorhanden, werden aus Platzspargründen die Qualifikationen `B` und `BE` ausgeblendet).

## Entwicklung

Das Modul verwendet [Poetry](https://python-poetry.org/) für die Paketierung und Abhängigkeitsverwaltung. Poetry muss vor Beginn nach der Anleitung der Projekt-Webseite installiert werden.

Anschließend kann dieses Repository geclont werden und darin die Abhängigkeiten installiert werden:

```bash
poetry install
```

Danach kann der Generator über Poetry aufgerufen werden:

```bash
poetry run thw-stechkarten-generator --help
```