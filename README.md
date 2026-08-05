# Putzplanzeug

Flask-Anwendung zum Importieren der Excel-Datei `Azubis-Hallen-Putzeinteilung.xlsm` und zum Bearbeiten der importierten Putzerfahrungsdaten. Der gesamte Python-Code der Anwendung liegt in `run.py`.

## Funktionen

- Import von `.xlsx`- und `.xlsm`-Dateien.
- Auslesen des Arbeitsblatts `Putzerfahrung`:
  - Zeile 2, Spalten D-P: Bereiche.
  - Ab Zeile 3, Spalte C: Azubinamen.
  - Ab Zeile 3, Spalte S: Ausbildungsberufe.
- Speicherung in SQLite mit je einer Spalte für Azubi, Beruf und jeden Bereich.
- HTML-Tabelle zum direkten Bearbeiten von Zellwerten.
- Spalten per Drag-and-drop neu anordnen und Spaltenbreiten live per Ziehen anpassen; Reihenfolge und Breiten werden in SQLite gespeichert.
- Umschaltbarer Modus für manuelle Tastatureingabe oder schnelles Setzen/Löschen von `1` per Linksklick; Azubi und Ausbildungsberuf bleiben immer direkt bearbeitbar.
- Individuell änderbare Hintergrundfarbe pro Tabellenzelle, auch für Mehrfachauswahl per Strg+Rechtsklick.
- Ausbildungsberuf-Farben für die Spalten `Azubi` und `Ausbildungsberuf`.
- Automatische Sortierung nach Ausbildungsberuf-Reihenfolge, Lehrjahr absteigend und Name Z-A.
- Lehrjahr-Spalte, die ganz rechts bleibt und per Button ein-/ausblendbar ist; im Azubi-Feld wird das Lehrjahr als nicht editierbarer Zusatz angezeigt.
- Automatische rote Zusammenrechnungszeile `eingewiesene Azubis`.
- Hinzufügen und Löschen von Azubis.
- Manueller Import der im Projektverzeichnis liegenden Datei über `GET /manual-data`, z. B. mit `wget https://putzen.extrahelden.de/manual-data`.

## Start

```bash
python3 -m venv .venv
. .venv/bin/activate
pip install -r requirements.txt
python run.py
```

Die Anwendung läuft auf `http://0.0.0.0:4030`.

## Entwicklung

```bash
pip install -r requirements-dev.txt
ruff check run.py
```
