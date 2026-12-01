# Programme UTS

Dieses Repository enthält zwei Windows-Programme:

- **Rechnungsscanner** – Eingangsrechnungen per OCR nach Excel (siehe unten).
- **Auftragsverarbeitung** – Kundenaufträge einlesen, für DATEV aufbereiten, in
  Auftragsbestands- und Bestellliste eintragen und Materialanfragen an Lieferanten
  als Outlook-Entwurf vorbereiten (siehe [Auftragsverarbeitung](#auftragsverarbeitung)).

# Rechnungsscanner

Windows-Anwendung, die gescannte Rechnungen (PDF, JPG, PNG) per OCR ausliest
und die erkannten Daten – nach kurzer Kontrolle durch den Anwender – als neue
Zeile in eine zentrale Excel-Datei überträgt.

Erkannte Felder: Dateiname, Unternehmensname, Rechnungsnummer, Rechnungsdatum,
Zahlungsziel, Netto-/MwSt-/Bruttobetrag, Währung, IBAN, BIC,
USt-IdNr/Steuernummer, Verarbeitungsdatum.

## Ablauf

1. Rechnungen (bereits gescannt als PDF/JPG/PNG) auswählen.
2. Die App liest jede Datei per OCR (Tesseract) aus und erkennt die Felder
   automatisch anhand typischer Schlüsselwörter auf deutschen Rechnungen.
3. Für jede Rechnung erscheint eine Kontrollmaske mit den erkannten Werten
   und dem OCR-Rohtext daneben – Werte können vor der Übernahme korrigiert
   werden (OCR ist nie zu 100 % fehlerfrei).
4. Nach Bestätigung wird die Rechnung als neue Zeile in die Excel-Datei
   geschrieben (Datei wird beim ersten Mal automatisch mit Kopfzeile angelegt).

## Fertige .exe herunterladen (kein Python, kein Tesseract-Setup nötig)

Bei jedem Push baut die GitHub-Actions-Pipeline
(`.github/workflows/build-windows.yml`) automatisch eine fertige,
in sich geschlossene Windows-Anwendung mit eingebauter Tesseract-Kopie:

1. Im GitHub-Repository auf **Actions** → Workflow **"Windows-Build
   (Rechnungsscanner .exe)"** gehen.
2. Den neuesten (grünen) Lauf öffnen.
3. Unter **Artifacts** die Datei **Rechnungsscanner-Windows** herunterladen
   und entpacken.
4. `Rechnungsscanner.exe` doppelklicken – fertig, keine weitere Installation
   nötig.

## Voraussetzungen (nur für den Start aus dem Quellcode)

- Python 3.10 oder neuer (https://www.python.org/downloads/)
- Tesseract-OCR für Windows, inkl. deutschem Sprachpaket:
  https://github.com/UB-Mannheim/tesseract/wiki
  - Beim Installieren unter "Additional language data" **Deutsch** auswählen.
  - Standardmäßig landet `tesseract.exe` unter
    `C:\Program Files\Tesseract-OCR\tesseract.exe` – die App findet den Pfad
    automatisch; alternativ lässt er sich in den Einstellungen der App setzen.

## Installation (Entwicklung / aus dem Quellcode starten)

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

## Tests

```bash
pip install -r requirements-dev.txt
pytest
```

## Als eigenständige .exe bauen (manuell, ohne GitHub Actions)

```bash
pip install -r requirements-dev.txt
pyinstaller rechnungsscanner.spec
```

Die fertige Anwendung liegt danach unter `dist\Rechnungsscanner\Rechnungsscanner.exe`.
Wird der Build lokal ausgeführt (ohne den `vendor\tesseract`-Ordner, den nur
die GitHub-Actions-Pipeline anlegt), muss Tesseract-OCR auf dem Zielrechner
weiterhin separat installiert sein.

## Einstellungen

Über das Menü *Datei → Einstellungen* lassen sich Pfad zu `tesseract.exe` und
die Excel-Zieldatei ändern. Die Einstellungen werden unter
`%APPDATA%\RechnungsScanner\config.json` gespeichert.

## Hinweise zur Erkennungsgenauigkeit

Die automatische Erkennung basiert auf Schlüsselwörtern (z. B. "Rechnungsdatum",
"IBAN", "Gesamtbetrag", "Zahlungsziel") und gängigen Formaten auf deutschen
Rechnungen. Bei stark abweichenden Layouts oder schlechter Scan-Qualität
können einzelne Felder leer bleiben oder falsch erkannt werden – deshalb die
Kontrollmaske vor jeder Übernahme in Excel.

# Auftragsverarbeitung

Verarbeitet einen eingehenden Kundenauftrag in einem Durchgang:

1. **Auftrag holen** – die in Outlook markierte(n) Mail(s), eine Datei (PDF,
   `.eml`, `.msg`) oder per Kopieren/Einfügen den Text der Bestellung.
   Mailtext und PDF-Anhänge werden gemeinsam ausgewertet (digitale PDFs direkt,
   eingescannte PDFs per OCR wie beim Rechnungsscanner).
2. **Erkennen** – Kunde (über Absender-Domain/Suchbegriffe), Bestellnummer,
   Bestelldatum, Liefertermin (auch „KW 5/2027“) und die Positionen. Bekannte
   Artikelnummern aus dem Artikelstamm werden auch in ungewöhnlichen Layouts
   gefunden.
3. **Prüfen** – Kontrollmaske mit Originaltext daneben. Kopfdaten und Positionen
   lassen sich korrigieren, ergänzen oder löschen.
4. **Verarbeiten** (jeder Schritt einzeln abwählbar):
   - **DATEV**: Übergabedatei `DATEV_Auftrag_<Nr>.csv` im Export-Ordner. Mit
     „Positionen für DATEV kopieren“ landen die Positionen außerdem
     tabulatorgetrennt in der Zwischenablage.
   - **Auftragsbestandsliste**: je Position eine neue Zeile. Doppelte Einträge
     werden anhand der Kunden-Bestellnummer erkannt.
   - **Bestellliste**: Das Material wird über den Artikelstamm ermittelt
     (Menge × Materialmenge je Stück + Zuschlag %, ganze Tafeln/Stangen werden
     aufgerundet). „Benötigt bis“ = Liefertermin minus Vorlauf (Standard: 10 Tage).
   - **Lieferanten-Mails**: eine Mail pro Lieferant mit allen Materialien als
     **Entwurf in Outlook** (mit Standard-Signatur). Es wird **nichts automatisch
     versendet**. Ohne Outlook wird stattdessen eine `.eml`-Datei gespeichert.

## Wichtig zu DATEV Auftragswesen next

DATEV Auftragswesen next bietet einen CSV-Import für **Stammdaten** (Kunden,
Artikel), aber nach derzeitigem Stand **keinen dokumentierten Import für
Aufträge**. Die erzeugte CSV-Datei ist deshalb eine Übergabedatei. Das Anlegen in
DATEV geschieht mit den kopierten Positionen in der Erfassungsmaske. Sobald ein
Importformat (z. B. über DATEV oder einen DATEV-Partner) oder ein API-Zugang
(DATEVconnect) vorliegt, muss nur `auftragsverarbeitung/datev_export.py`
angepasst werden.

## Einrichtung

1. Programm starten → *Datei → Stammdaten öffnen*. Beim ersten Start wird eine
   Vorlage `Stammdaten.xlsx` mit drei Blättern angelegt:
   - **Kunden**: Kundennr | Name | Suchbegriffe (Mail-Domain bzw. Namensteile, mit `;` getrennt)
   - **Artikel**: Kundennr | Artikel-Nr. Kunde | Artikel-Nr. | Bezeichnung | Material |
     Materialmenge je Stück | Einheit | Zuschlag % | Lieferant.
     Ein Artikel mit mehreren Materialien bekommt mehrere Zeilen.
   - **Lieferanten**: Name | E-Mail | Anrede
2. *Datei → Einstellungen*: Pfade zu Stammdaten, Auftragsbestandsliste und
   Bestellliste (gern auf dem Netzlaufwerk), Export-Ordner, Vorlauf in Tagen und
   das Format der eigenen Auftragsnummer.
3. **Spaltenzuordnung**: *Datei → Konfigurationsdatei öffnen*. Unter
   `auftragsbestand_spalten` und `bestellliste_spalten` steht, welche
   Spaltenüberschrift in euren Listen zu welchem Feld gehört. Die Überschriften
   dort exakt wie in den eigenen Listen eintragen. Groß-/Kleinschreibung spielt
   keine Rolle, Spalten ohne Zuordnung bleiben unberührt. Die Kopfzeile darf
   auch unter einer Titelzeile stehen (die ersten 15 Zeilen werden durchsucht).
   Betreff und Text der Lieferanten-Mail (`mail_betreff`, `mail_vorlage`) lassen
   sich dort ebenfalls anpassen.

Die Einstellungen liegen unter `%APPDATA%\Auftragsverarbeitung\config.json`.

## Download und Installation

1. Auf GitHub unter **Releases** (rechte Seite der Repository-Startseite) die
   neueste Version **Auftragsverarbeitung** öffnen und
   `Auftragsverarbeitung-Setup-<Version>.exe` herunterladen. Dafür ist keine
   Anmeldung nötig.
2. Setup doppelklicken. Administratorrechte sind nicht nötig. Warnt Windows
   („Der Computer wurde durch Windows geschützt“), auf *Weitere Informationen →
   Trotzdem ausführen* klicken. Die Warnung kommt, weil das Programm nicht
   digital signiert ist.
3. Starten über das Startmenü oder die Desktop-Verknüpfung. Deinstallieren über
   *Windows-Einstellungen → Apps*.

Updates: Das neue Setup einfach über die alte Version installieren. Einstellungen
und Stammdaten bleiben erhalten.

**Neue Version veröffentlichen** (für Entwickler): Versionsnummer in
`auftragsverarbeitung/__init__.py` erhöhen, pushen, dann unter **Actions →
Windows-Build → Run workflow** den Branch wählen und „Setup als
GitHub-Release veröffentlichen“ anhaken.

Aus dem Quellcode starten: `python app_auftrag.py`
