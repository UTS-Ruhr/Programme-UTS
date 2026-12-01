"""Uebergabedatei fuer DATEV Auftragswesen next.

Hinweis: DATEV Auftragswesen next bietet einen offiziellen CSV-Import fuer
Stammdaten (Kunden, Artikel), aber nach derzeitigem Stand keinen dokumentierten
Import fuer Auftraege/Vorgaenge. Deshalb erzeugt dieses Modul:

* eine CSV-Datei je Auftrag (Semikolon-getrennt, Excel/DATEV-kompatibel) mit
  allen Kopf- und Positionsdaten - als Uebergabe bzw. Grundlage fuer einen
  spaeteren Import, sobald das Format feststeht, und
* einen Tabulator-getrennten Text, den die Oberflaeche in die Zwischenablage
  legt, um Positionen schnell in die Erfassungsmaske zu uebernehmen.

Die Spaltenbezeichnungen stehen zentral in ``CSV_SPALTEN`` und koennen an ein
vorgegebenes Importformat angepasst werden.
"""

import csv
import re
from datetime import date
from pathlib import Path

from .models import Auftrag

CSV_SPALTEN = [
    ("Belegart", lambda a, p: "Auftrag"),
    ("Auftragsnummer", lambda a, p: a.auftragsnr),
    ("Kundennummer", lambda a, p: a.kundennr),
    ("Kunde", lambda a, p: a.kunde),
    ("Bestellnummer Kunde", lambda a, p: a.bestellnummer),
    ("Bestelldatum", lambda a, p: a.bestelldatum),
    ("Liefertermin", lambda a, p: p.liefertermin or a.liefertermin),
    ("Position", lambda a, p: p.pos),
    ("Artikelnummer", lambda a, p: p.artikelnr),
    ("Artikelnummer Kunde", lambda a, p: p.kunden_artikelnr),
    ("Bezeichnung", lambda a, p: p.bezeichnung),
    ("Menge", lambda a, p: p.menge),
    ("Einheit", lambda a, p: p.einheit),
    ("Einzelpreis netto", lambda a, p: p.einzelpreis),
]


def _fmt(value) -> str:
    if value is None:
        return ""
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, float):
        text = f"{value:.4f}".rstrip("0").rstrip(".")
        return text.replace(".", ",")
    return str(value)


def _dateiname(auftrag: Auftrag) -> str:
    teil = auftrag.auftragsnr or auftrag.bestellnummer or date.today().isoformat()
    return "DATEV_Auftrag_" + re.sub(r"[^A-Za-z0-9_\-]", "_", teil) + ".csv"


def schreibe_csv(auftrag: Auftrag, ordner: str) -> Path:
    path = Path(ordner) / _dateiname(auftrag)
    path.parent.mkdir(parents=True, exist_ok=True)
    # utf-8-sig, damit Excel/DATEV Umlaute korrekt erkennen.
    with path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle, delimiter=";", quoting=csv.QUOTE_MINIMAL)
        writer.writerow([name for name, _ in CSV_SPALTEN])
        for position in auftrag.positionen:
            writer.writerow([_fmt(getter(auftrag, position)) for _, getter in CSV_SPALTEN])
    return path


def zwischenablage_text(auftrag: Auftrag) -> str:
    """Positionen als Tabulator-Text: Artikelnr | Bezeichnung | Menge | Einheit | Preis."""
    zeilen = []
    for p in auftrag.positionen:
        zeilen.append("\t".join(_fmt(v) for v in (
            p.artikelnr or p.kunden_artikelnr, p.bezeichnung, p.menge, p.einheit, p.einzelpreis
        )))
    return "\n".join(zeilen)
