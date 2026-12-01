"""Einstellungen der Auftragsverarbeitung (Dateipfade, Spaltenzuordnung, Mailtext).

Alle Einstellungen liegen in %APPDATA%\\Auftragsverarbeitung\\config.json und
koennen dort angepasst werden - insbesondere die Spaltenzuordnung, damit das
Programm in die bestehenden Excel-Listen schreibt, ohne deren Aufbau zu aendern.
"""

import copy
import json
import os
from pathlib import Path

APP_NAME = "Auftragsverarbeitung"

# Interne Feldnamen -> Spaltenueberschrift in der jeweiligen Excel-Liste.
# Die Ueberschriften sind an die echten Listen anzupassen. Felder, deren
# Ueberschrift in der Liste nicht vorkommt, werden einfach nicht geschrieben.
DEFAULT_AUFTRAGSBESTAND_SPALTEN = {
    "auftragsnr": "Auftrags-Nr.",
    "eingang": "Eingang",
    "kunde": "Kunde",
    "bestellnummer": "Bestell-Nr. Kunde",
    "bestelldatum": "Bestelldatum",
    "pos": "Pos.",
    "artikelnr": "Artikel-Nr.",
    "kunden_artikelnr": "Artikel-Nr. Kunde",
    "bezeichnung": "Bezeichnung",
    "menge": "Menge",
    "einheit": "Einheit",
    "einzelpreis": "Einzelpreis",
    "gesamtpreis": "Gesamtpreis",
    "liefertermin": "Liefertermin",
    "status": "Status",
}

DEFAULT_BESTELLLISTE_SPALTEN = {
    "datum": "Datum",
    "auftragsnr": "Auftrags-Nr.",
    "kunde": "Kunde",
    "artikelnr": "Artikel-Nr.",
    "material": "Material",
    "menge": "Menge",
    "einheit": "Einheit",
    "lieferant": "Lieferant",
    "benoetigt_bis": "Benötigt bis",
    "status": "Status",
    "hinweis": "Hinweis",
}

DEFAULT_MAIL_VORLAGE = (
    "{anrede}\n\n"
    "wir bitten um ein Angebot bzw. Auftragsbestätigung für folgendes Material:\n\n"
    "{positionen}\n\n"
    "Benötigt bis spätestens: {benoetigt_bis}\n"
    "Unsere Referenz: {referenz}\n\n"
    "Bitte bestätigen Sie uns Preis und Liefertermin.\n\n"
    "Mit freundlichen Grüßen\n"
)


def _config_dir() -> Path:
    base = os.environ.get("APPDATA") or str(Path.home())
    path = Path(base) / APP_NAME
    path.mkdir(parents=True, exist_ok=True)
    return path


def config_file() -> Path:
    return _config_dir() / "config.json"


def default_config() -> dict:
    base = _config_dir()
    return {
        # Kunden, Artikel (mit Material und Lieferant) und Lieferanten.
        "stammdaten_path": str(base / "Stammdaten.xlsx"),
        "auftragsbestand_path": str(base / "Auftragsbestandsliste.xlsx"),
        "auftragsbestand_blatt": "",  # leer = erstes Blatt
        "auftragsbestand_spalten": copy.deepcopy(DEFAULT_AUFTRAGSBESTAND_SPALTEN),
        "bestellliste_path": str(base / "Bestellliste.xlsx"),
        "bestellliste_blatt": "",
        "bestellliste_spalten": copy.deepcopy(DEFAULT_BESTELLLISTE_SPALTEN),
        # Ordner fuer die DATEV-Importdateien und Mail-Dateien (Fallback ohne Outlook).
        "export_ordner": str(base / "Export"),
        # Naechste eigene Auftragsnummer, falls im Auftrag keine vergeben wurde.
        "naechste_auftragsnr": 1,
        "auftragsnr_format": "A{jahr}-{nr:04d}",
        # Material soll so viele Tage vor dem Liefertermin da sein.
        "material_vorlauf_tage": 10,
        "mail_betreff": "Materialanfrage zu Auftrag {referenz}",
        "mail_vorlage": DEFAULT_MAIL_VORLAGE,
        # Eigene Firmennamen/Domains, damit sie nicht als Kunde erkannt werden.
        "eigene_firma": ["umformtechnik stade", "umformtechnik-stade"],
        "language": "deu",
        "tesseract_path": "",
    }


def load_config() -> dict:
    config = default_config()
    path = config_file()
    if path.exists():
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except (json.JSONDecodeError, OSError):
            data = {}
        for key, value in data.items():
            if isinstance(value, dict) and isinstance(config.get(key), dict):
                config[key].update(value)
            else:
                config[key] = value
    return config


def save_config(config: dict) -> None:
    config_file().write_text(json.dumps(config, ensure_ascii=False, indent=2), encoding="utf-8")
