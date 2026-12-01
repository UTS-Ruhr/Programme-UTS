"""Stammdaten aus einer Excel-Datei: Kunden, Artikel (mit Material) und Lieferanten.

Die Datei hat drei Blaetter. Fehlt sie, legt das Programm eine Vorlage an.

* Kunden:      Kundennr | Name | Suchbegriffe
               Suchbegriffe = Mail-Domains oder Namensteile, an denen der Kunde
               im Auftrag erkannt wird (mehrere mit ; trennen).
* Artikel:     Kundennr | Artikel-Nr. Kunde | Artikel-Nr. | Bezeichnung | Material |
               Materialmenge je Stück | Einheit | Zuschlag % | Lieferant
               Ein Artikel kann mehrere Zeilen haben (mehrere Materialien).
               Kundennr leer = gilt fuer alle Kunden.
* Lieferanten: Name | E-Mail | Anrede
"""

import math
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from .models import Auftrag, Lieferant, Materialbedarf

KUNDEN_SPALTEN = ["Kundennr", "Name", "Suchbegriffe"]
ARTIKEL_SPALTEN = [
    "Kundennr", "Artikel-Nr. Kunde", "Artikel-Nr.", "Bezeichnung", "Material",
    "Materialmenge je Stück", "Einheit", "Zuschlag %", "Lieferant",
]
LIEFERANTEN_SPALTEN = ["Name", "E-Mail", "Anrede"]


@dataclass
class Kunde:
    kundennr: str
    name: str
    suchbegriffe: list[str] = field(default_factory=list)


@dataclass
class ArtikelMaterial:
    kundennr: str
    kunden_artikelnr: str
    artikelnr: str
    bezeichnung: str
    material: str
    menge_je_stueck: float
    einheit: str
    zuschlag_prozent: float
    lieferant: str


def _norm(value) -> str:
    return " ".join(str(value or "").split()).lower()


def _artikel_key(value) -> str:
    """Artikelnummern unabhaengig von Leerzeichen/Bindestrichen/Punkten vergleichen."""
    return "".join(ch for ch in str(value or "").lower() if ch.isalnum())


def _to_float(value, default=0.0) -> float:
    if value is None or value == "":
        return default
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).replace(".", "").replace(",", ".")) if "," in str(value) \
            else float(value)
    except ValueError:
        return default


def _read_sheet(workbook, name: str) -> list[dict]:
    if name not in workbook.sheetnames:
        return []
    rows = list(workbook[name].iter_rows(values_only=True))
    if not rows:
        return []
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    result = []
    for row in rows[1:]:
        if all(v is None or str(v).strip() == "" for v in row):
            continue
        result.append({header[i]: row[i] for i in range(min(len(header), len(row)))})
    return result


def create_template(path: str) -> None:
    """Legt eine leere Stammdaten-Datei mit Beispielzeilen an."""
    workbook = Workbook()
    sheets = [
        ("Kunden", KUNDEN_SPALTEN, [["10001", "Musterkunde GmbH", "musterkunde.de; Musterkunde"]]),
        ("Artikel", ARTIKEL_SPALTEN, [
            ["10001", "MK-4711", "UTS-100", "Halter links", "DC04 1,5 mm Blech 1250x2500",
             0.05, "Tafel", 5, "Stahlhandel Beispiel GmbH"],
        ]),
        ("Lieferanten", LIEFERANTEN_SPALTEN, [
            ["Stahlhandel Beispiel GmbH", "einkauf@stahlhandel-beispiel.de",
             "Sehr geehrte Damen und Herren,"],
        ]),
    ]
    workbook.remove(workbook.active)
    for name, header, examples in sheets:
        sheet = workbook.create_sheet(name)
        sheet.append(header)
        for example in examples:
            sheet.append(example)
        for index in range(1, len(header) + 1):
            sheet.column_dimensions[get_column_letter(index)].width = 24
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


class Stammdaten:
    def __init__(self, kunden=None, artikel=None, lieferanten=None):
        self.kunden: list[Kunde] = kunden or []
        self.artikel: list[ArtikelMaterial] = artikel or []
        self.lieferanten: dict[str, Lieferant] = lieferanten or {}

    @classmethod
    def load(cls, path: str) -> "Stammdaten":
        if not Path(path).exists():
            create_template(path)
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            kunden = [
                Kunde(
                    kundennr=str(r.get("Kundennr") or "").strip(),
                    name=str(r.get("Name") or "").strip(),
                    suchbegriffe=[s.strip() for s in str(r.get("Suchbegriffe") or "").split(";")
                                  if s.strip()],
                )
                for r in _read_sheet(workbook, "Kunden")
            ]
            artikel = [
                ArtikelMaterial(
                    kundennr=str(r.get("Kundennr") or "").strip(),
                    kunden_artikelnr=str(r.get("Artikel-Nr. Kunde") or "").strip(),
                    artikelnr=str(r.get("Artikel-Nr.") or "").strip(),
                    bezeichnung=str(r.get("Bezeichnung") or "").strip(),
                    material=str(r.get("Material") or "").strip(),
                    menge_je_stueck=_to_float(r.get("Materialmenge je Stück"), 0.0),
                    einheit=str(r.get("Einheit") or "").strip(),
                    zuschlag_prozent=_to_float(r.get("Zuschlag %"), 0.0),
                    lieferant=str(r.get("Lieferant") or "").strip(),
                )
                for r in _read_sheet(workbook, "Artikel")
            ]
            lieferanten = {}
            for r in _read_sheet(workbook, "Lieferanten"):
                name = str(r.get("Name") or "").strip()
                if name:
                    lieferanten[_norm(name)] = Lieferant(
                        name=name,
                        email=str(r.get("E-Mail") or "").strip(),
                        anrede=str(r.get("Anrede") or "").strip()
                        or "Sehr geehrte Damen und Herren,",
                    )
        finally:
            workbook.close()
        return cls(kunden, artikel, lieferanten)

    # --- Kunden -----------------------------------------------------------------
    def finde_kunde(self, text: str, absender_email: str = "") -> Kunde | None:
        """Erkennt den Kunden an Mail-Domain des Absenders oder an Suchbegriffen im Text."""
        domain = absender_email.split("@")[-1].lower() if "@" in absender_email else ""
        haystack = _norm(text)
        for kunde in self.kunden:
            for begriff in kunde.suchbegriffe:
                b = begriff.lower()
                if domain and (domain == b or domain.endswith("." + b)):
                    return kunde
        for kunde in self.kunden:
            for begriff in kunde.suchbegriffe + [kunde.name]:
                if begriff and _norm(begriff) in haystack:
                    return kunde
        return None

    # --- Artikel / Material -----------------------------------------------------
    def materialien_fuer(self, kunden_artikelnr: str, kundennr: str = "",
                         artikelnr: str = "") -> list[ArtikelMaterial]:
        keys = {k for k in (_artikel_key(kunden_artikelnr), _artikel_key(artikelnr)) if k}
        if not keys:
            return []
        treffer = [a for a in self.artikel
                   if _artikel_key(a.kunden_artikelnr) in keys or _artikel_key(a.artikelnr) in keys]
        passend = [a for a in treffer if a.kundennr and a.kundennr == kundennr]
        return passend or [a for a in treffer if not a.kundennr] or treffer

    def ergaenze_artikel(self, auftrag: Auftrag) -> None:
        """Traegt die eigene Artikelnummer (und ggf. Bezeichnung) in die Positionen ein."""
        for position in auftrag.positionen:
            materialien = self.materialien_fuer(
                position.kunden_artikelnr, auftrag.kundennr, position.artikelnr
            )
            if materialien:
                position.artikelnr = position.artikelnr or materialien[0].artikelnr
                position.bezeichnung = position.bezeichnung or materialien[0].bezeichnung

    def materialbedarf(self, auftrag: Auftrag, vorlauf_tage: int = 0) -> tuple[
            list[Materialbedarf], list[str]]:
        """Berechnet das zu bestellende Material. Liefert (Bedarf, Warnungen)."""
        from datetime import timedelta

        bedarf: list[Materialbedarf] = []
        warnungen: list[str] = []
        for position in auftrag.positionen:
            materialien = self.materialien_fuer(
                position.kunden_artikelnr, auftrag.kundennr, position.artikelnr
            )
            nr = position.kunden_artikelnr or position.artikelnr or position.bezeichnung
            if not materialien:
                warnungen.append(f"Pos. {position.pos} ({nr}): Artikel nicht im Artikelstamm – "
                                 "Material bitte manuell ergänzen.")
                continue
            termin = position.liefertermin or auftrag.liefertermin
            benoetigt = termin - timedelta(days=vorlauf_tage) if termin else None
            for m in materialien:
                if not m.material:
                    continue
                menge = (position.menge or 0) * (m.menge_je_stueck or 0)
                menge *= 1 + (m.zuschlag_prozent or 0) / 100
                if m.einheit.lower() in {"stk", "stück", "tafel", "tafeln", "stange", "stangen",
                                         "rolle", "rollen", "coil"}:
                    menge = math.ceil(round(menge, 6))
                else:
                    menge = round(menge, 3)
                hinweis = ""
                if not m.menge_je_stueck:
                    hinweis = "Materialmenge je Stück fehlt im Artikelstamm"
                    warnungen.append(f"Pos. {position.pos} ({nr}): {hinweis}.")
                if not m.lieferant:
                    warnungen.append(f"Pos. {position.pos} ({nr}): kein Lieferant für "
                                     f"'{m.material}' hinterlegt.")
                bedarf.append(Materialbedarf(
                    material=m.material, menge=menge, einheit=m.einheit,
                    lieferant=m.lieferant, auftragsnr=auftrag.auftragsnr, kunde=auftrag.kunde,
                    artikelnr=position.artikelnr or m.artikelnr, benoetigt_bis=benoetigt,
                    hinweis=hinweis,
                ))
        return bedarf, warnungen

    def lieferant(self, name: str) -> Lieferant:
        return self.lieferanten.get(_norm(name)) or Lieferant(name=name)
