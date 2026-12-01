"""Datenstrukturen fuer Kundenauftraege und Materialbedarf."""

from dataclasses import dataclass, field
from datetime import date


@dataclass
class Position:
    """Eine Auftragsposition, wie sie im Kundenauftrag steht."""

    pos: str = ""
    kunden_artikelnr: str = ""  # Artikel-/Zeichnungsnummer des Kunden
    bezeichnung: str = ""
    menge: float | None = None
    einheit: str = "Stk"
    einzelpreis: float | None = None
    liefertermin: date | None = None
    # Wird ueber den Artikelstamm ergaenzt:
    artikelnr: str = ""  # eigene Artikelnummer (wie in DATEV)


@dataclass
class Auftrag:
    """Kopfdaten und Positionen eines Kundenauftrags."""

    kunde: str = ""
    kundennr: str = ""  # Kundennummer in DATEV (aus dem Kundenstamm)
    kunden_email: str = ""
    bestellnummer: str = ""  # Bestellnummer des Kunden
    bestelldatum: date | None = None
    liefertermin: date | None = None
    auftragsnr: str = ""  # eigene Auftragsnummer (aus DATEV oder fortlaufend)
    quelle: str = ""  # Dateiname / Betreff der E-Mail
    positionen: list[Position] = field(default_factory=list)

    @property
    def gesamtwert(self) -> float | None:
        werte = [p.menge * p.einzelpreis for p in self.positionen
                 if p.menge is not None and p.einzelpreis is not None]
        return round(sum(werte), 2) if werte else None


@dataclass
class Materialbedarf:
    """Ein zu bestellendes Material, abgeleitet aus einer Auftragsposition."""

    material: str
    menge: float
    einheit: str
    lieferant: str
    auftragsnr: str = ""
    kunde: str = ""
    artikelnr: str = ""
    benoetigt_bis: date | None = None
    hinweis: str = ""


@dataclass
class Lieferant:
    name: str
    email: str = ""
    anrede: str = "Sehr geehrte Damen und Herren,"
