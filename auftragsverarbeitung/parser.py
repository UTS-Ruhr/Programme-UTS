"""Erkennt Kopfdaten und Positionen in einem Kundenauftrag (Mailtext oder PDF-Text).

Kundenbestellungen sehen je nach Kunde unterschiedlich aus. Die Erkennung arbeitet
deshalb zweistufig:

1. Allgemeine Muster (Schluesselwoerter wie "Bestellnummer", "Liefertermin" und
   Tabellenzeilen der Form "Pos  Artikel  Bezeichnung  Menge  Einheit  Preis").
2. Abgleich mit dem Artikelstamm: Jede bekannte Artikelnummer des Kunden, die im
   Text vorkommt, wird als Position erkannt - auch wenn das Layout ungewoehnlich ist.

Das Ergebnis ist ein Vorschlag, den der Anwender in der Kontrollmaske prueft.
"""

import re
from datetime import date

from .models import Auftrag, Position

_DATE = r"(\d{1,2})\s*\.\s*(\d{1,2})\s*\.\s*(\d{2,4})"
_ISO_DATE = r"(\d{4})-(\d{2})-(\d{2})"
_NUMBER = r"\d{1,3}(?:\.\d{3})*(?:,\d+)?|\d+(?:[.,]\d+)?"
_EINHEITEN = (r"Stk\.?|Stck\.?|St\.?|Stück|STK|ST|PCE|PCS|pcs|Pc\.?|Stueck|"
              r"kg|KG|m|lfm|Satz|VE|EA")

_EINHEIT_NORMAL = {
    "stk": "Stk", "stck": "Stk", "st": "Stk", "stück": "Stk", "stueck": "Stk",
    "pce": "Stk", "pcs": "Stk", "pc": "Stk", "ea": "Stk",
    "kg": "kg", "m": "m", "lfm": "m", "satz": "Satz", "ve": "VE",
}


def to_number(raw: str) -> float | None:
    """'1.250,50' -> 1250.5 ; '1250.5' -> 1250.5 ; '1.000' -> 1000."""
    raw = (raw or "").strip()
    if not raw:
        return None
    if "," in raw:
        raw = raw.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(?:\.\d{3})+", raw):
        raw = raw.replace(".", "")
    try:
        return float(raw)
    except ValueError:
        return None


def to_date(text: str) -> date | None:
    match = re.search(_DATE, text or "")
    if match:
        d, m, y = (int(x) for x in match.groups())
        if y < 100:
            y += 2000
        try:
            return date(y, m, d)
        except ValueError:
            return None
    match = re.search(_ISO_DATE, text or "")
    if match:
        try:
            return date(*(int(x) for x in match.groups()))
        except ValueError:
            return None
    # KW-Angaben ("KW 12/2027" oder "KW12 2027") -> Freitag der Woche
    match = re.search(r"KW\s*(\d{1,2})\s*[/.\-\s]\s*(\d{2,4})", text or "", re.IGNORECASE)
    if match:
        week, year = int(match.group(1)), int(match.group(2))
        if year < 100:
            year += 2000
        try:
            return date.fromisocalendar(year, week, 5)
        except ValueError:
            return None
    return None


def _labeled(text: str, labels: list[str], value: str) -> re.Match | None:
    for label in labels:
        match = re.search(rf"{label}\s*[:.#]?\s*(?:Nr\.?|No\.?)?\s*[:.]?\s*{value}",
                          text, re.IGNORECASE)
        if match:
            return match
    return None


def extract_bestellnummer(text: str, betreff: str = "") -> str:
    labels = [
        r"Bestell(?:ungs)?[\s\-]?(?:nummer|nr\.?)", r"Bestellung", r"Best\.?[\s\-]?Nr\.?",
        r"Einkaufs(?:beleg|bestellung)", r"Purchase\s+Order(?:\s+No\.?)?", r"\bPO\b",
        r"Order\s+(?:No\.?|Number)", r"Abruf(?:nummer|[\s\-]?Nr\.?)?",
    ]
    value = r"([A-Z0-9][A-Z0-9\-/\.]{2,24})"
    for source in (betreff, text):
        match = _labeled(source, labels, value)
        if match and re.search(r"\d", match.group(1)):
            return match.group(1).rstrip(".")
    return ""


def extract_bestelldatum(text: str) -> date | None:
    match = _labeled(text, [r"Bestell[\s\-]?datum", r"Belegdatum", r"Order\s+Date",
                            r"\bDatum\b", r"\bDate\b"],
                     rf"({_DATE}|{_ISO_DATE})")
    if not match:
        # "Bestellung 4500123456 vom 20.11.2026"
        match = re.search(rf"\bvom\s+({_DATE})", text, re.IGNORECASE)
    return to_date(match.group(1)) if match else None


def extract_liefertermin(text: str) -> date | None:
    labels = [r"Liefer[\s\-]?termin", r"Liefer[\s\-]?datum", r"Wunsch(?:liefer)?termin",
              r"Anliefer(?:ung|termin|datum)", r"Delivery\s+Date", r"liefern\s+bis",
              r"benötigt\s+(?:bis|zum|am)", r"Termin"]
    match = _labeled(text, labels, rf"((?:bis\s+)?(?:{_DATE}|{_ISO_DATE}|KW\s*\d{{1,2}}\s*[/.\-\s]\s*\d{{2,4}}))")
    return to_date(match.group(1)) if match else None


# Tabellenzeile: Pos  Artikelnr  Bezeichnung  Menge Einheit  [Einzelpreis]  [Gesamt]
_POS_ZEILE = re.compile(
    rf"^\s*(?P<pos>\d{{1,4}})[.)]?\s+"
    rf"(?P<artikel>[A-Za-z0-9][A-Za-z0-9\-./_]*\d[A-Za-z0-9\-./_]*)\s+"
    rf"(?P<bez>.*?)\s*"
    rf"(?P<menge>{_NUMBER})\s*(?P<einheit>{_EINHEITEN})(?![A-Za-zäöü])"
    rf"(?P<rest>.*)$",
)
# Variante: Menge steht vor der Artikelnummer ("10 Stk  MK-4711  Halter links")
_MENGE_ZUERST = re.compile(
    rf"^\s*(?:(?P<pos>\d{{1,4}})[.)]\s+)?(?P<menge>{_NUMBER})\s*(?P<einheit>{_EINHEITEN})\s+"
    rf"(?:x\s+)?(?P<artikel>[A-Za-z0-9][A-Za-z0-9\-./_]*\d[A-Za-z0-9\-./_]*)\s*(?P<bez>.*?)"
    rf"(?P<rest>\s{{2,}}.*)?$",
)
_PREIS = re.compile(r"(\d{1,3}(?:\.\d{3})*,\d{2,4}|\d+\.\d{2,4})(?!\d)")


def _einheit(raw: str) -> str:
    return _EINHEIT_NORMAL.get(raw.lower().rstrip("."), raw)


def _position_aus_match(match: re.Match, fallback_pos: int) -> Position | None:
    menge = to_number(match.group("menge"))
    if not menge:
        return None
    rest = match.group("rest") or ""
    preise = [to_number(p) for p in _PREIS.findall(rest)]
    preise = [p for p in preise if p is not None]
    einzelpreis = None
    if preise:
        # Bei zwei Betraegen ist der erste i.d.R. der Einzelpreis, der zweite der Gesamtpreis.
        einzelpreis = preise[0]
        if len(preise) >= 2 and abs(preise[0] - menge * preise[1]) < 0.02 and preise[0] > preise[1]:
            einzelpreis = preise[1]
    bez = re.sub(r"\s{2,}", " ", (match.group("bez") or "").strip(" -|\t"))
    return Position(
        pos=match.group("pos") or str(fallback_pos),
        kunden_artikelnr=match.group("artikel").rstrip("."),
        bezeichnung=bez,
        menge=menge,
        einheit=_einheit(match.group("einheit")),
        einzelpreis=einzelpreis,
        liefertermin=to_date(rest),
    )


def extract_positionen(text: str, bekannte_artikel: list[str] | None = None) -> list[Position]:
    positionen: list[Position] = []
    gesehen: set[str] = set()
    zeilen = [z.replace("\t", "  ") for z in text.splitlines()]

    for zeile in zeilen:
        match = _POS_ZEILE.match(zeile) or _MENGE_ZUERST.match(zeile)
        if not match:
            continue
        # Datumszeilen ("12.03.2027 ...") und Adresszeilen nicht als Position werten.
        if re.match(rf"\s*{_DATE}", zeile):
            continue
        position = _position_aus_match(match, len(positionen) + 1)
        if position:
            key = position.kunden_artikelnr.lower()
            if key in gesehen:
                continue
            gesehen.add(key)
            positionen.append(position)

    # Zweite Stufe: bekannte Artikelnummern aus dem Artikelstamm suchen.
    for artikel in bekannte_artikel or []:
        if not artikel or artikel.lower() in gesehen:
            continue
        pattern = re.compile(rf"(?<![A-Za-z0-9]){re.escape(artikel)}(?![A-Za-z0-9])", re.I)
        for index, zeile in enumerate(zeilen):
            if not pattern.search(zeile):
                continue
            # Menge in derselben oder der naechsten Zeile suchen.
            umgebung = zeile + "  " + (zeilen[index + 1] if index + 1 < len(zeilen) else "")
            menge_match = re.search(rf"({_NUMBER})\s*({_EINHEITEN})(?![A-Za-zäöü])", umgebung)
            preis = _PREIS.findall(umgebung[menge_match.end():]) if menge_match else []
            positionen.append(Position(
                pos=str(len(positionen) + 1),
                kunden_artikelnr=artikel,
                menge=to_number(menge_match.group(1)) if menge_match else None,
                einheit=_einheit(menge_match.group(2)) if menge_match else "Stk",
                einzelpreis=to_number(preis[0]) if preis else None,
                liefertermin=to_date(umgebung),
            ))
            gesehen.add(artikel.lower())
            break
    return positionen


def parse_auftrag(text: str, betreff: str = "", bekannte_artikel: list[str] | None = None) -> Auftrag:
    return Auftrag(
        bestellnummer=extract_bestellnummer(text, betreff),
        bestelldatum=extract_bestelldatum(text),
        liefertermin=extract_liefertermin(text),
        positionen=extract_positionen(text, bekannte_artikel),
    )
