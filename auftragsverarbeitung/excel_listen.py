"""Traegt Auftraege in die Auftragsbestandsliste und Material in die Bestellliste ein.

Die Listen behalten ihren bestehenden Aufbau: Das Programm sucht in den ersten
Zeilen die Kopfzeile, ordnet die Spalten anhand der Ueberschriften zu (siehe
Spaltenzuordnung in den Einstellungen) und haengt neue Zeilen unter dem letzten
Eintrag an. Formatierungen der Zeile darueber werden uebernommen.
"""

from copy import copy
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from .models import Auftrag, Materialbedarf

HEADER_SUCHZEILEN = 15


class ListenError(RuntimeError):
    pass


def _norm(value) -> str:
    return " ".join(str(value or "").replace("\n", " ").split()).lower().rstrip(".:")


def _sheet(workbook, blatt: str):
    if blatt:
        if blatt not in workbook.sheetnames:
            raise ListenError(f"Blatt '{blatt}' nicht gefunden. Vorhanden: "
                              f"{', '.join(workbook.sheetnames)}")
        return workbook[blatt]
    return workbook.worksheets[0]


def _finde_kopfzeile(sheet, spalten: dict[str, str]) -> tuple[int, dict[str, int]]:
    """Liefert (Zeilennummer der Kopfzeile, {feld: Spaltennummer})."""
    gesucht = {_norm(h): feld for feld, h in spalten.items() if h}
    beste = (0, {})
    max_row = min(HEADER_SUCHZEILEN, sheet.max_row or HEADER_SUCHZEILEN)
    for zeile, row in enumerate(sheet.iter_rows(min_row=1, max_row=max_row, values_only=True),
                                start=1):
        zuordnung = {}
        for spalte, value in enumerate(row, start=1):
            feld = gesucht.get(_norm(value))
            if feld and feld not in zuordnung:
                zuordnung[feld] = spalte
        if len(zuordnung) > len(beste[1]):
            beste = (zeile, zuordnung)
    if len(beste[1]) < 2:
        raise ListenError(
            f"In '{sheet.title}' wurde keine passende Kopfzeile gefunden. Bitte in den "
            "Einstellungen die Spaltenüberschriften an die Liste anpassen.\n"
            f"Erwartet z.B.: {', '.join(list(spalten.values())[:5])}"
        )
    return beste


def _letzte_zeile(sheet, kopfzeile: int, spalten: list[int]) -> int:
    letzte = kopfzeile
    for zeile, row in enumerate(sheet.iter_rows(min_row=kopfzeile + 1, values_only=True),
                                start=kopfzeile + 1):
        if any(row[c - 1] not in (None, "") for c in spalten if c - 1 < len(row)):
            letzte = zeile
    return letzte


def _neue_datei(path: Path, spalten: dict[str, str], blatt: str) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = blatt or path.stem[:31]
    sheet.append(list(spalten.values()))
    for index in range(1, len(spalten) + 1):
        sheet.column_dimensions[get_column_letter(index)].width = 18
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def zeilen_anhaengen(pfad: str, blatt: str, spalten: dict[str, str], zeilen: list[dict]) -> int:
    """Haengt Zeilen an eine bestehende Liste an. Gibt die Anzahl geschriebener Zeilen zurueck."""
    path = Path(pfad)
    if not path.exists():
        _neue_datei(path, spalten, blatt)

    keep_vba = path.suffix.lower() == ".xlsm"
    workbook = load_workbook(path, keep_vba=keep_vba)
    sheet = _sheet(workbook, blatt)
    kopfzeile, zuordnung = _finde_kopfzeile(sheet, spalten)
    ziel = _letzte_zeile(sheet, kopfzeile, list(zuordnung.values())) + 1
    vorlage = ziel - 1 if ziel - 1 > kopfzeile else None

    for werte in zeilen:
        for feld, spalte in zuordnung.items():
            cell = sheet.cell(row=ziel, column=spalte)
            wert = werte.get(feld)
            if wert is not None and wert != "":
                cell.value = wert
            if vorlage:
                quelle = sheet.cell(row=vorlage, column=spalte)
                if quelle.has_style:
                    cell._style = copy(quelle._style)
            if isinstance(wert, date):
                cell.number_format = "DD.MM.YYYY"
        ziel += 1

    try:
        workbook.save(path)
    except PermissionError as exc:
        raise PermissionError(
            f"Die Datei '{path.name}' ist geöffnet (z.B. in Excel) und kann nicht "
            "gespeichert werden. Bitte schließen und erneut versuchen."
        ) from exc
    return len(zeilen)


def auftragsbestand_zeilen(auftrag: Auftrag, eingang: date | None = None) -> list[dict]:
    eingang = eingang or date.today()
    zeilen = []
    for p in auftrag.positionen:
        gesamt = round(p.menge * p.einzelpreis, 2) if p.menge and p.einzelpreis else None
        zeilen.append({
            "auftragsnr": auftrag.auftragsnr, "eingang": eingang, "kunde": auftrag.kunde,
            "kundennr": auftrag.kundennr, "bestellnummer": auftrag.bestellnummer,
            "bestelldatum": auftrag.bestelldatum, "pos": p.pos, "artikelnr": p.artikelnr,
            "kunden_artikelnr": p.kunden_artikelnr, "bezeichnung": p.bezeichnung,
            "menge": p.menge, "einheit": p.einheit, "einzelpreis": p.einzelpreis,
            "gesamtpreis": gesamt, "liefertermin": p.liefertermin or auftrag.liefertermin,
            "status": "offen",
        })
    return zeilen


def bestellliste_zeilen(bedarf: list[Materialbedarf], datum: date | None = None) -> list[dict]:
    datum = datum or date.today()
    return [{
        "datum": datum, "auftragsnr": b.auftragsnr, "kunde": b.kunde, "artikelnr": b.artikelnr,
        "material": b.material, "menge": b.menge, "einheit": b.einheit, "lieferant": b.lieferant,
        "benoetigt_bis": b.benoetigt_bis, "status": "Anfrage vorbereitet", "hinweis": b.hinweis,
    } for b in bedarf]


def auftrag_schon_vorhanden(pfad: str, blatt: str, spalten: dict[str, str], auftrag: Auftrag) -> bool:
    """Prueft, ob die Kunden-Bestellnummer bereits in der Auftragsbestandsliste steht."""
    path = Path(pfad)
    if not auftrag.bestellnummer or not path.exists():
        return False
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = _sheet(workbook, blatt)
        kopfzeile, zuordnung = _finde_kopfzeile(sheet, spalten)
        spalte = zuordnung.get("bestellnummer")
        if not spalte:
            return False
        ziel = _norm(auftrag.bestellnummer)
        kunde_spalte = zuordnung.get("kunde")
        for row in sheet.iter_rows(min_row=kopfzeile + 1, values_only=True):
            if spalte - 1 < len(row) and _norm(row[spalte - 1]) == ziel:
                if not kunde_spalte or not auftrag.kunde or \
                        _norm(row[kunde_spalte - 1]) == _norm(auftrag.kunde):
                    return True
        return False
    finally:
        workbook.close()
