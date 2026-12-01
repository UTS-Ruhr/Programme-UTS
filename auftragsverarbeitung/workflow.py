"""Gesamtablauf: Auftrag erkennen -> DATEV -> Auftragsbestand -> Bestellliste -> Lieferanten-Mails."""

from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from . import config as cfg
from . import datev_export, excel_listen, mail
from .eingang import Eingang
from .models import Auftrag, Materialbedarf
from .parser import parse_auftrag
from .stammdaten import Stammdaten

SCHRITTE = ["datev", "auftragsbestand", "bestellliste", "mails"]


def naechste_auftragsnr(config: dict) -> str:
    return config["auftragsnr_format"].format(
        jahr=date.today().year, nr=int(config.get("naechste_auftragsnr", 1))
    )


def _ist_eigene_firma(text: str, config: dict) -> bool:
    return any(h in text.lower() for h in config.get("eigene_firma", []))


def auftrag_erkennen(eingang: Eingang, stammdaten: Stammdaten, config: dict) -> Auftrag:
    absender = "" if _ist_eigene_firma(eingang.absender, config) else eingang.absender
    kunde = stammdaten.finde_kunde(eingang.text + "\n" + eingang.betreff, absender)
    bekannte = [a.kunden_artikelnr for a in stammdaten.artikel
                if a.kunden_artikelnr and (not kunde or not a.kundennr or a.kundennr == kunde.kundennr)]
    auftrag = parse_auftrag(eingang.text, eingang.betreff, bekannte)
    auftrag.quelle = eingang.quelle
    auftrag.kunden_email = absender
    if kunde:
        auftrag.kunde, auftrag.kundennr = kunde.name, kunde.kundennr
    auftrag.auftragsnr = naechste_auftragsnr(config)
    stammdaten.ergaenze_artikel(auftrag)
    return auftrag


@dataclass
class Ergebnis:
    meldungen: list[str] = field(default_factory=list)
    warnungen: list[str] = field(default_factory=list)
    fehler: list[str] = field(default_factory=list)
    bedarf: list[Materialbedarf] = field(default_factory=list)
    entwuerfe: list[mail.MailEntwurf] = field(default_factory=list)


def pruefen(auftrag: Auftrag) -> list[str]:
    """Pflichtangaben pruefen, bevor irgendetwas geschrieben wird."""
    probleme = []
    if not auftrag.kunde:
        probleme.append("Kunde fehlt.")
    if not auftrag.positionen:
        probleme.append("Keine Positionen erkannt.")
    for p in auftrag.positionen:
        if not p.menge:
            probleme.append(f"Pos. {p.pos}: Menge fehlt.")
        if not (p.artikelnr or p.kunden_artikelnr):
            probleme.append(f"Pos. {p.pos}: Artikelnummer fehlt.")
    return probleme


def verarbeiten(auftrag: Auftrag, stammdaten: Stammdaten, config: dict,
                schritte: list[str] | None = None, mail_ablegen=mail.entwurf_ablegen) -> Ergebnis:
    schritte = schritte or SCHRITTE
    ergebnis = Ergebnis()
    export_ordner = config["export_ordner"]

    if "datev" in schritte:
        try:
            path = datev_export.schreibe_csv(auftrag, export_ordner)
            ergebnis.meldungen.append(f"DATEV-Übergabedatei erstellt: {path}")
        except OSError as exc:
            ergebnis.fehler.append(f"DATEV-Datei: {exc}")

    if "auftragsbestand" in schritte:
        try:
            if excel_listen.auftrag_schon_vorhanden(
                    config["auftragsbestand_path"], config["auftragsbestand_blatt"],
                    config["auftragsbestand_spalten"], auftrag):
                ergebnis.warnungen.append(
                    f"Bestellnummer {auftrag.bestellnummer} steht bereits in der "
                    "Auftragsbestandsliste – nicht erneut eingetragen.")
            else:
                n = excel_listen.zeilen_anhaengen(
                    config["auftragsbestand_path"], config["auftragsbestand_blatt"],
                    config["auftragsbestand_spalten"], excel_listen.auftragsbestand_zeilen(auftrag))
                ergebnis.meldungen.append(
                    f"Auftragsbestandsliste: {n} Position(en) eingetragen "
                    f"({Path(config['auftragsbestand_path']).name}).")
        except (excel_listen.ListenError, PermissionError, OSError) as exc:
            ergebnis.fehler.append(f"Auftragsbestandsliste: {exc}")

    if "bestellliste" in schritte or "mails" in schritte:
        bedarf, warnungen = stammdaten.materialbedarf(
            auftrag, int(config.get("material_vorlauf_tage", 0)))
        ergebnis.bedarf = bedarf
        ergebnis.warnungen.extend(warnungen)

    if "bestellliste" in schritte and ergebnis.bedarf:
        try:
            n = excel_listen.zeilen_anhaengen(
                config["bestellliste_path"], config["bestellliste_blatt"],
                config["bestellliste_spalten"], excel_listen.bestellliste_zeilen(ergebnis.bedarf))
            ergebnis.meldungen.append(
                f"Bestellliste: {n} Material-Zeile(n) eingetragen "
                f"({Path(config['bestellliste_path']).name}).")
        except (excel_listen.ListenError, PermissionError, OSError) as exc:
            ergebnis.fehler.append(f"Bestellliste: {exc}")

    if "mails" in schritte and ergebnis.bedarf:
        ergebnis.entwuerfe = mail.entwuerfe_erstellen(ergebnis.bedarf, stammdaten.lieferant, config)
        for entwurf in ergebnis.entwuerfe:
            if not entwurf.an:
                ergebnis.warnungen.append(
                    f"Keine E-Mail-Adresse für Lieferant '{entwurf.lieferant}' hinterlegt.")
            try:
                ergebnis.meldungen.append(mail_ablegen(entwurf, export_ordner))
            except OSError as exc:
                ergebnis.fehler.append(f"Mail an {entwurf.lieferant}: {exc}")

    if not ergebnis.fehler:
        # Auftragsnummer nur weiterzaehlen, wenn sie tatsaechlich verwendet wurde.
        if auftrag.auftragsnr == naechste_auftragsnr(config):
            config["naechste_auftragsnr"] = int(config.get("naechste_auftragsnr", 1)) + 1
            cfg.save_config(config)
    return ergebnis
