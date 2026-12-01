"""Bereitet Bestell-/Anfrage-Mails an die Lieferanten vor.

Pro Lieferant wird eine Mail mit allen benoetigten Materialien erstellt und als
Entwurf in Outlook abgelegt (Ordner "Entwuerfe"). Versendet wird nichts - die
Mails werden vorher geprueft und von Hand abgeschickt. Ohne Outlook (z.B. auf
einem anderen Rechner) wird stattdessen je Lieferant eine .eml-Datei gespeichert,
die per Doppelklick im Mailprogramm geoeffnet werden kann.
"""

import re
from collections import OrderedDict
from dataclasses import dataclass
from datetime import date
from email.message import EmailMessage
from pathlib import Path

from .models import Lieferant, Materialbedarf


@dataclass
class MailEntwurf:
    lieferant: str
    an: str
    betreff: str
    text: str


def _fmt_menge(menge: float) -> str:
    if float(menge).is_integer():
        return str(int(menge))
    return f"{menge:.3f}".rstrip("0").rstrip(".").replace(".", ",")


def entwuerfe_erstellen(bedarf: list[Materialbedarf], lieferanten, config: dict) -> list[MailEntwurf]:
    """Gruppiert den Materialbedarf nach Lieferant und erzeugt je einen Mailentwurf.

    ``lieferanten`` ist eine Funktion name -> Lieferant (z.B. Stammdaten.lieferant).
    """
    gruppen: "OrderedDict[str, list[Materialbedarf]]" = OrderedDict()
    for b in bedarf:
        gruppen.setdefault(b.lieferant or "(ohne Lieferant)", []).append(b)

    entwuerfe = []
    for name, eintraege in gruppen.items():
        lieferant: Lieferant = lieferanten(name)
        # Gleiches Material zusammenfassen
        summen: "OrderedDict[tuple[str, str], float]" = OrderedDict()
        for e in eintraege:
            key = (e.material, e.einheit)
            summen[key] = summen.get(key, 0) + e.menge
        positionen = "\n".join(
            f"  {i}. {_fmt_menge(menge)} {einheit}  {material}".rstrip()
            for i, ((material, einheit), menge) in enumerate(summen.items(), start=1)
        )
        termine = [e.benoetigt_bis for e in eintraege if e.benoetigt_bis]
        termin = min(termine).strftime("%d.%m.%Y") if termine else "nach Absprache"
        referenz = ", ".join(OrderedDict.fromkeys(e.auftragsnr for e in eintraege if e.auftragsnr))
        werte = {
            "anrede": lieferant.anrede, "positionen": positionen, "benoetigt_bis": termin,
            "referenz": referenz or "-", "lieferant": lieferant.name,
            "datum": date.today().strftime("%d.%m.%Y"),
        }
        entwuerfe.append(MailEntwurf(
            lieferant=lieferant.name, an=lieferant.email,
            betreff=config["mail_betreff"].format(**werte),
            text=config["mail_vorlage"].format(**werte),
        ))
    return entwuerfe


def outlook_entwurf(entwurf: MailEntwurf) -> None:  # pragma: no cover - nur unter Windows
    import win32com.client  # type: ignore

    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)  # olMailItem
    mail.To = entwurf.an
    mail.Subject = entwurf.betreff
    # Erst anzeigen-unsichtbar initialisieren, damit Outlook die Standard-Signatur einfuegt.
    mail.GetInspector
    signatur_html = mail.HTMLBody or ""
    text_html = (entwurf.text.replace("&", "&amp;").replace("<", "&lt;")
                 .replace(">", "&gt;").replace("\n", "<br>"))
    body_tag = re.search(r"<body[^>]*>", signatur_html, re.IGNORECASE)
    if body_tag:
        pos = body_tag.end()
        mail.HTMLBody = (signatur_html[:pos] + f"<div style='font-family:Calibri,Arial;"
                         f"font-size:11pt'>{text_html}</div>" + signatur_html[pos:])
    else:
        mail.Body = entwurf.text
    mail.Save()  # landet im Ordner "Entwuerfe"


def eml_speichern(entwurf: MailEntwurf, ordner: str) -> Path:
    message = EmailMessage()
    message["To"] = entwurf.an
    message["Subject"] = entwurf.betreff
    message["X-Unsent"] = "1"  # Outlook oeffnet die Datei als neuen, sendbaren Entwurf
    message.set_content(entwurf.text)
    name = re.sub(r"[^A-Za-z0-9_\-]", "_", f"Anfrage_{entwurf.lieferant}")[:80] + ".eml"
    path = Path(ordner) / name
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(bytes(message))
    return path


def entwurf_ablegen(entwurf: MailEntwurf, ordner: str) -> str:
    """Legt den Entwurf in Outlook an, sonst als .eml-Datei. Liefert eine Beschreibung."""
    try:
        outlook_entwurf(entwurf)
        return f"Outlook-Entwurf an {entwurf.lieferant} ({entwurf.an or 'ohne Adresse'})"
    except Exception:
        path = eml_speichern(entwurf, ordner)
        return f"Mail-Datei für {entwurf.lieferant}: {path}"
