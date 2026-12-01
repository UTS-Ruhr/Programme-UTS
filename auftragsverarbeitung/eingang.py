"""Liest Kundenauftraege ein: PDF, E-Mail-Datei (.eml/.msg) oder die in Outlook markierte Mail.

Ergebnis ist immer ein ``Eingang`` mit dem gesamten Text (Mailtext + Text aller
PDF-Anhaenge), dem Absender und dem Betreff. Die eigentliche Erkennung von
Bestellnummer, Positionen usw. macht anschliessend ``parser.py``.
"""

import email
import email.policy
import email.utils
import html
import re
import tempfile
from dataclasses import dataclass, field
from pathlib import Path


@dataclass
class Eingang:
    text: str
    absender: str = ""
    betreff: str = ""
    quelle: str = ""
    anhaenge: list[str] = field(default_factory=list)  # Dateinamen der PDF-Anhaenge


class EingangError(RuntimeError):
    pass


def _html_to_text(markup: str) -> str:
    markup = re.sub(r"(?is)<(script|style).*?</\1>", " ", markup)
    markup = re.sub(r"(?i)<br\s*/?>|</p>|</tr>|</div>", "\n", markup)
    markup = re.sub(r"(?i)</td>|</th>", "\t", markup)
    markup = re.sub(r"<[^>]+>", " ", markup)
    return html.unescape(markup)


def pdf_text(data_or_path, ocr_config: dict | None = None) -> str:
    """Text eines PDFs. Digitale PDFs direkt, gescannte PDFs per OCR (falls verfuegbar)."""
    import fitz  # PyMuPDF

    if isinstance(data_or_path, (bytes, bytearray)):
        document = fitz.open(stream=bytes(data_or_path), filetype="pdf")
    else:
        document = fitz.open(str(data_or_path))
    with document:
        # sort=True liefert den Text in Lesereihenfolge (wichtig fuer Tabellen).
        text = "\n".join(page.get_text("text", sort=True) for page in document)

    if len(text.strip()) >= 30 or ocr_config is None:
        return text

    # Kaum Text -> vermutlich ein Scan. OCR des Rechnungsscanners mitbenutzen.
    try:
        from rechnungsscanner import ocr
    except ImportError:
        return text
    ocr.configure_tesseract(ocr_config.get("tesseract_path", ""))
    if isinstance(data_or_path, (bytes, bytearray)):
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
            tmp.write(data_or_path)
            tmp_path = tmp.name
        try:
            return ocr.extract_text(tmp_path, ocr_config.get("language", "deu"))
        finally:
            Path(tmp_path).unlink(missing_ok=True)
    return ocr.extract_text(str(data_or_path), ocr_config.get("language", "deu"))


def _zusammenfuegen(body: str, pdfs: list[tuple[str, str]]) -> str:
    teile = [body.strip()]
    for name, text in pdfs:
        teile.append(f"\n===== Anhang: {name} =====\n{text.strip()}")
    return "\n".join(t for t in teile if t)


def from_eml(path: str, ocr_config: dict | None = None) -> Eingang:
    with open(path, "rb") as handle:
        message = email.message_from_binary_file(handle, policy=email.policy.default)

    body_part = message.get_body(preferencelist=("plain", "html"))
    body = ""
    if body_part is not None:
        body = body_part.get_content()
        if body_part.get_content_type() == "text/html":
            body = _html_to_text(body)

    pdfs = []
    for part in message.iter_attachments():
        name = part.get_filename() or "anhang.pdf"
        if part.get_content_type() == "application/pdf" or name.lower().endswith(".pdf"):
            pdfs.append((name, pdf_text(part.get_payload(decode=True), ocr_config)))

    absender = email.utils.parseaddr(str(message.get("From", "")))[1]
    return Eingang(
        text=_zusammenfuegen(body, pdfs), absender=absender,
        betreff=str(message.get("Subject", "")), quelle=Path(path).name,
        anhaenge=[n for n, _ in pdfs],
    )


def from_pdf(path: str, ocr_config: dict | None = None) -> Eingang:
    return Eingang(text=pdf_text(path, ocr_config), quelle=Path(path).name,
                   anhaenge=[Path(path).name])


def from_text(text: str, absender: str = "", betreff: str = "") -> Eingang:
    return Eingang(text=text, absender=absender, betreff=betreff, quelle="Eingefügter Text")


# --- Outlook (nur Windows, benoetigt pywin32) -------------------------------------

def _outlook():
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise EingangError(
            "Die Outlook-Anbindung ist nur unter Windows mit installiertem Outlook verfügbar."
        ) from exc
    try:
        return win32com.client.Dispatch("Outlook.Application")
    except Exception as exc:  # pragma: no cover - nur unter Windows
        raise EingangError(f"Outlook konnte nicht gestartet werden: {exc}") from exc


def _absender_von(mail) -> str:  # pragma: no cover - nur unter Windows
    try:
        if mail.SenderEmailType == "EX":
            return mail.Sender.GetExchangeUser().PrimarySmtpAddress
        return mail.SenderEmailAddress
    except Exception:
        return ""


def _from_outlook_item(mail, ocr_config) -> Eingang:  # pragma: no cover - nur unter Windows
    pdfs = []
    with tempfile.TemporaryDirectory() as tmpdir:
        for index in range(1, mail.Attachments.Count + 1):
            attachment = mail.Attachments.Item(index)
            name = attachment.FileName
            if name.lower().endswith(".pdf"):
                target = Path(tmpdir) / f"{index}_{name}"
                attachment.SaveAsFile(str(target))
                pdfs.append((name, pdf_text(str(target), ocr_config)))
    return Eingang(
        text=_zusammenfuegen(mail.Body or "", pdfs), absender=_absender_von(mail),
        betreff=mail.Subject or "", quelle=f"Outlook: {mail.Subject}",
        anhaenge=[n for n, _ in pdfs],
    )


def from_outlook_selection(ocr_config: dict | None = None) -> list[Eingang]:  # pragma: no cover
    """Alle aktuell in Outlook markierten Mails einlesen."""
    outlook = _outlook()
    explorer = outlook.ActiveExplorer()
    if explorer is None or explorer.Selection.Count == 0:
        raise EingangError("In Outlook ist keine E-Mail markiert.")
    result = []
    for index in range(1, explorer.Selection.Count + 1):
        item = explorer.Selection.Item(index)
        if getattr(item, "Class", None) == 43:  # olMail
            result.append(_from_outlook_item(item, ocr_config))
    if not result:
        raise EingangError("Die Markierung in Outlook enthält keine E-Mail.")
    return result


def from_msg(path: str, ocr_config: dict | None = None) -> Eingang:  # pragma: no cover
    """.msg-Dateien (aus Outlook gezogen) ueber Outlook selbst oeffnen."""
    outlook = _outlook()
    mail = outlook.Session.OpenSharedItem(str(Path(path).resolve()))
    eingang = _from_outlook_item(mail, ocr_config)
    eingang.quelle = Path(path).name
    return eingang


def from_file(path: str, ocr_config: dict | None = None) -> Eingang:
    suffix = Path(path).suffix.lower()
    if suffix == ".pdf":
        return from_pdf(path, ocr_config)
    if suffix == ".eml":
        return from_eml(path, ocr_config)
    if suffix == ".msg":
        return from_msg(path, ocr_config)
    if suffix == ".txt":
        return from_text(Path(path).read_text(encoding="utf-8", errors="replace"))
    raise EingangError(f"Nicht unterstütztes Dateiformat: {suffix}")
