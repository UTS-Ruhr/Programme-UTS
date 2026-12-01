from datetime import date
from email.message import EmailMessage
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from auftragsverarbeitung import config as cfg
from auftragsverarbeitung import datev_export, eingang, excel_listen, mail, workflow
from auftragsverarbeitung.models import Auftrag, Position
from auftragsverarbeitung.parser import parse_auftrag, to_date, to_number
from auftragsverarbeitung.stammdaten import (ARTIKEL_SPALTEN, KUNDEN_SPALTEN,
                                             LIEFERANTEN_SPALTEN, Stammdaten)

MAILTEXT = """Sehr geehrte Damen und Herren,

hiermit bestellen wir gemäß unserer Bestellnummer: 4500123456 vom 20.11.2026

Pos  Artikel      Bezeichnung           Menge      Preis/Stk   Gesamt
10   MK-4711      Halter links           500 Stk    1,25        625,00
20   MK-4712      Halter rechts        1.000 Stk    1,30      1.300,00

Liefertermin: 15.01.2027
Lieferanschrift: Musterkunde GmbH, Musterstraße 1, 12345 Musterstadt

Mit freundlichen Grüßen
Einkauf Musterkunde GmbH
"""


@pytest.fixture
def stammdaten_datei(tmp_path):
    path = tmp_path / "Stammdaten.xlsx"
    wb = Workbook()
    wb.remove(wb.active)
    for name, header, rows in [
        ("Kunden", KUNDEN_SPALTEN, [["10001", "Musterkunde GmbH", "musterkunde.de"]]),
        ("Artikel", ARTIKEL_SPALTEN, [
            ["10001", "MK-4711", "UTS-100", "Halter links", "DC04 1,5 mm Tafel", 0.01, "Tafel", 10,
             "Stahl AG"],
            ["10001", "MK-4712", "UTS-101", "Halter rechts", "DC04 1,5 mm Tafel", 0.01, "Tafel", 0,
             "Stahl AG"],
            ["10001", "MK-4712", "UTS-101", "Halter rechts", "Gewindebolzen M6", 2, "Stk", 0,
             "Schrauben KG"],
            ["", "MK-9999", "UTS-999", "Sonderteil", "Rundstahl", 0.5, "kg", 0, "Stahl AG"],
        ]),
        ("Lieferanten", LIEFERANTEN_SPALTEN, [
            ["Stahl AG", "einkauf@stahl.example", "Sehr geehrter Herr Beispiel,"],
            ["Schrauben KG", "", ""],
        ]),
    ]:
        sheet = wb.create_sheet(name)
        sheet.append(header)
        for row in rows:
            sheet.append(row)
    wb.save(path)
    return str(path)


@pytest.fixture
def config(tmp_path, monkeypatch):
    monkeypatch.setenv("APPDATA", str(tmp_path / "appdata"))
    conf = cfg.load_config()
    conf["auftragsbestand_path"] = str(tmp_path / "Auftragsbestand.xlsx")
    conf["bestellliste_path"] = str(tmp_path / "Bestellliste.xlsx")
    conf["export_ordner"] = str(tmp_path / "Export")
    return conf


def test_zahlen_und_daten():
    assert to_number("1.250,50") == 1250.5
    assert to_number("1.000") == 1000
    assert to_number("2.5") == 2.5
    assert to_date("Liefertermin 15.01.27") == date(2027, 1, 15)
    assert to_date("2027-03-05") == date(2027, 3, 5)
    assert to_date("KW 3/2027") == date(2027, 1, 22)


def test_parser_erkennt_kopf_und_positionen():
    auftrag = parse_auftrag(MAILTEXT)
    assert auftrag.bestellnummer == "4500123456"
    assert auftrag.bestelldatum == date(2026, 11, 20)
    assert auftrag.liefertermin == date(2027, 1, 15)
    assert [p.kunden_artikelnr for p in auftrag.positionen] == ["MK-4711", "MK-4712"]
    assert auftrag.positionen[0].menge == 500
    assert auftrag.positionen[0].einzelpreis == 1.25
    assert auftrag.positionen[1].menge == 1000
    assert auftrag.positionen[1].einheit == "Stk"
    assert auftrag.positionen[0].bezeichnung == "Halter links"


def test_parser_findet_bekannte_artikel_in_freiem_text():
    text = "Hallo, bitte liefern Sie uns\nvon MK-9999 insgesamt 40 Stück bis KW 5/2027.\nDanke"
    auftrag = parse_auftrag(text, bekannte_artikel=["MK-9999"])
    assert len(auftrag.positionen) == 1
    assert auftrag.positionen[0].menge == 40
    assert auftrag.positionen[0].liefertermin == date(2027, 2, 5)


def test_eml_mit_pdf_anhang(tmp_path):
    fitz = pytest.importorskip("fitz")
    pdf = fitz.open()
    page = pdf.new_page()
    page.insert_text((50, 72), "Bestellung Nr. 4711-B", fontsize=11)
    page.insert_text((50, 100), "1  MK-4711  Halter links  250 Stk  1,25  312,50", fontsize=11)
    pdf_bytes = pdf.tobytes()

    message = EmailMessage()
    message["From"] = "Einkauf <einkauf@musterkunde.de>"
    message["Subject"] = "Bestellung"
    message.set_content("Anbei unsere Bestellung.")
    message.add_attachment(pdf_bytes, maintype="application", subtype="pdf",
                           filename="Bestellung.pdf")
    path = tmp_path / "auftrag.eml"
    path.write_bytes(bytes(message))

    result = eingang.from_eml(str(path))
    assert result.absender == "einkauf@musterkunde.de"
    assert result.anhaenge == ["Bestellung.pdf"]
    assert "MK-4711" in result.text


def test_gesamtablauf(stammdaten_datei, config):
    stammdaten = Stammdaten.load(stammdaten_datei)
    ein = eingang.from_text(MAILTEXT, absender="einkauf@musterkunde.de", betreff="Bestellung")
    auftrag = workflow.auftrag_erkennen(ein, stammdaten, config)

    assert auftrag.kunde == "Musterkunde GmbH"
    assert auftrag.kundennr == "10001"
    assert [p.artikelnr for p in auftrag.positionen] == ["UTS-100", "UTS-101"]
    assert workflow.pruefen(auftrag) == []

    abgelegt = []
    ergebnis = workflow.verarbeiten(
        auftrag, stammdaten, config,
        mail_ablegen=lambda e, ordner: abgelegt.append(e) or "ok")
    assert ergebnis.fehler == []

    # DATEV-CSV
    csv_dateien = list(Path(config["export_ordner"]).glob("DATEV_*.csv"))
    assert len(csv_dateien) == 1
    csv_text = csv_dateien[0].read_text(encoding="utf-8-sig")
    assert "UTS-100" in csv_text and "4500123456" in csv_text

    # Auftragsbestandsliste
    sheet = load_workbook(config["auftragsbestand_path"]).active
    assert sheet.max_row == 3
    header = [c.value for c in sheet[1]]
    assert sheet.cell(2, header.index("Artikel-Nr.") + 1).value == "UTS-100"

    # Bestellliste: 500*0,01*1,1 = 5,5 -> 6 Tafeln; 1000*0,01 = 10 Tafeln; 2000 Bolzen
    bestell = load_workbook(config["bestellliste_path"]).active
    header = [c.value for c in bestell[1]]
    mengen = [bestell.cell(r, header.index("Menge") + 1).value for r in range(2, bestell.max_row + 1)]
    assert mengen == [6, 10, 2000]
    benoetigt = bestell.cell(2, header.index("Benötigt bis") + 1).value
    assert benoetigt.date() == date(2027, 1, 5)

    # Mails: eine je Lieferant, Material zusammengefasst
    assert [e.lieferant for e in abgelegt] == ["Stahl AG", "Schrauben KG"]
    assert "16 Tafel  DC04 1,5 mm Tafel" in abgelegt[0].text
    assert abgelegt[0].text.startswith("Sehr geehrter Herr Beispiel,")
    assert any("Schrauben KG" in w for w in ergebnis.warnungen)  # keine Mailadresse

    # Auftragsnummer weitergezaehlt, doppelte Bestellnummer wird erkannt
    assert config["naechste_auftragsnr"] == 2
    zweites = workflow.verarbeiten(auftrag, stammdaten, config, schritte=["auftragsbestand"])
    assert any("bereits" in w for w in zweites.warnungen)


def test_bestehende_liste_mit_eigenem_layout(tmp_path):
    path = tmp_path / "Liste.xlsx"
    wb = Workbook()
    sheet = wb.active
    sheet["A1"] = "Auftragsbestand 2026"  # Titelzeile ueber der Kopfzeile
    sheet.append([])
    sheet.append(["Kunde", "Sonstiges", "Auftrags-Nr.", "Menge"])
    sheet.append(["Alt GmbH", "x", "A-1", 5])
    wb.save(path)

    spalten = {"kunde": "Kunde", "auftragsnr": "Auftrags-Nr.", "menge": "Menge",
               "gibtsnicht": "Nicht vorhanden"}
    excel_listen.zeilen_anhaengen(str(path), "", spalten,
                                  [{"kunde": "Neu GmbH", "auftragsnr": "A-2", "menge": 7}])
    sheet = load_workbook(path).active
    assert [c.value for c in sheet[5]] == ["Neu GmbH", None, "A-2", 7]


def test_eml_entwurf(tmp_path):
    entwurf = mail.MailEntwurf("Stahl AG", "a@b.example", "Anfrage", "Text")
    path = mail.eml_speichern(entwurf, str(tmp_path))
    assert b"X-Unsent: 1" in path.read_bytes()


def test_zwischenablage_text():
    auftrag = Auftrag(positionen=[Position(artikelnr="UTS-1", bezeichnung="Teil", menge=2.0,
                                           einheit="Stk", einzelpreis=1.5)])
    assert datev_export.zwischenablage_text(auftrag) == "UTS-1\tTeil\t2\tStk\t1,5"
