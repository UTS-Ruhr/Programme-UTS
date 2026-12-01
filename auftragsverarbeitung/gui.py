"""Tkinter-Oberflaeche der Auftragsverarbeitung.

Ablauf: Auftrag holen (Outlook-Markierung, Datei oder eingefuegter Text) ->
Kontrollmaske (Kopfdaten + Positionen korrigieren) -> "Verarbeiten" fuehrt die
gewaehlten Schritte aus und zeigt ein Protokoll.
"""

import os
import subprocess
import sys
import tkinter as tk
import traceback
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from . import __version__
from . import config as cfg
from . import datev_export, eingang, workflow
from .models import Auftrag, Position
from .parser import to_number
from .stammdaten import Stammdaten, create_template

FILE_TYPES = [
    ("Aufträge (PDF, E-Mail)", "*.pdf *.eml *.msg *.txt"),
    ("Alle Dateien", "*.*"),
]
SCHRITT_TEXTE = {
    "datev": "DATEV-Übergabedatei erstellen",
    "auftragsbestand": "In Auftragsbestandsliste eintragen",
    "bestellliste": "Material in Bestellliste eintragen",
    "mails": "Mails an Lieferanten vorbereiten (Outlook-Entwurf)",
}
POS_SPALTEN = [
    ("pos", "Pos.", 45), ("kunden_artikelnr", "Artikel-Nr. Kunde", 130),
    ("artikelnr", "Artikel-Nr.", 110), ("bezeichnung", "Bezeichnung", 200),
    ("menge", "Menge", 70), ("einheit", "Einheit", 60), ("einzelpreis", "Einzelpreis", 85),
    ("liefertermin", "Liefertermin", 95),
]


def _fmt(value) -> str:
    if value is None:
        return ""
    if hasattr(value, "strftime"):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, float):
        return (f"{value:.4f}".rstrip("0").rstrip(".")).replace(".", ",")
    return str(value)


def _datum(text: str):
    text = text.strip()
    if not text:
        return None
    for fmt in ("%d.%m.%Y", "%d.%m.%y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"'{text}' ist kein gültiges Datum (TT.MM.JJJJ)")


def _oeffnen(path: str) -> None:
    if not Path(path).suffix:
        Path(path).mkdir(parents=True, exist_ok=True)
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa: S606
    else:
        subprocess.Popen(["xdg-open", path])


class TextDialog(tk.Toplevel):
    """Mailtext direkt einfuegen (z.B. wenn der Auftrag im Mailtext steht)."""

    def __init__(self, parent):
        super().__init__(parent)
        self.title("Auftragstext einfügen")
        self.geometry("700x500")
        self.transient(parent)
        self.grab_set()
        self.result = None
        frame = ttk.Frame(self, padding=10)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="Absender-E-Mail (optional, hilft bei der Kundenerkennung):").pack(
            anchor="w")
        self.absender = ttk.Entry(frame, width=50)
        self.absender.pack(anchor="w", pady=(0, 8))
        ttk.Label(frame, text="Text der Bestellung:").pack(anchor="w")
        self.text = tk.Text(frame, wrap="word")
        self.text.pack(fill="both", expand=True)
        ttk.Button(frame, text="Übernehmen", command=self._ok).pack(pady=(8, 0))

    def _ok(self):
        self.result = (self.text.get("1.0", "end"), self.absender.get().strip())
        self.destroy()


class PositionDialog(tk.Toplevel):
    def __init__(self, parent, werte: dict):
        super().__init__(parent)
        self.title("Position bearbeiten")
        self.transient(parent)
        self.grab_set()
        self.result = None
        frame = ttk.Frame(self, padding=12)
        frame.pack()
        self.entries = {}
        for i, (key, label, _) in enumerate(POS_SPALTEN):
            ttk.Label(frame, text=label + ":").grid(row=i, column=0, sticky="w", pady=2)
            entry = ttk.Entry(frame, width=40)
            entry.insert(0, werte.get(key, ""))
            entry.grid(row=i, column=1, pady=2, padx=(6, 0))
            self.entries[key] = entry
        ttk.Button(frame, text="OK", command=self._ok).grid(row=len(POS_SPALTEN), column=1,
                                                             sticky="e", pady=(8, 0))
        self.bind("<Return>", lambda _e: self._ok())

    def _ok(self):
        self.result = {k: e.get().strip() for k, e in self.entries.items()}
        self.destroy()


class AuftragDialog(tk.Toplevel):
    """Kontrollmaske: erkannte Daten pruefen/korrigieren und Verarbeitung starten."""

    def __init__(self, parent, auftrag: Auftrag, rohtext: str, stammdaten: Stammdaten):
        super().__init__(parent)
        self.title(f"Auftrag prüfen – {auftrag.quelle}")
        self.geometry("1200x720")
        self.transient(parent)
        self.grab_set()
        self.auftrag = auftrag
        self.stammdaten = stammdaten
        self.result = None  # (Auftrag, Schritte)

        paned = ttk.PanedWindow(self, orient="horizontal")
        paned.pack(fill="both", expand=True)
        links = ttk.Frame(paned, padding=10)
        rechts = ttk.Frame(paned, padding=10)
        paned.add(links, weight=3)
        paned.add(rechts, weight=2)

        # --- Kopfdaten
        kopf = ttk.LabelFrame(links, text="Auftragskopf", padding=8)
        kopf.pack(fill="x")
        self.kopf_entries = {}
        kunden_namen = [k.name for k in stammdaten.kunden]
        felder = [("kunde", "Kunde"), ("kundennr", "Kunden-Nr. (DATEV)"),
                  ("bestellnummer", "Bestell-Nr. Kunde"), ("bestelldatum", "Bestelldatum"),
                  ("liefertermin", "Liefertermin"), ("auftragsnr", "Eigene Auftrags-Nr.")]
        for i, (key, label) in enumerate(felder):
            ttk.Label(kopf, text=label + ":").grid(row=i // 2, column=(i % 2) * 2, sticky="w",
                                                   pady=2, padx=(0, 4))
            if key == "kunde":
                widget = ttk.Combobox(kopf, values=kunden_namen, width=28)
                widget.bind("<<ComboboxSelected>>", self._kunde_gewaehlt)
            else:
                widget = ttk.Entry(kopf, width=24)
            widget.insert(0, _fmt(getattr(auftrag, key)))
            widget.grid(row=i // 2, column=(i % 2) * 2 + 1, sticky="w", pady=2, padx=(0, 12))
            self.kopf_entries[key] = widget

        # --- Positionen
        pos_frame = ttk.LabelFrame(links, text="Positionen (Doppelklick zum Bearbeiten)",
                                   padding=8)
        pos_frame.pack(fill="both", expand=True, pady=(10, 0))
        self.tree = ttk.Treeview(pos_frame, columns=[k for k, _, _ in POS_SPALTEN],
                                 show="headings", height=10)
        for key, label, width in POS_SPALTEN:
            self.tree.heading(key, text=label)
            self.tree.column(key, width=width, anchor="w")
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<Double-1>", lambda _e: self._bearbeiten())
        for p in auftrag.positionen:
            self.tree.insert("", "end", values=[_fmt(getattr(p, k)) for k, _, _ in POS_SPALTEN])
        knoepfe = ttk.Frame(pos_frame)
        knoepfe.pack(fill="x", pady=(6, 0))
        ttk.Button(knoepfe, text="Position hinzufügen", command=self._hinzufuegen).pack(side="left")
        ttk.Button(knoepfe, text="Bearbeiten", command=self._bearbeiten).pack(side="left", padx=4)
        ttk.Button(knoepfe, text="Entfernen", command=self._entfernen).pack(side="left")
        ttk.Button(knoepfe, text="Artikel-Nr. aus Stamm ergänzen",
                   command=self._artikel_ergaenzen).pack(side="left", padx=4)

        # --- Schritte
        schritte = ttk.LabelFrame(links, text="Ausführen", padding=8)
        schritte.pack(fill="x", pady=(10, 0))
        self.schritt_vars = {}
        for key, text in SCHRITT_TEXTE.items():
            var = tk.BooleanVar(value=True)
            ttk.Checkbutton(schritte, text=text, variable=var).pack(anchor="w")
            self.schritt_vars[key] = var

        unten = ttk.Frame(links)
        unten.pack(fill="x", pady=(10, 0))
        ttk.Button(unten, text="Verarbeiten", command=self._ok).pack(side="right")
        ttk.Button(unten, text="Abbrechen", command=self.destroy).pack(side="right", padx=6)
        ttk.Button(unten, text="Positionen für DATEV kopieren",
                   command=self._kopieren).pack(side="left")

        # --- Originaltext
        ttk.Label(rechts, text="Originaltext (Mail + PDF-Anhänge):").pack(anchor="w")
        text = tk.Text(rechts, wrap="none", font=("Consolas", 9), width=60)
        text.insert("1.0", rohtext)
        text.configure(state="disabled")
        text.pack(fill="both", expand=True)

    # --- Hilfsfunktionen -------------------------------------------------------
    def _kunde_gewaehlt(self, _event=None):
        name = self.kopf_entries["kunde"].get()
        for kunde in self.stammdaten.kunden:
            if kunde.name == name:
                self.kopf_entries["kundennr"].delete(0, "end")
                self.kopf_entries["kundennr"].insert(0, kunde.kundennr)

    def _werte(self, item) -> dict:
        return dict(zip([k for k, _, _ in POS_SPALTEN], self.tree.item(item, "values")))

    def _hinzufuegen(self):
        dialog = PositionDialog(self, {"pos": str(len(self.tree.get_children()) + 1),
                                       "einheit": "Stk"})
        self.wait_window(dialog)
        if dialog.result:
            self.tree.insert("", "end", values=[dialog.result[k] for k, _, _ in POS_SPALTEN])

    def _bearbeiten(self):
        auswahl = self.tree.selection()
        if not auswahl:
            return
        dialog = PositionDialog(self, self._werte(auswahl[0]))
        self.wait_window(dialog)
        if dialog.result:
            self.tree.item(auswahl[0], values=[dialog.result[k] for k, _, _ in POS_SPALTEN])

    def _entfernen(self):
        for item in self.tree.selection():
            self.tree.delete(item)

    def _artikel_ergaenzen(self):
        try:
            auftrag = self._auftrag_aus_maske()
        except ValueError as exc:
            messagebox.showerror("Ungültiger Wert", str(exc), parent=self)
            return
        self.stammdaten.ergaenze_artikel(auftrag)
        for item, p in zip(self.tree.get_children(), auftrag.positionen):
            self.tree.item(item, values=[_fmt(getattr(p, k)) for k, _, _ in POS_SPALTEN])

    def _auftrag_aus_maske(self) -> Auftrag:
        kopf = {k: w.get().strip() for k, w in self.kopf_entries.items()}
        positionen = []
        for item in self.tree.get_children():
            w = self._werte(item)
            menge = to_number(w["menge"])
            if w["menge"] and menge is None:
                raise ValueError(f"Pos. {w['pos']}: '{w['menge']}' ist keine gültige Menge")
            preis = to_number(w["einzelpreis"])
            if w["einzelpreis"] and preis is None:
                raise ValueError(f"Pos. {w['pos']}: '{w['einzelpreis']}' ist kein gültiger Preis")
            positionen.append(Position(
                pos=w["pos"], kunden_artikelnr=w["kunden_artikelnr"], artikelnr=w["artikelnr"],
                bezeichnung=w["bezeichnung"], menge=menge, einheit=w["einheit"] or "Stk",
                einzelpreis=preis, liefertermin=_datum(w["liefertermin"]),
            ))
        return Auftrag(
            kunde=kopf["kunde"], kundennr=kopf["kundennr"], kunden_email=self.auftrag.kunden_email,
            bestellnummer=kopf["bestellnummer"], bestelldatum=_datum(kopf["bestelldatum"]),
            liefertermin=_datum(kopf["liefertermin"]), auftragsnr=kopf["auftragsnr"],
            quelle=self.auftrag.quelle, positionen=positionen,
        )

    def _kopieren(self):
        try:
            auftrag = self._auftrag_aus_maske()
        except ValueError as exc:
            messagebox.showerror("Ungültiger Wert", str(exc), parent=self)
            return
        self.clipboard_clear()
        self.clipboard_append(datev_export.zwischenablage_text(auftrag))
        messagebox.showinfo("Kopiert", "Positionen (Artikel, Bezeichnung, Menge, Einheit, Preis) "
                            "liegen tabulatorgetrennt in der Zwischenablage.", parent=self)

    def _ok(self):
        try:
            auftrag = self._auftrag_aus_maske()
        except ValueError as exc:
            messagebox.showerror("Ungültiger Wert", str(exc), parent=self)
            return
        probleme = workflow.pruefen(auftrag)
        if probleme and not messagebox.askyesno(
                "Bitte prüfen", "\n".join(probleme) + "\n\nTrotzdem verarbeiten?", parent=self):
            return
        schritte = [k for k, v in self.schritt_vars.items() if v.get()]
        if not schritte:
            messagebox.showinfo("Nichts ausgewählt", "Bitte mindestens einen Schritt wählen.",
                                parent=self)
            return
        self.result = (auftrag, schritte)
        self.destroy()


class ErgebnisDialog(tk.Toplevel):
    def __init__(self, parent, ergebnis: workflow.Ergebnis, export_ordner: str):
        super().__init__(parent)
        self.title("Ergebnis")
        self.geometry("760x420")
        self.transient(parent)
        text = tk.Text(self, wrap="word", padx=10, pady=10)
        text.tag_configure("ok", foreground="#1b7a1b")
        text.tag_configure("warn", foreground="#a86400")
        text.tag_configure("err", foreground="#b00020")
        for zeile in ergebnis.meldungen:
            text.insert("end", "✔ " + zeile + "\n", "ok")
        for zeile in ergebnis.warnungen:
            text.insert("end", "⚠ " + zeile + "\n", "warn")
        for zeile in ergebnis.fehler:
            text.insert("end", "✖ " + zeile + "\n", "err")
        if ergebnis.entwuerfe:
            text.insert("end", "\nVorbereitete Mails – bitte in Outlook unter „Entwürfe“ "
                               "prüfen und absenden.\n")
        text.configure(state="disabled")
        text.pack(fill="both", expand=True)
        unten = ttk.Frame(self, padding=8)
        unten.pack(fill="x")
        ttk.Button(unten, text="Export-Ordner öffnen",
                   command=lambda: _oeffnen(export_ordner)).pack(side="left")
        ttk.Button(unten, text="Schließen", command=self.destroy).pack(side="right")


class SettingsDialog(tk.Toplevel):
    FELDER = [
        ("stammdaten_path", "Stammdaten (Kunden, Artikel/Material, Lieferanten)", "file"),
        ("auftragsbestand_path", "Auftragsbestandsliste", "file"),
        ("auftragsbestand_blatt", "  Tabellenblatt (leer = erstes)", "text"),
        ("bestellliste_path", "Bestellliste", "file"),
        ("bestellliste_blatt", "  Tabellenblatt (leer = erstes)", "text"),
        ("export_ordner", "Ordner für DATEV-Dateien", "dir"),
        ("material_vorlauf_tage", "Material benötigt X Tage vor Liefertermin", "text"),
        ("auftragsnr_format", "Format Auftrags-Nr. ({jahr}, {nr:04d})", "text"),
        ("naechste_auftragsnr", "Nächste laufende Nr.", "text"),
        ("tesseract_path", "tesseract.exe (nur für eingescannte PDFs)", "file"),
    ]

    def __init__(self, parent, config: dict, on_save):
        super().__init__(parent)
        self.title("Einstellungen")
        self.transient(parent)
        self.grab_set()
        self.config_data = config
        self.on_save = on_save
        frame = ttk.Frame(self, padding=12)
        frame.pack(fill="both", expand=True)
        self.vars = {}
        for i, (key, label, art) in enumerate(self.FELDER):
            ttk.Label(frame, text=label + ":").grid(row=i, column=0, sticky="w", pady=2)
            var = tk.StringVar(value=str(config.get(key, "")))
            ttk.Entry(frame, textvariable=var, width=60).grid(row=i, column=1, pady=2, padx=6)
            if art != "text":
                ttk.Button(frame, text="...", width=3,
                           command=lambda v=var, a=art: self._browse(v, a)).grid(row=i, column=2)
            self.vars[key] = var
        hinweis = ("Spaltenüberschriften der Listen anpassen: Menü Datei → "
                   "„Konfigurationsdatei öffnen“ (Abschnitte *_spalten).")
        ttk.Label(frame, text=hinweis, foreground="#555").grid(
            row=len(self.FELDER), column=0, columnspan=3, sticky="w", pady=(10, 0))
        ttk.Button(frame, text="Speichern", command=self._save).grid(
            row=len(self.FELDER) + 1, column=1, sticky="e", pady=(10, 0))

    def _browse(self, var, art):
        if art == "dir":
            path = filedialog.askdirectory(parent=self)
        else:
            path = filedialog.askopenfilename(parent=self, filetypes=[
                ("Excel / Programm", "*.xlsx *.xlsm *.exe"), ("Alle Dateien", "*.*")])
        if path:
            var.set(path)

    def _save(self):
        for key, var in self.vars.items():
            value = var.get().strip()
            if key in ("material_vorlauf_tage", "naechste_auftragsnr"):
                try:
                    value = int(value or 0)
                except ValueError:
                    messagebox.showerror("Ungültiger Wert", f"Bitte eine Zahl eingeben: {value}",
                                         parent=self)
                    return
            self.config_data[key] = value
        self.on_save()
        self.destroy()


class MainWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"Auftragsverarbeitung {__version__} – Umformtechnik Stade")
        self._set_icon()
        self.geometry("720x360")
        self.config_data = cfg.load_config()
        self._build_menu()
        self._build_widgets()
        self._update_status()

    def _set_icon(self):
        base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent))
        for kandidat in (base / "auftragsverarbeitung.ico",
                         base / "installer" / "auftragsverarbeitung.ico"):
            if kandidat.exists() and sys.platform.startswith("win"):
                try:
                    self.iconbitmap(default=str(kandidat))
                except tk.TclError:
                    pass
                return

    def _build_menu(self):
        menu = tk.Menu(self)
        datei = tk.Menu(menu, tearoff=0)
        datei.add_command(label="Einstellungen...", command=self._settings)
        datei.add_command(label="Stammdaten öffnen", command=self._stammdaten_oeffnen)
        datei.add_command(label="Konfigurationsdatei öffnen", command=self._config_oeffnen)
        datei.add_separator()
        datei.add_command(label="Beenden", command=self.destroy)
        menu.add_cascade(label="Datei", menu=datei)
        self.config(menu=menu)

    def _build_widgets(self):
        frame = ttk.Frame(self, padding=16)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="Neuen Kundenauftrag verarbeiten",
                  font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(0, 12))
        ttk.Button(frame, text="Markierte Mail(s) aus Outlook übernehmen",
                   command=self._aus_outlook).pack(fill="x", pady=3)
        ttk.Button(frame, text="Datei öffnen (PDF, .eml, .msg)...",
                   command=self._aus_datei).pack(fill="x", pady=3)
        ttk.Button(frame, text="Text der Bestellung einfügen...",
                   command=self._aus_text).pack(fill="x", pady=3)
        self.status = ttk.Label(frame, foreground="#555", justify="left")
        self.status.pack(anchor="w", pady=(16, 0))

    def _update_status(self):
        c = self.config_data
        self.status.config(text=(
            f"Stammdaten: {c['stammdaten_path']}\n"
            f"Auftragsbestandsliste: {c['auftragsbestand_path']}\n"
            f"Bestellliste: {c['bestellliste_path']}\n"
            f"Nächste Auftrags-Nr.: {workflow.naechste_auftragsnr(c)}"))

    def _settings(self):
        def on_save():
            cfg.save_config(self.config_data)
            self._update_status()
        SettingsDialog(self, self.config_data, on_save)

    def _stammdaten_oeffnen(self):
        path = self.config_data["stammdaten_path"]
        if not Path(path).exists():
            create_template(path)
        _oeffnen(path)

    def _config_oeffnen(self):
        cfg.save_config(self.config_data)
        _oeffnen(str(cfg.config_file()))

    def _ocr_config(self):
        return {"tesseract_path": self.config_data.get("tesseract_path", ""),
                "language": self.config_data.get("language", "deu")}

    def _aus_outlook(self):
        try:
            eingaenge = eingang.from_outlook_selection(self._ocr_config())
        except eingang.EingangError as exc:
            messagebox.showwarning("Outlook", str(exc))
            return
        except Exception:
            messagebox.showerror("Fehler", traceback.format_exc(limit=2))
            return
        for e in eingaenge:
            if not self._verarbeite(e):
                break

    def _aus_datei(self):
        paths = filedialog.askopenfilenames(title="Auftrag auswählen", filetypes=FILE_TYPES)
        for path in paths:
            try:
                e = eingang.from_file(path, self._ocr_config())
            except Exception as exc:
                messagebox.showerror("Fehler beim Einlesen", f"{Path(path).name}:\n{exc}")
                continue
            if not self._verarbeite(e):
                break

    def _aus_text(self):
        dialog = TextDialog(self)
        self.wait_window(dialog)
        if dialog.result and dialog.result[0].strip():
            self._verarbeite(eingang.from_text(dialog.result[0], absender=dialog.result[1]))

    def _verarbeite(self, e: eingang.Eingang) -> bool:
        """Kontrollmaske anzeigen und ausfuehren. False = Anwender hat abgebrochen."""
        try:
            stammdaten = Stammdaten.load(self.config_data["stammdaten_path"])
        except Exception as exc:
            messagebox.showerror("Stammdaten", f"Stammdaten konnten nicht gelesen werden:\n{exc}")
            return False
        auftrag = workflow.auftrag_erkennen(e, stammdaten, self.config_data)
        dialog = AuftragDialog(self, auftrag, e.text, stammdaten)
        self.wait_window(dialog)
        if not dialog.result:
            return False
        auftrag, schritte = dialog.result
        self.config(cursor="watch")
        self.update_idletasks()
        try:
            ergebnis = workflow.verarbeiten(auftrag, stammdaten, self.config_data, schritte)
        finally:
            self.config(cursor="")
        self._update_status()
        ErgebnisDialog(self, ergebnis, self.config_data["export_ordner"])
        return True


def run():
    app = MainWindow()
    app.mainloop()
