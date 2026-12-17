#!/usr/bin/env python3
"""Mini-CRM-App fuer Windows (Tkinter + openpyxl).

Layout: links Filter/Suchmaske, Mitte Ergebnisliste, rechts editierbare
Detailansicht. Zusaetzlich: Datensatz-Assistent und CSV-Export.
Voraussetzung: Python 3.10+ mit `pip install openpyxl`.
"""

from __future__ import annotations

import os
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

import crm_core

APP_TITLE = "Mini-CRM (Off Road Kids)"

# Fest verdrahtete CRM-Datei (liegt neben der App; wird beim Start automatisch geladen)
AUTO_FILE = "pr-kontakte-off-road-kids-mini-crm-aus-dem-posteingang.xlsx"

# Outlook-Konten fuer den Abgleich (eine E-Mail-Adresse pro Zeile)
OUTLOOK_ACCOUNTS_FILE = "outlook-konten.txt"
DEFAULT_OUTLOOK_ACCOUNT = "ralph.gravenstein@offroadkids.de"
# Bereits im Abgleich angezeigte Mails (Schlüssel "email|betreff"), damit nichts doppelt vorgeschlagen wird
OUTLOOK_SEEN_FILE = "outlook-gesehen.txt"

# Legende als fester Text (Inhalt des Blatts "Legende")
LEGEND_TEXT = """Wiedervorlage am: Datum (TT.MM.JJJJ), zu dem der Kontakt wieder angesprochen werden soll; leer = keine. Überfällige Kontakte werden in der Liste rot markiert.
Kategorie: A = journalistische Anfrage/Redaktionskontakt; B = PR-relevanter Kontakt ohne direkte Anfrage
Gattung / Gattungsdetail: Gattung = Hauptkategorie (Print, Radio, TV/Film, Online/Games, Podcast, Medien-Event, Medienhaus, Creator, CSR/Wirtschaft, Sport, Politik, Bildung/Wissenschaft, Kultur, Netzwerk, Fachverband, Fachmedium, Fachstelle, Dienstleister, Agentur, Messe, Verein); Gattungsdetail = Ausdifferenzierung (z. B. Frauenzeitschriften, Newsmagazin, Tageszeitung)
Vertretenes Medium: Publikationsort der Person, wenn in Signatur/Mail belegt
Kontaktweg: direkt = Person hat selbst ins Postfach geschrieben; interne Weiterleitung = Anfrage kam über Kolleg*innen; zitiert = Person nur in zitiertem Mailverkehr belegt
Status: aktiv = laufender Austausch; einmalig = einzelner Kontakt; prüfen = Einordnung noch offen
Mails im Posteingang: Anzahl zugeordneter Mails im Anfragen-Blatt; „–“ = keine eigene zugeordnete Mail
Themenbezüge: Themen, für die sich die Person/das Medium nachweislich interessiert (aus Betreff/Text)
E-Mail/Telefon/Mobil: Nur Werte aus Signaturen oder Mailtexten; keine recherchierten oder geratenen Angaben
Adresse: Zerlegung der belegten Postanschrift. Adresszusatz nur für postalische Anmerkungen (z. B. c/o). Postfach = separate Postfachanschrift. Bemerkung zu Adresse = nicht postfähige Hinweise. Originalangabe bleibt in „Postanschrift (Original, wie belegt)“ erhalten."""

# Lange Textfelder in der Detailansicht (mehrzeilig)
LONG_TEXT_FIELDS = ["Notizen", "Anliegen (Beleg aus Mails)", "Themenbezüge",
                    "Textauszug (Anfang, gekürzt)", "Bemerkung zu Adresse"]

# Legende-Datei neben der App (wird bei Bedarf aus LEGEND_TEXT vorbelegt)
LEGEND_FILE = "legende.txt"

# Feldgruppen fuer Detailansicht und Assistenten
SECTIONS = [
    ("Stammdaten", ["Anrede", "Titel", "Vorname", "Nachname", "Organisation",
                    "Rolle/Funktion", "Kategorie", "Gattung",
                    "Gattungsdetail", "Kontakttyp", "Vertretenes Medium", "Status",
                    "Tags",
                    "Nr.", "Absender", "Zugeordneter Kontakt", "Betreff"]),
    ("Kontakt", ["E-Mail", "Telefon", "Mobil", "Kontaktweg"]),
    ("Adresse", ["Straße & Nr.", "Adresszusatz", "PLZ", "Ort",
                 "Postfach", "Bemerkung zu Adresse"]),
    ("Inhalt", ["Themenbezüge", "Anliegen (Beleg aus Mails)", "Textauszug (Anfang, gekürzt)",
                "Notizen"]),
    ("Wiedervorlage", ["Wiedervorlage am", "Wiedervorlage-Notiz"]),
]
SONSTIGES = "Sonstiges"

# Felder, die in der App nicht angezeigt werden (bleiben in der xlsx erhalten)
HIDDEN_FIELDS = ["Mails im Posteingang"]

# Spalten, die in der Ergebnisliste angezeigt werden (bevorzugt)
PREFERRED_LIST_COLS = ["Kategorie", "Anrede", "Titel", "Vorname", "Nachname",
                       "Organisation", "Vertretenes Medium", "Gattung", "Absender", "Betreff"]

# Filterbare Dropdown-Felder
FILTER_FIELDS = ["Kategorie", "Gattung", "Kontakttyp", "Status"]

# Farben fuer die Gattung in der Ergebnisliste (Pastelltoene)
GATTUNG_PALETTE = ["#DCE9F7", "#E4F3E4", "#FCE8D5", "#F5DCE8", "#E8E4F7",
                    "#DFF3F0", "#F7F3D0", "#E0E0E0", "#FDE2E2", "#E2F0FB"]
GATTUNG_COLORS: dict[str, str] = {}


class CrmApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_TITLE)
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        w = min(1400, sw - 20)
        h = min(760, sh - 60)
        self.geometry(f"{max(w, 1000)}x{max(h, 560)}")
        self.minsize(1000, 560)
        try:
            self.state("zoomed")  # maximiert starten (kein Vollbild)
        except tk.TclError:
            pass
        icon = os.path.join(os.path.dirname(os.path.abspath(__file__)), "icon.ico")
        if os.path.exists(icon):
            try:
                self.iconbitmap(icon)
            except tk.TclError:
                pass

        self.file_path: str | None = None
        self.sheet_names: list[str] = []
        self.headers: list[str] = []
        self.rows: list[list[str]] = []
        self.filtered: list[int] = []
        self.header_row = 1
        self.dirty = False
        self.detail_index: int | None = None
        self.sort_col = -1
        self.sort_reverse = False
        self.legend_rows: list[list[str]] = []
        self._current_sheet = ""
        self.anfragen_headers: list[str] = []
        self.anfragen_rows: list[list[str]] = []
        self.field_config = crm_core.load_field_config(
            os.path.join(os.path.dirname(os.path.abspath(__file__)), crm_core.FIELD_CONFIG_FILE))
        self.selected: set[int] = set()
        self.detail_mark_var = tk.BooleanVar(value=False)

        self._build_toolbar()
        self._build_main()
        self.bind("<Control-s>", lambda e: self.on_save())
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self._auto_load()

    # ---------------------------------------------------------- Aufbau
    def _build_toolbar(self) -> None:
        bar = ttk.Frame(self, padding=(10, 8))
        bar.pack(side=tk.TOP, fill=tk.X)

        def add_group(title: str) -> ttk.Frame:
            g = ttk.Frame(bar)
            g.pack(side=tk.LEFT, padx=(0, 14))
            ttk.Label(g, text=title, font=("TkDefaultFont", 9, "bold")).pack(anchor=tk.W)
            row = ttk.Frame(g)
            row.pack(fill=tk.X)
            return row

        def btn(parent, text, cmd) -> None:
            ttk.Button(parent, text=text, command=cmd, padding=(10, 5)).pack(side=tk.LEFT, padx=2, pady=2)

        g = add_group("Datei")
        btn(g, "Speichern", self.on_save)
        btn(g, "Speichern unter …", self.on_save_as)

        g = add_group("Datensätze")
        btn(g, "Neuer Datensatz …", self.on_wizard)
        btn(g, "Importieren …", self.on_import)
        btn(g, "Feld hinzufügen …", self.on_add_column)
        btn(g, "Feldinhalte definieren …", self.on_field_config)

        g = add_group("Ausgabe")
        btn(g, "CSV-Export …", self.on_export_csv)
        btn(g, "Outlook-Abgleich …", self.on_outlook_sync)

        self.status = ttk.Label(bar, text="Keine Datei geladen.", anchor=tk.E)
        self.status.pack(side=tk.RIGHT, padx=8)

    def _build_main(self) -> None:
        self.paned = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        self.paned.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        self.filter_frame = ttk.Frame(self.paned, padding=6)
        self.list_frame = ttk.Frame(self.paned, padding=6)
        self.paned.add(self.filter_frame, weight=1)
        self.paned.add(self.list_frame, weight=3)
        self.paned.bind("<Configure>", lambda e: self.after(30, self._fix_sashes))
        self._build_filters()
        self._build_list()
        self._init_detail_state()
        self.after(200, self._fix_sashes)

    def _fix_sashes(self) -> None:
        # Nur noch zwei Spalten: Filter links (~18 %), Liste volle Breite rechts.
        w = self.paned.winfo_width()
        if w < 400:
            return
        s0 = max(200, int(w * 0.18))
        try:
            self.paned.sashpos(0, s0)
        except tk.TclError:
            pass

    def _build_filters(self) -> None:
        f = self.filter_frame
        canvas = tk.Canvas(f, highlightthickness=0)
        vsb = ttk.Scrollbar(f, orient=tk.VERTICAL, command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor=tk.NW)
        canvas.configure(yscrollcommand=vsb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        f = inner  # alle Filter-Elemente landen im scrollbaren Innenrahmen
        ttk.Label(f, text="Suche & Filter", font=("TkDefaultFont", 11, "bold")).pack(anchor=tk.W)
        ttk.Label(f, text="Freitext (alle Felder):").pack(anchor=tk.W, pady=(8, 0))
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *a: self.apply_filter())
        ttk.Entry(f, textvariable=self.search_var, width=26).pack(fill=tk.X)
        self.filter_combos: dict[str, ttk.Combobox] = {}
        self.filter_vars: dict[str, tk.StringVar] = {}
        for field in FILTER_FIELDS:
            self.filter_vars[field] = tk.StringVar(value="(alle)")
            self.filter_vars[field].trace_add("write", lambda *a: self.apply_filter())
        self.chk_email = tk.BooleanVar(value=False)
        self.chk_email.trace_add("write", lambda *a: self.apply_filter())
        self.chk_addr = tk.BooleanVar(value=False)
        self.chk_addr.trace_add("write", lambda *a: self.apply_filter())
        self.chk_overdue = tk.BooleanVar(value=False)
        self.chk_overdue.trace_add("write", lambda *a: self.apply_filter())
        self.chk_today = tk.BooleanVar(value=False)
        self.chk_today.trace_add("write", lambda *a: self.apply_filter())
        self.filter_dynamic = ttk.Frame(f)
        self.filter_dynamic.pack(fill=tk.X, pady=4)
        ttk.Checkbutton(f, text="Nur mit E-Mail", variable=self.chk_email).pack(anchor=tk.W, pady=2)
        ttk.Checkbutton(f, text="Nur mit Adresse", variable=self.chk_addr).pack(anchor=tk.W, pady=2)
        ttk.Checkbutton(f, text="Nur überfällig (Wiedervorlage < heute)",
                        variable=self.chk_overdue).pack(anchor=tk.W, pady=2)
        ttk.Checkbutton(f, text="Nur heute fällig", variable=self.chk_today).pack(anchor=tk.W, pady=2)
        ttk.Button(f, text="Filter zurücksetzen", command=self.on_reset_filter).pack(anchor=tk.W, pady=(10, 0))
        self.count_label = ttk.Label(f, text="")
        self.count_label.pack(anchor=tk.W, pady=(10, 0))
        self.tag_filter_var = tk.StringVar(value="")
        self.tag_filter_var.trace_add("write", lambda *a: self.apply_filter())
        ttk.Label(f, text="Schlagwortwolke (Klick = Filter):", font=("TkDefaultFont", 10, "bold")).pack(anchor=tk.W, pady=(12, 2))
        frame_bg = ttk.Style().lookup("TFrame", "background") or "#d9d9d9"
        self.tag_cloud = tk.Text(f, height=10, wrap=tk.WORD, relief=tk.FLAT, bg=frame_bg,
                                  cursor="arrow", highlightthickness=0)
        self.tag_cloud.pack(fill=tk.BOTH, expand=True)
        self.legend_visible = tk.BooleanVar(value=False)
        self.legend_edit = tk.BooleanVar(value=False)
        row = ttk.Frame(f)
        row.pack(anchor=tk.W, pady=(10, 0))
        ttk.Checkbutton(row, text="Legende anzeigen", variable=self.legend_visible,
                        command=self._toggle_legend).pack(side=tk.LEFT)
        ttk.Checkbutton(row, text="bearbeiten", variable=self.legend_edit,
                        command=self._toggle_legend_edit).pack(side=tk.LEFT, padx=6)
        self.legend_frame = ttk.Frame(f)
        self.legend_text = tk.Text(self.legend_frame, width=34, height=14, wrap=tk.WORD,
                                   state=tk.DISABLED)
        self.legend_text.tag_configure("feld", font=("TkDefaultFont", 9, "bold"))
        self.legend_text.tag_configure("trenner", foreground="#999999")
        self.legend_text.pack(fill=tk.BOTH, expand=True)
        self.legend_save_btn = ttk.Button(self.legend_frame, text="Legende speichern",
                                          command=self._save_legend)
        self.legend_text.bind("<KeyRelease>", lambda e: None)

    def _toggle_legend(self) -> None:
        if self.legend_visible.get():
            self.legend_frame.pack(fill=tk.BOTH, expand=True, pady=4)
        else:
            self.legend_frame.pack_forget()

    def _toggle_legend_edit(self) -> None:
        if self.legend_edit.get():
            self.legend_text.config(state=tk.NORMAL)
            self.legend_save_btn.pack(fill=tk.X, pady=2)
        else:
            self.legend_text.config(state=tk.DISABLED)
            self.legend_save_btn.pack_forget()

    def _legend_source(self) -> str:
        path = os.path.join(os.path.dirname(os.path.abspath(__file__)), LEGEND_FILE)
        if os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                return f.read()
        return LEGEND_TEXT

    def _save_legend(self) -> None:
        path = os.path.join(os.path.dirname(os.path.abspath(__file__)), LEGEND_FILE)
        with open(path, "w", encoding="utf-8") as f:
            f.write(self.legend_text.get("1.0", "end-1c"))
        self._set_status("Legende gespeichert (legende.txt).")

    def _load_legend(self) -> None:
        self.legend_text.config(state=tk.NORMAL)
        self.legend_text.delete("1.0", tk.END)
        for line in self._legend_source().splitlines():
            if not line.strip():
                continue
            if ":" in line:
                feld, rest = line.split(":", 1)
                self.legend_text.insert(tk.END, feld + ":", "feld")
                self.legend_text.insert(tk.END, rest + "\n")
            else:
                self.legend_text.insert(tk.END, line + "\n")
            self.legend_text.insert(tk.END, "─" * 30 + "\n", "trenner")
        if not self.legend_edit.get():
            self.legend_text.config(state=tk.DISABLED)

    def _legend_entry(self, field: str) -> str | None:
        for line in self._legend_source().splitlines():
            if ":" not in line:
                continue
            key = line.split(":", 1)[0]
            if field.lower() in key.lower() or key.lower() in field.lower():
                return line.strip()
        return None

    def on_info(self, field: str) -> None:
        entry = self._legend_entry(field)
        if entry:
            messagebox.showinfo(field, entry, parent=self)
        else:
            messagebox.showinfo(field, "Kein Legenden-Eintrag vorhanden.", parent=self)

    def _rebuild_filter_combos(self) -> None:
        for w in self.filter_dynamic.winfo_children():
            w.destroy()
        self.filter_combos.clear()
        for field in FILTER_FIELDS:
            if field not in self.headers:
                continue
            lrow = ttk.Frame(self.filter_dynamic)
            lrow.pack(fill=tk.X, pady=(6, 0))
            ttk.Label(lrow, text=f"{field}:").pack(side=tk.LEFT)
            if self._legend_entry(field):
                ttk.Button(lrow, text="ⓘ", width=2,
                           command=lambda f=field: self.on_info(f)).pack(side=tk.LEFT, padx=4)
            values = sorted({row[self.headers.index(field)] for row in self.rows
                             if row[self.headers.index(field)]})
            cfg = self.field_config.get(field, {})
            if cfg.get("type") == "dropdown":
                values = sorted(set(cfg.get("values", [])) | set(values))
            combo = ttk.Combobox(self.filter_dynamic, textvariable=self.filter_vars[field],
                                 values=["(alle)"] + values, state="normal", width=24)
            combo.pack(fill=tk.X)
            combo.bind("<<ComboboxSelected>>", lambda e: self.apply_filter())
            self.filter_combos[field] = combo

    def _build_list(self) -> None:
        f = self.list_frame
        ttk.Label(f, text="Ergebnisse", font=("TkDefaultFont", 11, "bold")).pack(anchor=tk.W)
        self.tree = ttk.Treeview(f, show="headings", selectmode="extended")
        vsb = ttk.Scrollbar(f, orient=tk.VERTICAL, command=self.tree.yview)
        hsb = ttk.Scrollbar(f, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        hsb.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.bind("<<TreeviewSelect>>", lambda e: self.on_select())
        self.tree.bind("<Button-1>", self.on_tree_click)

    def _init_detail_state(self) -> None:
        self.detail_win: tk.Toplevel | None = None
        self.detail_inner: ttk.Frame | None = None
        self.detail_entries: dict[int, tk.StringVar] = {}
        self.detail_texts: dict[int, tk.Text] = {}
        self.anfrage_widgets: list = []
        self.historie_widgets: list = []
        self.unverified: dict[int, set] = {}  # Kontakt-Index -> automatisch befüllte, ungeprüfte Felder

    # ---------------------------------------------------------- Datei
    def _auto_load(self) -> None:
        base = os.path.dirname(os.path.abspath(__file__))
        candidates = [os.path.join(base, AUTO_FILE),
                      os.path.join(base, "..", AUTO_FILE),
                      os.path.join(os.path.expanduser("~"), "Desktop", AUTO_FILE)]
        path = next((p for p in candidates if os.path.exists(p)), None)
        if not path:
            self._set_status(f"CRM-Datei '{AUTO_FILE}' nicht gefunden (App-Ordner oder Desktop).")
            return
        self.file_path = path
        self._load_all()

    def _load_all(self) -> None:
        try:
            from openpyxl import load_workbook
            wb = load_workbook(self.file_path, read_only=True)
            self.sheet_names = list(wb.sheetnames)
            wb.close()
        except Exception as exc:
            messagebox.showerror("Fehler", f"Datei kann nicht gelesen werden:\n{exc}")
            return
        self.load_sheet("Kontakte")
        # Anfragen-Blatt im Hintergrund laden ( fuer die Detailansicht )
        self.anfragen_headers = []
        self.anfragen_rows = []
        self.anfragen_header_row = 1
        if "Anfragen" in self.sheet_names:
            try:
                a = crm_core.load_sheet(self.file_path, "Anfragen")
                self.anfragen_headers = a["headers"]
                self.anfragen_rows = a["rows"]
                self.anfragen_header_row = a["header_row"]
                for col in ("Datum", "Anfragetext (voll)", "Outlook-Link (EntryID)"):
                    if col not in self.anfragen_headers:
                        self.anfragen_headers.append(col)
                        for r in self.anfragen_rows:
                            r.append("")
            except Exception:
                pass

    def load_sheet(self, sheet: str) -> None:
        if self.file_path:
            try:
                data = crm_core.load_sheet(self.file_path, sheet)
            except Exception as exc:
                messagebox.showerror("Fehler", str(exc))
                return
            self.headers = data["headers"]
            self.rows = data["rows"]
            self.header_row = data["header_row"]
            self._migrate_columns()
            self.dirty = False
            self.detail_index = None
            self.selected.clear()
            self.search_var.set("")
            for v in self.filter_vars.values():
                v.set("(alle)")
            self._rebuild_filter_combos()
            self._load_legend()
            self.apply_filter()
            self._set_status(f"{len(self.rows)} Datensätze geladen (Kontakte).")

    def on_save(self) -> None:
        if not self.file_path:
            self.on_save_as()
            return
        self._commit_detail()
        if self.file_path and os.path.exists(self.file_path):
            import shutil
            try:
                shutil.copy2(self.file_path, self.file_path + ".bak")
            except OSError:
                pass
        crm_core.save_sheet(self.file_path, "Kontakte", self.headers, self.rows,
                            header_row=self.header_row,
                            title="Mini-CRM" if self.header_row > 1 else None)
        if self.anfragen_headers:
            crm_core.save_sheet(self.file_path, "Anfragen", self.anfragen_headers, self.anfragen_rows,
                                header_row=self.anfragen_header_row)
        self.dirty = False
        self._set_status(f"Gespeichert: {os.path.basename(self.file_path)}")

    def on_save_as(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Speichern unter", defaultextension=".xlsx",
            initialfile=os.path.basename(self.file_path or "crm.xlsx"),
            filetypes=[("Excel-Dateien", "*.xlsx")])
        if not path:
            return
        self.file_path = path
        self.on_save()

    def _migrate_columns(self) -> None:
        # "Name" aufteilen in Vorname/Nachname; Anrede und Titel ergaenzen
        if "Name" in self.headers:
            i = self.headers.index("Name")
            self.headers[i:i + 1] = ["Vorname", "Nachname"]
            for row in self.rows:
                full = row[i] if i < len(row) else ""
                parts = full.strip().split()
                vor = " ".join(parts[:-1]) if len(parts) > 1 else ""
                nach = parts[-1] if parts else ""
                row[i:i + 1] = [vor, nach]
        for new_col in ("Anrede", "Titel"):
            if new_col not in self.headers:
                idx = self.headers.index("Vorname") if "Vorname" in self.headers else 0
                self.headers.insert(idx, new_col)
                for row in self.rows:
                    row.insert(idx, "")
        for new_col in ("Wiedervorlage am", "Wiedervorlage-Notiz"):
            if new_col not in self.headers:
                idx = self.headers.index("Status") + 1 if "Status" in self.headers else len(self.headers)
                self.headers.insert(idx, new_col)
                for row in self.rows:
                    row.insert(idx, "")
        if "Tags" not in self.headers:
            idx = self.headers.index("Status") + 1 if "Status" in self.headers else len(self.headers)
            self.headers.insert(idx, "Tags")
            for row in self.rows:
                row.insert(idx, "")
        if "Historie" not in self.headers:
            self.headers.append("Historie")
            for row in self.rows:
                row.append("")

    # ---------------------------------------------------------- Filter/Liste
    def _all_tags(self) -> dict[str, int]:
        freq: dict[str, int] = {}
        if "Tags" not in self.headers:
            return freq
        ti = self.headers.index("Tags")
        for row in self.rows:
            for t in (row[ti] if ti < len(row) else "").split(","):
                t = t.strip()
                if t:
                    freq[t] = freq.get(t, 0) + 1
        return freq

    def _rebuild_tag_cloud(self) -> None:
        tc = self.tag_cloud
        tc.config(state=tk.NORMAL)
        tc.delete("1.0", tk.END)
        tc.tag_remove("all", "1.0", tk.END)
        freq = self._all_tags()
        if not freq:
            tc.insert(tk.END, "(noch keine Tags vergeben)")
            tc.config(state=tk.DISABLED)
            return
        active = self.tag_filter_var.get().strip().lower()
        mx = max(freq.values())
        for i, (tag, n) in enumerate(sorted(freq.items(), key=lambda kv: (-kv[1], kv[0].lower()))):
            size = 9 + int(9 * (n / mx))
            tname = f"tag{i}"
            tc.tag_config(tname, font=("TkDefaultFont", size, "bold" if tag.lower() == active else "normal"),
                          foreground="#aa2200" if tag.lower() == active else "#0055aa")
            tc.tag_bind(tname, "<Button-1>", lambda e, t=tag: self._toggle_tag(t))
            tc.tag_bind(tname, "<Enter>", lambda e: tc.config(cursor="hand2"))
            tc.tag_bind(tname, "<Leave>", lambda e: tc.config(cursor="arrow"))
            tc.insert(tk.END, tag + "  ", tname)
        tc.config(state=tk.DISABLED)

    def _toggle_tag(self, tag: str) -> None:
        if self.tag_filter_var.get().strip().lower() == tag.lower():
            self.tag_filter_var.set("")
        else:
            self.tag_filter_var.set(tag)

    def on_reset_filter(self) -> None:
        self.search_var.set("")
        for v in self.filter_vars.values():
            v.set("(alle)")
        self.chk_email.set(False)
        self.chk_addr.set(False)
        self.chk_overdue.set(False)
        self.chk_today.set(False)
        self.tag_filter_var.set("")

    def apply_filter(self) -> None:
        term = self.search_var.get().strip().lower()
        active = {f: v.get() for f, v in self.filter_vars.items() if v.get() != "(alle)"}
        email_idx = self.headers.index("E-Mail") if "E-Mail" in self.headers else -1
        addr_names = ["Straße & Nr.", "PLZ", "Ort", "Postfach"]
        addr_idx = [self.headers.index(n) for n in addr_names if n in self.headers]
        self.filtered = []
        for i, row in enumerate(self.rows):
            if term and not any(term in c.lower() for c in row):
                continue
            ok = True
            for field, val in active.items():
                if row[self.headers.index(field)] != val:
                    ok = False
                    break
            if not ok:
                continue
            if self.chk_email.get() and (email_idx < 0 or not row[email_idx]):
                continue
            if self.chk_addr.get() and not any(row[j] for j in addr_idx):
                continue
            if (self.chk_overdue.get() or self.chk_today.get()) and "Wiedervorlage am" in self.headers:
                w = self.headers.index("Wiedervorlage am")
                d = crm_core.parse_date(row[w] if w < len(row) else "")
                if d is None:
                    continue
                from datetime import date
                today = date.today()
                if self.chk_overdue.get() and not d < today:
                    continue
                if self.chk_today.get() and not d == today:
                    continue
            tagf = self.tag_filter_var.get().strip().lower()
            if tagf and "Tags" in self.headers:
                ti = self.headers.index("Tags")
                tags = [t.strip().lower() for t in (row[ti] if ti < len(row) else "").split(",") if t.strip()]
                if tagf not in tags:
                    continue
            self.filtered.append(i)
        self._sort_filtered()
        self.refresh_tree()
        self._rebuild_tag_cloud()
        self.count_label.config(text=f"{len(self.filtered)} von {len(self.rows)} Datensätzen"
                                 + (f" – Tag: {tagf}" if tagf else ""))

    def _sort_filtered(self) -> None:
        if 0 <= self.sort_col < len(self.headers):
            self.filtered.sort(key=lambda i: self.rows[i][self.sort_col].lower(),
                               reverse=self.sort_reverse)

    def _gattung_tag(self, idx: int) -> str:
        g = ""
        for name in ("Gattung", "Kontakttyp", "Kategorie"):
            if name in self.headers:
                j = self.headers.index(name)
                g = self.rows[idx][j] if j < len(self.rows[idx]) else ""
                if g:
                    break
        if not g:
            g = "(ohne)"
        if g not in GATTUNG_COLORS:
            GATTUNG_COLORS[g] = GATTUNG_PALETTE[len(GATTUNG_COLORS) % len(GATTUNG_PALETTE)]
        return g

    def refresh_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        list_cols = [h for h in PREFERRED_LIST_COLS if h in self.headers]
        if len(list_cols) < 3:
            list_cols = self.headers[:5]
        self.list_col_indices = [self.headers.index(h) for h in list_cols]
        cols = ["auswahl"] + [f"c{i}" for i in range(len(list_cols))]
        self.tree["columns"] = cols
        self.tree.heading("auswahl", text="☑", command=lambda: self.on_toggle_all())
        self.tree.column("auswahl", width=36, stretch=False, anchor=tk.CENTER)
        for i, h in enumerate(list_cols):
            self.tree.heading(f"c{i}", text=h,
                              command=lambda c=self.headers.index(h): self.on_sort(c))
            self.tree.column(f"c{i}", width=max(90, min(260, len(h) * 9 + 40)), stretch=True)
        for g, color in GATTUNG_COLORS.items():
            self.tree.tag_configure(g, background=color)
        self.tree.tag_configure("overdue", background="#F8CBCB")
        from datetime import date
        w_idx = self.headers.index("Wiedervorlage am") if "Wiedervorlage am" in self.headers else -1
        for idx in self.filtered:
            values = ["☑" if idx in self.selected else ""] + [self.rows[idx][j] for j in self.list_col_indices]
            tags = [self._gattung_tag(idx)]
            if w_idx >= 0:
                d = crm_core.parse_date(self.rows[idx][w_idx] if w_idx < len(self.rows[idx]) else "")
                if d is not None and d < date.today():
                    tags.append("overdue")
            self.tree.insert("", tk.END, iid=str(idx), values=values, tags=tuple(tags))

    def on_toggle_all(self) -> None:
        if self.selected and set(self.filtered) == self.selected:
            self.selected.clear()
        else:
            self.selected = set(self.filtered)
        self.refresh_tree()

    def on_tree_click(self, event) -> None:
        col = self.tree.identify_column(event.x)
        row_id = self.tree.identify_row(event.y)
        if col == "#1" and row_id:
            idx = int(row_id)
            if idx in self.selected:
                self.selected.discard(idx)
            else:
                self.selected.add(idx)
            self.tree.set(row_id, "auswahl", "☑" if idx in self.selected else "")
            if self.detail_index == idx:
                self.detail_mark_var.set(idx in self.selected)

    def on_sort(self, col: int) -> None:
        if self.sort_col == col:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_col = col
            self.sort_reverse = False
        self._sort_filtered()
        self.refresh_tree()

    # ---------------------------------------------------------- Detail
    def _detail_has_changes(self) -> bool:
        if self.detail_index is None or self.detail_index >= len(self.rows):
            return False
        row = self.rows[self.detail_index]
        for i, var in self.detail_entries.items():
            try:
                if var.get() != (row[i] if i < len(row) else ""):
                    return True
            except tk.TclError:
                continue
        for i, t in self.detail_texts.items():
            try:
                if t.get("1.0", "end-1c") != (row[i] if i < len(row) else ""):
                    return True
            except tk.TclError:
                continue
        return False

    def _prompt_detail_changes(self) -> bool:
        """Fragt bei ungespeicherten Detail-Aenderungen nach. True = Verlassen erlaubt."""
        if not self._detail_has_changes():
            return True
        parent = self.detail_win if (self.detail_win is not None and self.detail_win.winfo_exists()) else self
        try:
            parent.lift()
            parent.focus_force()
        except tk.TclError:
            pass
        ans = messagebox.askyesnocancel(
            "Ungespeicherte Änderungen",
            "Änderungen am Datensatz übernehmen und speichern?",
            parent=parent)
        if ans is None:
            return False
        if ans:
            self._commit_detail()
            self.on_save()
        else:
            self._render_detail()
        return True

    def on_select(self) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        new = int(sel[0])
        if new == self.detail_index and self.detail_win is not None:
            try:
                self.detail_win.lift()
            except tk.TclError:
                pass
            return
        if not self._prompt_detail_changes():
            if self.detail_index is not None and self.tree.exists(str(self.detail_index)):
                self.tree.selection_set(str(self.detail_index))
            return
        self.detail_index = new
        self.open_detail_popup()

    def open_detail_popup(self) -> None:
        """Detailansicht als eigenes Fenster (Tabs: Details – später Historie etc.)."""
        if self.detail_win is not None:
            try:
                if self.detail_win.winfo_exists():
                    self.detail_win.destroy()
            except tk.TclError:
                pass
        win = tk.Toplevel(self)
        win.geometry("760x640")
        win.minsize(560, 420)
        self.detail_win = win
        notebook = ttk.Notebook(win)
        self.detail_notebook = notebook
        notebook.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        tab = ttk.Frame(notebook, padding=6)
        notebook.add(tab, text="Details")
        canvas = tk.Canvas(tab, highlightthickness=0)
        vsb = ttk.Scrollbar(tab, orient=tk.VERTICAL, command=canvas.yview)
        self.detail_inner = ttk.Frame(canvas)
        self.detail_inner.bind("<Configure>",
                               lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.detail_inner, anchor=tk.NW)
        canvas.configure(yscrollcommand=vsb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        atab = ttk.Frame(notebook, padding=6)
        notebook.add(atab, text="Anfragen")
        acanvas = tk.Canvas(atab, highlightthickness=0)
        avsb = ttk.Scrollbar(atab, orient=tk.VERTICAL, command=acanvas.yview)
        self.anfragen_tab_inner = ttk.Frame(acanvas)
        self.anfragen_tab_inner.bind("<Configure>",
                                     lambda e: acanvas.configure(scrollregion=acanvas.bbox("all")))
        acanvas.create_window((0, 0), window=self.anfragen_tab_inner, anchor=tk.NW)
        acanvas.configure(yscrollcommand=avsb.set)
        acanvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        avsb.pack(side=tk.RIGHT, fill=tk.Y)
        htab = ttk.Frame(notebook, padding=6)
        notebook.add(htab, text="Historie")
        hcanvas = tk.Canvas(htab, highlightthickness=0)
        hvsb = ttk.Scrollbar(htab, orient=tk.VERTICAL, command=hcanvas.yview)
        self.historie_tab_inner = ttk.Frame(hcanvas)
        self.historie_tab_inner.bind("<Configure>",
                                     lambda e: hcanvas.configure(scrollregion=hcanvas.bbox("all")))
        hcanvas.create_window((0, 0), window=self.historie_tab_inner, anchor=tk.NW)
        hcanvas.configure(yscrollcommand=hvsb.set)
        hcanvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        hvsb.pack(side=tk.RIGHT, fill=tk.Y)
        win.protocol("WM_DELETE_WINDOW", self.on_detail_close)
        self._render_detail()
        self._fill_anfragen_tab()
        self._fill_historie_tab()

    def on_close(self) -> None:
        if not self._prompt_detail_changes():
            return
        if self.detail_win is not None:
            try:
                self.detail_win.destroy()
            except tk.TclError:
                pass
            self.detail_win = None
            self.detail_inner = None
            self.detail_entries.clear()
            self.detail_texts.clear()
        if self.dirty:
            try:
                self.lift()
                self.focus_force()
            except tk.TclError:
                pass
            ans = messagebox.askyesnocancel("Ungespeicherte Änderungen",
                                            "Vor dem Beenden speichern?", parent=self)
            if ans is None:
                return
            if ans:
                self.on_save()
        self.destroy()

    def _sections_for_headers(self) -> list[tuple[str, list[int]]]:
        assigned: dict[int, str] = {}
        groups = []
        hidden = set(self.headers.index(h) for h in HIDDEN_FIELDS if h in self.headers)
        for title, names in SECTIONS:
            idxs = [self.headers.index(n) for n in names
                    if n in self.headers and self.headers.index(n) not in hidden]
            for i in idxs:
                assigned[i] = title
            if idxs:
                groups.append((title, idxs))
        rest = [i for i in range(len(self.headers)) if i not in assigned and i not in hidden]
        if rest:
            groups.append((SONSTIGES, rest))
        return groups

    def on_detail_close(self) -> None:
        if self._prompt_detail_changes():
            if self.detail_win is not None:
                try:
                    self.detail_win.destroy()
                except tk.TclError:
                    pass
            self.detail_win = None
            self.detail_inner = None
            self.detail_entries.clear()
            self.detail_texts.clear()

    def _match_anfragen(self, idx: int) -> list[int]:
        if not self.anfragen_headers or not self.anfragen_rows:
            return []
        row = self.rows[idx]
        def g(name):
            return row[self.headers.index(name)] if name in self.headers and self.headers.index(name) < len(row) else ""
        email = g("E-Mail").strip().lower()
        name = " ".join(x for x in [g("Vorname"), g("Nachname")] if x).strip().lower()
        ai = {h: i for i, h in enumerate(self.anfragen_headers)}
        out = []
        for j, a in enumerate(self.anfragen_rows):
            amail = (a[ai["E-Mail"]] if "E-Mail" in ai and ai["E-Mail"] < len(a) else "").strip().lower()
            zug = (a[ai["Zugeordneter Kontakt"]] if "Zugeordneter Kontakt" in ai and ai["Zugeordneter Kontakt"] < len(a) else "").strip().lower()
            if email and amail and email in amail:
                out.append(j)
            elif name and zug and (name in zug or zug in name):
                out.append(j)
        return out

    def _fill_anfragen_tab(self) -> None:
        if self.detail_win is None or not hasattr(self, "anfragen_tab_inner") or self.detail_index is None:
            return
        for w in self.anfragen_tab_inner.winfo_children():
            w.destroy()
        self.anfrage_widgets = []
        row = self.rows[self.detail_index]
        def g(name):
            return row[self.headers.index(name)] if name in self.headers and self.headers.index(name) < len(row) else ""
        name = " ".join(x for x in [g("Vorname"), g("Nachname")] if x) or g("Organisation")
        ttk.Label(self.anfragen_tab_inner, text=f"Anfragen von: {name}",
                  font=("TkDefaultFont", 11, "bold")).pack(anchor=tk.W, pady=(0, 8))
        ai = {h: i for i, h in enumerate(self.anfragen_headers)}
        indices = self._match_anfragen(self.detail_index)
        for j in indices:
            a = self.anfragen_rows[j]
            nr = a[ai["Nr."]] if "Nr." in ai and ai["Nr."] < len(a) else str(j + 1)
            box = ttk.LabelFrame(self.anfragen_tab_inner, text=f"Anfrage {nr}", padding=6)
            box.pack(fill=tk.X, pady=4)
            datum_var = tk.StringVar(value=a[ai["Datum"]] if "Datum" in ai and ai["Datum"] < len(a) else "")
            ttk.Label(box, text="Datum:", width=10, anchor=tk.W).grid(row=0, column=0, sticky=tk.W)
            ttk.Entry(box, textvariable=datum_var, width=20).grid(row=0, column=1, sticky=tk.W, padx=4)
            betr_var = tk.StringVar(value=a[ai["Betreff"]] if "Betreff" in ai and ai["Betreff"] < len(a) else "")
            ttk.Label(box, text="Betreff:", width=10, anchor=tk.W).grid(row=1, column=0, sticky=tk.W)
            ttk.Entry(box, textvariable=betr_var, width=70).grid(row=1, column=1, sticky=tk.EW, padx=4)
            ttk.Label(box, text="Anfragetext:", width=10, anchor=tk.NW).grid(row=2, column=0, sticky=tk.NW)
            voll = a[ai["Anfragetext (voll)"]] if "Anfragetext (voll)" in ai and ai["Anfragetext (voll)"] < len(a) else ""
            if not voll and "Textauszug (Anfang, gekürzt)" in ai and ai["Textauszug (Anfang, gekürzt)"] < len(a):
                voll = a[ai["Textauszug (Anfang, gekürzt)"]]
            t = tk.Text(box, width=80, height=8, wrap=tk.WORD)
            t.insert("1.0", voll)
            t.grid(row=2, column=1, sticky=tk.EW, padx=4, pady=2)
            box.columnconfigure(1, weight=1)
            ttk.Button(box, text="Anfrage löschen",
                       command=lambda jj=j: self.on_delete_anfrage(jj)).grid(row=3, column=1, sticky=tk.W, pady=4)
            mv = ttk.Frame(box)
            mv.grid(row=3, column=1, sticky=tk.E, pady=4)
            ttk.Button(mv, text="▲", width=2,
                       command=lambda jj=j: self.on_move_anfrage(jj, -1)).pack(side=tk.LEFT)
            ttk.Button(mv, text="▼", width=2,
                       command=lambda jj=j: self.on_move_anfrage(jj, 1)).pack(side=tk.LEFT, padx=2)
            eid = a[ai["Outlook-Link (EntryID)"]] if "Outlook-Link (EntryID)" in ai and ai["Outlook-Link (EntryID)"] < len(a) else ""
            if eid:
                ttk.Button(box, text="In Outlook öffnen",
                           command=lambda e=eid: self.on_open_in_outlook(e)).grid(row=4, column=1, sticky=tk.W, pady=2)
            ttk.Button(box, text="Historie-Eintrag dazu anlegen",
                       command=lambda nnr=nr: self.on_add_historie(nnr)).grid(row=5, column=1, sticky=tk.W, pady=2)
            self.anfrage_widgets.append((j, datum_var, betr_var, t))
        if not indices:
            ttk.Label(self.anfragen_tab_inner, text="Keine Anfragen zugeordnet.").pack(anchor=tk.W)
        btnrow = ttk.Frame(self.anfragen_tab_inner)
        btnrow.pack(fill=tk.X, pady=8)
        ttk.Button(btnrow, text="Anfragen-Änderungen übernehmen",
                   command=self._commit_anfragen).pack(side=tk.LEFT)
        ttk.Button(btnrow, text="Neue Anfrage hinzufügen …",
                   command=self.on_add_anfrage).pack(side=tk.LEFT, padx=8)
        ttk.Button(btnrow, text="Nach Datum sortieren (neueste zuerst)",
                   command=self.on_sort_anfragen).pack(side=tk.LEFT, padx=8)
        if hasattr(self, "detail_notebook"):
            self.detail_notebook.tab(1, text=f"Anfragen ({len(indices)})")

    def on_delete_anfrage(self, j: int) -> None:
        if not (0 <= j < len(self.anfragen_rows)):
            return
        if not messagebox.askyesno("Anfrage löschen", "Diese Anfrage wirklich löschen?", parent=self.detail_win):
            return
        del self.anfragen_rows[j]
        self.dirty = True
        self._fill_anfragen_tab()
        self._set_status("Anfrage gelöscht (noch nicht gespeichert – Strg+S).")

    TAG_RULES_FILE = "tagregeln.txt"

    def _tag_rules(self) -> dict[str, list[str]]:
        path = os.path.join(os.path.dirname(os.path.abspath(__file__)), self.TAG_RULES_FILE)
        rules: dict[str, list[str]] = {}
        try:
            with open(path, encoding="utf-8") as f:
                for l in f:
                    l = l.strip()
                    if l and not l.startswith("#") and ":" in l:
                        tag, kws = l.split(":", 1)
                        rules[tag.strip()] = [k.strip().lower() for k in kws.split(",") if k.strip()]
        except OSError:
            pass
        return rules

    def on_suggest_tags(self) -> None:
        if self.detail_index is None:
            return
        ai = {h: i for i, h in enumerate(self.anfragen_headers)}
        texts = []
        for j in self._match_anfragen(self.detail_index):
            a = self.anfragen_rows[j]
            for col in ("Anfragetext (voll)", "Betreff", "Textauszug (Anfang, gekürzt)"):
                if col in ai and ai[col] < len(a):
                    texts.append(a[ai[col]])
        blob = " ".join(texts).lower()
        rules = self._tag_rules()
        ti = self.headers.index("Tags") if "Tags" in self.headers else -1
        current = set()
        if ti >= 0:
            current = {t.strip().lower() for t in (self.rows[self.detail_index][ti] if ti < len(self.rows[self.detail_index]) else "").split(",") if t.strip()}
        suggestions = [tag for tag, kws in rules.items()
                       if tag.lower() not in current and any(k in blob for k in kws)]
        if not suggestions:
            messagebox.showinfo("Tags vorschlagen", "Keine passenden Schlagwörter in den verknüpften Anfragen gefunden.",
                                parent=self.detail_win)
            return
        dlg = tk.Toplevel(self.detail_win)
        dlg.title("Tags aus Anfragen vorgeschlagen")
        dlg.transient(self.detail_win)
        dlg.grab_set()
        ttk.Label(dlg, text="Zutreffende Tags (aus den Anfragetexten):").pack(anchor=tk.W, padx=10, pady=(10, 4))
        checks = []
        for tag in suggestions:
            v = tk.BooleanVar(value=True)
            checks.append((v, tag))
            ttk.Checkbutton(dlg, text=tag, variable=v).pack(anchor=tk.W, padx=20)

        def apply() -> None:
            add = [t for v, t in checks if v.get()]
            if add and ti >= 0:
                row = self.rows[self.detail_index]
                existing = [t.strip() for t in (row[ti] if ti < len(row) else "").split(",") if t.strip()]
                for t in add:
                    if t.lower() not in {e.lower() for e in existing}:
                        existing.append(t)
                row[ti] = ", ".join(existing)
                self.dirty = True
                self.apply_filter()
                self._render_detail()
            dlg.destroy()

        ttk.Button(dlg, text="Tags übernehmen", command=apply).pack(pady=8)

    # ---------------------------------------------------------- Historie-Tab
    def _historie_entries(self) -> list[list[str]]:
        if self.detail_index is None or "Historie" not in self.headers:
            return []
        hi = self.headers.index("Historie")
        raw = self.rows[self.detail_index][hi] if hi < len(self.rows[self.detail_index]) else ""
        out = []
        for line in raw.split("\n"):
            line = line.strip()
            if not line:
                continue
            parts = [p.strip() for p in line.split("|")]
            while len(parts) < 3:
                parts.append("")
            out.append(parts[:3])  # [datum, text, anfrage-nr]
        return out

    def _fill_historie_tab(self) -> None:
        if self.detail_win is None or not hasattr(self, "historie_tab_inner") or self.detail_index is None:
            return
        for w in self.historie_tab_inner.winfo_children():
            w.destroy()
        self.historie_widgets = []
        row = self.rows[self.detail_index]
        def g(name):
            return row[self.headers.index(name)] if name in self.headers and self.headers.index(name) < len(row) else ""
        name = " ".join(x for x in [g("Vorname"), g("Nachname")] if x) or g("Organisation")
        ttk.Label(self.historie_tab_inner, text=f"Historie: {name}",
                  font=("TkDefaultFont", 11, "bold")).pack(anchor=tk.W, pady=(0, 8))
        entries = self._historie_entries()
        for k, (datum, text, anr) in enumerate(entries):
            box = ttk.LabelFrame(self.historie_tab_inner, text=f"Eintrag {k + 1}", padding=6)
            box.pack(fill=tk.X, pady=4)
            dv = tk.StringVar(value=datum)
            tv = tk.StringVar(value=text)
            av = tk.StringVar(value=anr)
            ttk.Label(box, text="Datum:", width=12, anchor=tk.W).grid(row=0, column=0, sticky=tk.W)
            ttk.Entry(box, textvariable=dv, width=16).grid(row=0, column=1, sticky=tk.W, padx=4)
            ttk.Label(box, text="Anfrage-Nr.:", width=12, anchor=tk.W).grid(row=0, column=2, sticky=tk.W, padx=(8, 0))
            ttk.Entry(box, textvariable=av, width=8).grid(row=0, column=3, sticky=tk.W, padx=4)
            ttk.Label(box, text="Text:", width=12, anchor=tk.NW).grid(row=1, column=0, sticky=tk.NW)
            ttk.Entry(box, textvariable=tv, width=80).grid(row=1, column=1, columnspan=3, sticky=tk.EW, padx=4, pady=2)
            ttk.Button(box, text="Eintrag löschen",
                       command=lambda kk=k: self.on_delete_historie(kk)).grid(row=2, column=3, sticky=tk.E, pady=4)
            box.columnconfigure(1, weight=1)
            self.historie_widgets.append((dv, tv, av))
        if not entries:
            ttk.Label(self.historie_tab_inner, text="Noch keine Einträge.").pack(anchor=tk.W)
        btnrow = ttk.Frame(self.historie_tab_inner)
        btnrow.pack(fill=tk.X, pady=8)
        ttk.Button(btnrow, text="Neuer Eintrag …", command=self.on_add_historie).pack(side=tk.LEFT)
        ttk.Button(btnrow, text="Historie-Änderungen übernehmen",
                   command=self._commit_historie).pack(side=tk.LEFT, padx=8)
        if hasattr(self, "detail_notebook"):
            self.detail_notebook.tab(2, text=f"Historie ({len(entries)})")

    def _commit_historie(self) -> None:
        if "Historie" not in self.headers or self.detail_index is None:
            return
        hi = self.headers.index("Historie")
        lines = []
        for dv, tv, av in self.historie_widgets:
            d, t, a = dv.get().strip(), tv.get().strip(), av.get().strip()
            if d or t or a:
                lines.append(" | ".join([d, t, a]))
        self.rows[self.detail_index][hi] = "\n".join(lines)
        self.dirty = True
        self._fill_historie_tab()
        self._set_status("Historie geändert (noch nicht gespeichert – Strg+S).")

    def on_delete_historie(self, k: int) -> None:
        self._commit_historie()
        entries = self._historie_entries()
        if 0 <= k < len(entries):
            entries.pop(k)
            hi = self.headers.index("Historie")
            self.rows[self.detail_index][hi] = "\n".join(" | ".join(e) for e in entries)
            self.dirty = True
            self._fill_historie_tab()

    def on_add_historie(self, anfrage_nr: str = "") -> None:
        self._commit_historie()
        from datetime import date
        hi = self.headers.index("Historie")
        cur = self.rows[self.detail_index][hi]
        line = f"{date.today().strftime('%d.%m.%Y')} |  | {anfrage_nr}"
        self.rows[self.detail_index][hi] = (cur + "\n" + line).strip("\n") if cur else line
        self.dirty = True
        self._fill_historie_tab()

    def on_mark_checked(self, field: str) -> None:
        if self.detail_index in self.unverified:
            self.unverified[self.detail_index].discard(field)
            if not self.unverified[self.detail_index]:
                del self.unverified[self.detail_index]
        self._render_detail()

    def on_open_in_outlook(self, entry_id: str) -> None:
        try:
            import win32com.client
        except ImportError:
            messagebox.showinfo("Outlook", "pywin32 fehlt – bitte App neu starten (Auto-Installation).",
                                parent=self.detail_win)
            return
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            ns = outlook.GetNamespace("MAPI")
            ns.GetItemFromID(entry_id).Display()
        except Exception as exc:
            messagebox.showerror("Outlook", f"Mail kann nicht geöffnet werden:\n{exc}", parent=self.detail_win)

    def on_move_anfrage(self, j: int, delta: int) -> None:
        k = j + delta
        if not (0 <= j < len(self.anfragen_rows)) or not (0 <= k < len(self.anfragen_rows)):
            return
        self.anfragen_rows[j], self.anfragen_rows[k] = self.anfragen_rows[k], self.anfragen_rows[j]
        self.dirty = True
        self._fill_anfragen_tab()

    def on_sort_anfragen(self) -> None:
        ai = {h: i for i, h in enumerate(self.anfragen_headers)}
        di = ai.get("Datum", -1)
        from datetime import datetime
        def key(a):
            v = a[di] if 0 <= di < len(a) else ""
            for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d.%m.%y"):
                try:
                    return (True, datetime.strptime(v.strip(), fmt).timestamp())
                except ValueError:
                    pass
            return (False, 0)  # ohne Datum ans Ende
        self.anfragen_rows.sort(key=key, reverse=True)
        self.dirty = True
        self._fill_anfragen_tab()
        self._set_status("Anfragen chronologisch sortiert (neueste zuerst, noch nicht gespeichert – Strg+S).")

    def on_add_anfrage(self) -> None:
        if self.detail_index is None:
            return
        row = self.rows[self.detail_index]
        def g(name):
            return row[self.headers.index(name)] if name in self.headers and self.headers.index(name) < len(row) else ""
        ai = {h: i for i, h in enumerate(self.anfragen_headers)}
        new = [""] * len(self.anfragen_headers)
        if "Nr." in ai:
            nums = []
            for a in self.anfragen_rows:
                try:
                    nums.append(int(str(a[ai["Nr."]]).strip()))
                except (ValueError, IndexError):
                    pass
            new[ai["Nr."]] = str(max(nums) + 1 if nums else 1)
        if "Zugeordneter Kontakt" in ai:
            new[ai["Zugeordneter Kontakt"]] = " ".join(x for x in [g("Vorname"), g("Nachname")] if x)
        if "E-Mail" in ai:
            new[ai["E-Mail"]] = g("E-Mail")
        if "Absender" in ai:
            new[ai["Absender"]] = " ".join(x for x in [g("Vorname"), g("Nachname")] if x)
        self.anfragen_rows.append(new)
        self.dirty = True
        self._fill_anfragen_tab()
        self._set_status("Neue Anfrage angelegt (noch nicht gespeichert – Strg+S).")

    def _commit_anfragen(self) -> None:
        ai = {h: i for i, h in enumerate(self.anfragen_headers)}
        for j, datum_var, betr_var, t in self.anfrage_widgets:
            a = self.anfragen_rows[j]
            while len(a) < len(self.anfragen_headers):
                a.append("")
            if "Datum" in ai:
                a[ai["Datum"]] = datum_var.get()
            if "Betreff" in ai:
                a[ai["Betreff"]] = betr_var.get()
            if "Anfragetext (voll)" in ai:
                a[ai["Anfragetext (voll)"]] = t.get("1.0", "end-1c")
        self.dirty = True
        self._set_status("Anfragen geändert (noch nicht gespeichert – Strg+S).")

    def _render_detail(self) -> None:
        if self.detail_inner is None:
            return
        for w in self.detail_inner.winfo_children():
            w.destroy()
        self.detail_entries.clear()
        self.detail_texts.clear()
        if self.detail_index is None or self.detail_index >= len(self.rows):
            return
        if self.detail_win is not None:
            row0 = self.rows[self.detail_index]
            vor0 = row0[self.headers.index("Vorname")] if "Vorname" in self.headers else ""
            nach0 = row0[self.headers.index("Nachname")] if "Nachname" in self.headers else ""
            self.detail_win.title(" – ".join(p for p in [APP_TITLE, " ".join(x for x in [vor0, nach0] if x)] if p))
        row = self.rows[self.detail_index]
        vor = row[self.headers.index("Vorname")] if "Vorname" in self.headers else ""
        nach = row[self.headers.index("Nachname")] if "Nachname" in self.headers else ""
        org = row[self.headers.index("Organisation")] if "Organisation" in self.headers else ""
        head_text = " ".join(p for p in [vor, nach] if p) or org or f"Datensatz {self.detail_index + 1}"
        head = ttk.Label(self.detail_inner, text=head_text,
                         font=("TkDefaultFont", 12, "bold"))
        head.pack(anchor=tk.W, pady=(0, 6))
        ttk.Button(self.detail_inner, text="Bei Google recherchieren …",
                   command=lambda: self.on_google_search()).pack(anchor=tk.W, pady=(0, 6))
        ttk.Button(self.detail_inner, text="Tags aus Anfragen vorschlagen …",
                   command=self.on_suggest_tags).pack(anchor=tk.W, pady=(0, 6))
        self.detail_mark_var.set(self.detail_index in self.selected)
        ttk.Checkbutton(self.detail_inner, text=" Für CSV-Export vormerken",
                        variable=self.detail_mark_var,
                        command=self.on_toggle_detail_mark).pack(anchor=tk.W, pady=(0, 6))
        for title, idxs in self._sections_for_headers():
            box = ttk.LabelFrame(self.detail_inner, text=title, padding=6)
            box.pack(fill=tk.X, pady=4)
            for i in idxs:
                lcell = ttk.Frame(box)
                lcell.grid(row=i, column=0, sticky=tk.NW, pady=1)
                ttk.Label(lcell, text=self.headers[i], width=20, anchor=tk.W).pack(side=tk.LEFT)
                if self._legend_entry(self.headers[i]):
                    ttk.Button(lcell, text="ⓘ", width=2,
                               command=lambda f=self.headers[i]: self.on_info(f)).pack(side=tk.LEFT, padx=2)
                if (self.detail_index in self.unverified
                        and self.headers[i] in self.unverified[self.detail_index]):
                    ttk.Button(lcell, text="geprüft ✓", width=9,
                               command=lambda f=self.headers[i]: self.on_mark_checked(f)).pack(side=tk.LEFT, padx=2)
                value = row[i] if i < len(row) else ""
                if self.headers[i] in LONG_TEXT_FIELDS:
                    t = tk.Text(box, width=44, height=5, wrap=tk.WORD)
                    t.insert("1.0", value)
                    t.grid(row=i, column=1, sticky=tk.EW, pady=1, padx=(6, 0))
                    self.detail_texts[i] = t
                elif self._field_type(self.headers[i]) == "dropdown":
                    values = list(self.field_config.get(self.headers[i], {}).get("values", []))
                    if value and value not in values:
                        values.append(value)
                    var = tk.StringVar(value=value)
                    combo = ttk.Combobox(box, textvariable=var, values=values, state="readonly", width=42)
                    combo.grid(row=i, column=1, sticky=tk.EW, pady=1, padx=(6, 0))
                    self.detail_entries[i] = var
                else:
                    var = tk.StringVar(value=value)
                    e = ttk.Entry(box, textvariable=var, width=44)
                    e.grid(row=i, column=1, sticky=tk.EW, pady=1, padx=(6, 0))
                    self.detail_entries[i] = var
            box.columnconfigure(1, weight=1)
        btns = ttk.Frame(self.detail_inner)
        btns.pack(fill=tk.X, pady=8)
        ttk.Button(btns, text="Änderungen übernehmen", command=self._commit_detail).pack(side=tk.LEFT)
        ttk.Button(btns, text="Verwerfen", command=self._render_detail).pack(side=tk.LEFT, padx=4)
        ttk.Button(btns, text="Datensatz löschen", command=self.on_delete_row).pack(side=tk.LEFT, padx=4)

    def on_toggle_detail_mark(self) -> None:
        if self.detail_index is None:
            return
        if self.detail_mark_var.get():
            self.selected.add(self.detail_index)
        else:
            self.selected.discard(self.detail_index)
        if self.tree.exists(str(self.detail_index)):
            self.tree.set(str(self.detail_index), "auswahl",
                          "☑" if self.detail_index in self.selected else "")

    def _field_type(self, name: str) -> str:
        return self.field_config.get(name, {}).get("type", "text")

    def _commit_detail(self) -> None:
        if self.detail_index is None or self.detail_index >= len(self.rows):
            return
        import re
        problems = []
        for i, var in self.detail_entries.items():
            val = var.get()
            ftype = self._field_type(self.headers[i])
            if ftype == "phone" and val.strip() and not re.fullmatch(r"[+0-9][0-9\-() /]{2,}", val.strip()):
                problems.append(f"{self.headers[i]}: '{val}' sieht nicht wie eine Telefonnummer aus")
            if ftype == "email" and val.strip() and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", val.strip()):
                problems.append(f"{self.headers[i]}: '{val}' sieht nicht wie eine E-Mail-Adresse aus")
            self.rows[self.detail_index][i] = val
        for i, t in self.detail_texts.items():
            self.rows[self.detail_index][i] = t.get("1.0", "end-1c")
        self.dirty = True
        self.refresh_tree()
        if problems:
            messagebox.showwarning("Format-Hinweis", "Bitte prüfen:\n" + "\n".join(problems))
        self._set_status("Änderungen übernommen (noch nicht gespeichert – Strg+S).")

    def on_google_search(self) -> None:
        import webbrowser
        from urllib.parse import quote
        if self.detail_index is None or self.detail_index >= len(self.rows):
            return
        row = self.rows[self.detail_index]
        def g(name):
            return row[self.headers.index(name)] if name in self.headers and self.headers.index(name) < len(row) else ""
        parts = [p for p in [g("Vorname"), g("Nachname"), g("Organisation")] if p]
        addr_idx = [self.headers.index(n) for n in
                    ["Straße & Nr.", "PLZ", "Ort"] if n in self.headers]
        has_addr = any(row[j] for j in addr_idx if j < len(row))
        query = " ".join(parts)
        if not has_addr:
            query += " Adresse Postanschrift"
        webbrowser.open("https://www.google.com/search?q=" + quote(query))

    def on_delete_row(self) -> None:
        targets = [int(iid) for iid in self.tree.selection()] or (
            [self.detail_index] if self.detail_index is not None else [])
        if not targets:
            messagebox.showinfo("Löschen", "Bitte zuerst Datensätze markieren.")
            return
        if not messagebox.askyesno("Löschen", f"{len(targets)} Datensatz/Datensätze wirklich löschen?"):
            return
        for i in sorted(targets, reverse=True):
            del self.rows[i]
            self.selected.discard(i)
        self.dirty = True
        self.detail_index = None
        self.apply_filter()
        self._render_detail()

    def on_add_column(self) -> None:
        name = simpledialog.askstring("Feld hinzufügen", "Name des neuen Feldes:", parent=self)
        if not name or not name.strip():
            return
        name = name.strip()
        if name in self.headers:
            messagebox.showwarning("Feld existiert", f"'{name}' gibt es bereits.")
            return
        self.headers.append(name)
        for row in self.rows:
            row.append("")
        self.dirty = True
        self._rebuild_filter_combos()
        self.refresh_tree()
        self._render_detail()

    # ---------------------------------------------------------- Assistent
    def on_wizard(self) -> None:
        if not self.headers:
            messagebox.showinfo("Assistent", "Bitte zuerst eine Datei öffnen.")
            return
        steps = [(title, idxs) for title, idxs in self._sections_for_headers() if title != SONSTIGES]
        hidden = {self.headers.index(h) for h in HIDDEN_FIELDS if h in self.headers}
        steps = [(t, [i for i in idxs if i not in hidden]) for t, idxs in steps]
        steps = [(t, idxs) for t, idxs in steps if idxs]
        rest = [i for i in range(len(self.headers))
                if all(i not in idxs for _, idxs in steps)]
        if rest:
            steps.append((SONSTIGES, rest))
        dlg = tk.Toplevel(self)
        dlg.title("Neuer Datensatz")
        dlg.geometry("640x520")
        dlg.transient(self)
        dlg.grab_set()
        state = {"step": 0, "vars": {}}

        def render_step() -> None:
            for w in dlg.winfo_children():
                w.destroy()
            title, idxs = steps[state["step"]]
            ttk.Label(dlg, text=f"Schritt {state['step'] + 1} von {len(steps)}: {title}",
                      font=("TkDefaultFont", 11, "bold")).pack(anchor=tk.W, padx=12, pady=(12, 4))
            frame = ttk.Frame(dlg, padding=12)
            frame.pack(fill=tk.BOTH, expand=True, padx=12)
            for r, i in enumerate(idxs):
                ttk.Label(frame, text=self.headers[i], width=28, anchor=tk.W).grid(row=r, column=0, sticky=tk.W, pady=2)
                var = state["vars"].get(i)
                if var is None:
                    var = tk.StringVar()
                    state["vars"][i] = var
                ttk.Entry(frame, textvariable=var, width=50).grid(row=r, column=1, sticky=tk.EW, pady=2, padx=6)
            frame.columnconfigure(1, weight=1)
            nav = ttk.Frame(dlg, padding=12)
            nav.pack(fill=tk.X, side=tk.BOTTOM)
            if state["step"] > 0:
                ttk.Button(nav, text="Zurück", command=lambda: step(-1)).pack(side=tk.LEFT)
            if state["step"] < len(steps) - 1:
                ttk.Button(nav, text="Weiter", command=lambda: step(1)).pack(side=tk.RIGHT)
            else:
                ttk.Button(nav, text="Anlegen", command=finish).pack(side=tk.RIGHT)

        def step(d: int) -> None:
            state["step"] += d
            render_step()

        def finish() -> None:
            new_row = [""] * len(self.headers)
            for i, var in state["vars"].items():
                new_row[i] = var.get()
            self.rows.append(new_row)
            self.dirty = True
            dlg.destroy()
            self.apply_filter()
            self.detail_index = len(self.rows) - 1
            self.tree.selection_set(str(self.detail_index))
            self._render_detail()
            self._set_status("Neuer Datensatz angelegt (noch nicht gespeichert – Strg+S).")

        render_step()

    # ---------------------------------------------------------- Feld-Konfiguration
    def on_field_config(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Feldinhalte definieren")
        dlg.geometry("620x520")
        dlg.transient(self)
        dlg.grab_set()
        ttk.Label(dlg, text="Typ je Feld wählen; bei „dropdown“ die erlaubten Werte (Komma-getrennt).",
                  wraplength=580).pack(anchor=tk.W, padx=12, pady=(10, 4))
        frame = ttk.Frame(dlg)
        frame.pack(fill=tk.BOTH, expand=True, padx=12)
        canvas = tk.Canvas(frame, highlightthickness=0)
        sb = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor=tk.NW)
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        entries = {}
        for r, h in enumerate(self.headers):
            cfg = self.field_config.get(h, {"type": "text", "values": []})
            ttk.Label(inner, text=h, width=30, anchor=tk.W).grid(row=r, column=0, sticky=tk.W, pady=1)
            tvar = tk.StringVar(value=cfg.get("type", "text"))
            ttk.Combobox(inner, textvariable=tvar, state="readonly", width=10,
                         values=["text", "dropdown", "phone", "email"]).grid(row=r, column=1, pady=1, padx=4)
            vvar = tk.StringVar(value=", ".join(cfg.get("values", [])))
            ttk.Entry(inner, textvariable=vvar, width=34).grid(row=r, column=2, sticky=tk.EW, pady=1)
            entries[h] = (tvar, vvar)
        inner.columnconfigure(2, weight=1)

        def save() -> None:
            for h, (tvar, vvar) in entries.items():
                self.field_config[h] = {"type": tvar.get(),
                                         "values": [v.strip() for v in vvar.get().split(",") if v.strip()]}
            crm_core.save_field_config(
                os.path.join(os.path.dirname(os.path.abspath(__file__)), crm_core.FIELD_CONFIG_FILE),
                self.field_config)
            dlg.destroy()
            self._rebuild_filter_combos()
            self._render_detail()
            self._set_status("Feld-Konfiguration gespeichert (feldconfig.json).")

        ttk.Button(dlg, text="Speichern", command=save).pack(pady=8)

    def _outlook_accounts(self) -> list[str]:
        path = os.path.join(os.path.dirname(os.path.abspath(__file__)), OUTLOOK_ACCOUNTS_FILE)
        if os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                accs = [l.strip().lower() for l in f if l.strip() and not l.startswith("#")]
            if accs:
                return accs
        return [DEFAULT_OUTLOOK_ACCOUNT.lower()]

    def _load_seen(self) -> tuple[set, "object | None"]:
        """Liefert (gesehene Mails, last-sync-Zeitstempel oder None)."""
        from datetime import datetime
        path = os.path.join(os.path.dirname(os.path.abspath(__file__)), OUTLOOK_SEEN_FILE)
        keys, last_sync = set(), None
        try:
            with open(path, encoding="utf-8") as f:
                for l in f:
                    l = l.rstrip("\n")
                    if l.startswith("# last-sync:"):
                        try:
                            last_sync = datetime.fromisoformat(l.split(":", 1)[1].strip())
                        except ValueError:
                            pass
                    elif "|" in l:
                        keys.add(tuple(l.split("|", 1)))
        except OSError:
            pass
        return keys, last_sync

    def _save_seen(self, keys: set, last_sync=None) -> None:
        from datetime import datetime
        path = os.path.join(os.path.dirname(os.path.abspath(__file__)), OUTLOOK_SEEN_FILE)
        old, _ = self._load_seen()
        all_keys = old | set(keys)
        with open(path, "w", encoding="utf-8") as f:
            if last_sync is not None:
                f.write("# last-sync: " + last_sync.isoformat(timespec="seconds") + "\n")
            for k in sorted(all_keys):
                f.write(f"{k[0]}|{k[1]}\n")

    # ---------------------------------------------------------- Outlook-Abgleich
    def on_outlook_sync(self) -> None:
        try:
            import win32com.client  # noqa: F401
        except ImportError:
            messagebox.showinfo(
                "Outlook-Abgleich",
                "Das Modul 'pywin32' fehlt.\nInstallation einmalig:\n"
                "  py -3 -m pip install --user pywin32\n"
                "Danach die App neu starten.")
            return
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            ns = outlook.GetNamespace("MAPI")
            prog = tk.Toplevel(self)
            prog.title("Outlook-Abgleich")
            prog_var = tk.StringVar(value="Lese Postfach …")
            ttk.Label(prog, textvariable=prog_var, padding=(12, 12, 12, 4)).pack()
            pb = ttk.Progressbar(prog, mode="determinate", length=360)
            pb.pack(padx=12, pady=(0, 12))
            prog.update()
            accounts = self._outlook_accounts()
            stores = []
            try:
                for acc in ns.Accounts:
                    smtp = (acc.SmtpAddress or "").strip().lower()
                    if not accounts or smtp in accounts:
                        try:
                            stores.append((smtp or acc.DisplayName, acc.DeliveryStore.GetDefaultFolder(6)))
                        except Exception:
                            pass
            except Exception:
                pass
            if not stores:
                stores = [("", ns.GetDefaultFolder(6))]
            if len(stores) > 1 and accounts:
                names = [s[0] for s in stores]
                choice = simpledialog.askstring(
                    "Outlook-Abgleich",
                    "Postfach wählen:\n" + "\n".join(names), parent=self)
                if choice:
                    stores = [s for s in stores if s[0] == choice.strip().lower()] or stores
            items = []
            for _name, inbox in stores:
                for m in inbox.Items:
                    items.append(m)
            pb["maximum"] = max(len(items), 1)
            def _rt(m):
                try:
                    return m.ReceivedTime.timestamp()
                except Exception:
                    return 0.0
            items.sort(key=_rt, reverse=True)
            pb["value"] = len(items)
            prog_var.set(f"{len(items)} Mails gelesen – bereite Vorschau vor …")
            prog.update()
        except Exception as exc:
            try:
                prog.destroy()
            except Exception:
                pass
            messagebox.showerror("Outlook-Abgleich", f"Postfach kann nicht gelesen werden:\n{exc}")
            return

        ai = {h: i for i, h in enumerate(self.anfragen_headers)}
        existing_keys = set()
        for a in self.anfragen_rows:
            em = a[ai["E-Mail"]] if "E-Mail" in ai and ai["E-Mail"] < len(a) else ""
            bet = a[ai["Betreff"]] if "Betreff" in ai and ai["Betreff"] < len(a) else ""
            existing_keys.add((em.strip().lower(), bet.strip().lower()))
        seen, last_sync = self._load_seen()
        max_rt = max((_rt(m) for m in items), default=0.0)
        contact_by_email = {}
        ei = self.headers.index("E-Mail") if "E-Mail" in self.headers else -1
        ni = [self.headers.index(n) for n in ("Vorname", "Nachname") if n in self.headers]
        for r in self.rows:
            if ei >= 0 and ei < len(r) and r[ei].strip():
                for em in r[ei].split(";"):
                    contact_by_email[em.strip().lower()] = " ".join(
                        r[i] for i in ni if i < len(r) and r[i])

        candidates = []
        for mi, m in enumerate(items, 1):
            try:
                prog_var.set(f"Mail {mi} von {len(items)} wird geprüft …")
                pb["value"] = mi
                prog.update()
                if m.SenderEmailType == "EX":
                    email = m.Sender.GetExchangeUser().PrimarySmtpAddress
                else:
                    email = m.SenderEmailAddress
                email = (email or "").strip().lower()
                bet = (m.Subject or "").strip()
                if (email, bet) in existing_keys or (email, bet) in seen:
                    continue
                if last_sync is not None and _rt(m) <= last_sync.timestamp():
                    continue  # inkrementell: nur Mails seit letztem Abgleich
                body = (m.Body or "").strip().replace("\r\n", " ").replace("\n", " ")
                try:
                    entry_id = m.EntryID
                except Exception:
                    entry_id = ""
                try:
                    datum = m.ReceivedTime.strftime("%d.%m.%Y %H:%M")
                except Exception:
                    datum = ""
                candidates.append({
                    "email": email, "betreff": bet, "body": body,
                    "datum": datum,
                    "entry_id": entry_id,
                    "absender": (m.SenderName or ""),
                    "kontakt": contact_by_email.get(email, ""),
                })
            except Exception:
                continue
        prog.update()
        prog.destroy()
        prog = None
        if not candidates:
            messagebox.showinfo("Outlook-Abgleich", "Keine neuen Mails gefunden (alle bereits erfasst).")
            return

        dlg = tk.Toplevel(self)
        dlg.title(f"Outlook-Abgleich: {len(candidates)} neue Mails")
        dlg.geometry("760x520")
        dlg.transient(self)
        dlg.grab_set()
        ttk.Label(dlg, text="Neue Mails im Posteingang – anzuhängende Anfragen auswählen:",
                  wraplength=700).pack(anchor=tk.W, padx=12, pady=(10, 4))
        frame = ttk.Frame(dlg)
        frame.pack(fill=tk.BOTH, expand=True, padx=12)
        canvas = tk.Canvas(frame, highlightthickness=0)
        sb = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor=tk.NW)
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        checks = []
        btn_var = tk.StringVar()
        def update_btn() -> None:
            n = sum(1 for v, _ in checks if v.get())
            btn_var.set(f"{n} von {len(candidates)} ausgewählten Mails als Anfragen übernehmen")
        for c in candidates:
            v = tk.BooleanVar(value=False)
            v.trace_add("write", lambda *a: update_btn())
            checks.append((v, c))
            ttk.Checkbutton(inner, variable=v,
                            text=f"{c['datum']}  {c['absender']} <{c['email']}>: {c['betreff']}"
                                 + (f"  → Kontakt: {c['kontakt']}" if c['kontakt'] else "  (kein Kontakt-Match → neuer Datensatz)")
                            ).pack(anchor=tk.W, pady=1)
        update_btn()

        def mark_seen() -> None:
            from datetime import datetime
            self._save_seen({(c["email"], c["betreff"]) for _, c in checks},
                            last_sync=datetime.fromtimestamp(max_rt) if max_rt else None)

        def on_dlg_close() -> None:
            mark_seen()
            dlg.destroy()

        def do_sync() -> None:
            n = 0
            new_contacts = 0
            nums = []
            for a in self.anfragen_rows:
                try:
                    nums.append(int(str(a[ai["Nr."]]).strip()))
                except (ValueError, IndexError):
                    pass
            next_nr = max(nums) + 1 if nums else 1
            for v, c in checks:
                if not v.get():
                    continue
                kontakt = c["kontakt"]
                if not kontakt:
                    # unbekannter Absender: neuen Kontakt anlegen, Mailtext nach Telefon/Adresse durchsuchen
                    parts = c["absender"].split()
                    vor = parts[0] if parts else ""
                    nach = " ".join(parts[1:]) if len(parts) > 1 else ""
                    kontakt = " ".join(x for x in [vor, nach] if x)
                    new_row = [""] * len(self.headers)
                    def cput(name, val):
                        if name in self.headers:
                            new_row[self.headers.index(name)] = val
                    cput("Vorname", vor)
                    cput("Nachname", nach)
                    cput("E-Mail", c["email"])
                    cput("Kategorie", "B")
                    unverified = set()
                    phone = crm_core.extract_phone(c["body"])
                    if phone:
                        cput("Telefon", phone)
                        unverified.add("Telefon")
                    addr = crm_core.extract_address(c["body"])
                    if addr["plz"]:
                        if addr["straße"]:
                            cput("Straße & Nr.", addr["straße"])
                            unverified.add("Straße & Nr.")
                        cput("PLZ", addr["plz"])
                        cput("Ort", addr["ort"])
                        unverified |= {"PLZ", "Ort"}
                    self.rows.append(new_row)
                    self.unverified[len(self.rows) - 1] = unverified
                    new_contacts += 1
                row = [""] * len(self.anfragen_headers)
                def put(name, val):
                    if name in ai:
                        row[ai[name]] = val
                put("Nr.", str(next_nr)); next_nr += 1
                put("Absender", c["absender"])
                put("E-Mail", c["email"])
                put("Zugeordneter Kontakt", kontakt)
                put("Betreff", c["betreff"])
                put("Textauszug (Anfang, gekürzt)", c["body"][:300])
                put("Datum", c["datum"])
                put("Outlook-Link (EntryID)", c["entry_id"])
                if "Anfragetext (voll)" in ai:
                    row[ai["Anfragetext (voll)"]] = c["body"]  # voller Mailtext, keine Kürzung
                self.anfragen_rows.append(row)
                n += 1
            self.dirty = True
            mark_seen()
            dlg.destroy()
            self.apply_filter()
            self._set_status(f"Outlook-Abgleich: {n} Anfragen übernommen, {new_contacts} neue Kontakte (noch nicht gespeichert – Strg+S).")
            messagebox.showinfo("Outlook-Abgleich",
                                f"{n} Mails als Anfragen übernommen, {new_contacts} neue Kontakte angelegt.\nMit Strg+S speichern.")

        ttk.Button(dlg, textvariable=btn_var, command=do_sync).pack(pady=8)
        dlg.protocol("WM_DELETE_WINDOW", on_dlg_close)

    # ---------------------------------------------------------- Import
    def on_import(self) -> None:
        if not self.headers:
            messagebox.showinfo("Import", "Bitte zuerst die CRM-Datei laden.")
            return
        path = filedialog.askopenfilename(
            title="Kontaktdaten importieren (Excel)",
            filetypes=[("Excel-Dateien", "*.xlsx"), ("Alle Dateien", "*.*")])
        if not path:
            return
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True)
        sheets = list(wb.sheetnames)
        wb.close()
        sheet = sheets[0]
        if len(sheets) > 1:
            sheet = simpledialog.askstring(
                "Blatt wählen", "Blatt in der Import-Datei:\n" + ", ".join(sheets), parent=self) or sheets[0]
            if sheet not in sheets:
                messagebox.showerror("Import", f"Blatt '{sheet}' nicht vorhanden.")
                return
        try:
            data = crm_core.load_sheet(path, sheet)
        except Exception as exc:
            messagebox.showerror("Import", f"Import-Datei kann nicht gelesen werden:\n{exc}")
            return
        src_headers = data["headers"]
        src_rows = data["rows"]
        if not src_rows:
            messagebox.showinfo("Import", "Keine Datenzeilen in der Import-Datei gefunden.")
            return

        dlg = tk.Toplevel(self)
        dlg.title("Spalten zuordnen")
        dlg.geometry("640x520")
        dlg.transient(self)
        dlg.grab_set()
        ttk.Label(dlg, text=f"Ordne jeder Spalte der CRM-Tabelle eine Spalte aus „{sheet}“ zu.",
                  wraplength=600).pack(anchor=tk.W, padx=12, pady=(10, 4))
        frame = ttk.Frame(dlg)
        frame.pack(fill=tk.BOTH, expand=True, padx=12)
        canvas = tk.Canvas(frame, highlightthickness=0)
        sb = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor=tk.NW)
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        map_vars: dict[int, tk.StringVar] = {}
        for i, h in enumerate(self.headers):
            ttk.Label(inner, text=h, width=34, anchor=tk.W).grid(row=i, column=0, sticky=tk.W, pady=1)
            var = tk.StringVar(value=h if h in src_headers else "– nicht importieren –")
            combo = ttk.Combobox(inner, textvariable=var, state="readonly", width=40,
                                 values=["– nicht importieren –"] + src_headers)
            combo.grid(row=i, column=1, sticky=tk.EW, pady=1, padx=6)
            map_vars[i] = var
        skip_dup = tk.BooleanVar(value=True)
        ttk.Checkbutton(dlg, text="Duplikate anhand der E-Mail-Adresse überspringen",
                        variable=skip_dup).pack(anchor=tk.W, padx=12, pady=4)

        def do_import() -> None:
            mapping = {}
            for i, var in map_vars.items():
                v = var.get()
                if v != "– nicht importieren –" and v in src_headers:
                    mapping[i] = src_headers.index(v)
            if not mapping:
                messagebox.showwarning("Import", "Mindestens eine Spalte zuordnen.")
                return
            email_src = None
            email_dst = self.headers.index("E-Mail") if "E-Mail" in self.headers else None
            if email_dst is not None and email_dst in mapping:
                email_src = mapping[email_dst]
            existing = {r[email_dst].strip().lower() for r in self.rows
                        if email_dst is not None and email_dst < len(r) and r[email_dst].strip()}
            added = skipped = 0
            for srow in src_rows:
                if skip_dup.get() and email_src is not None and email_src < len(srow):
                    em = srow[email_src].strip().lower()
                    if em and em in existing:
                        skipped += 1
                        continue
                new_row = [""] * len(self.headers)
                for dst, src in mapping.items():
                    new_row[dst] = srow[src] if src < len(srow) else ""
                self.rows.append(new_row)
                if email_dst is not None and new_row[email_dst].strip():
                    existing.add(new_row[email_dst].strip().lower())
                added += 1
            self.dirty = True
            dlg.destroy()
            self._rebuild_filter_combos()
            self.apply_filter()
            messagebox.showinfo("Import", f"{added} Datensätze importiert, {skipped} Duplikate übersprungen.\nMit Strg+S speichern.")
            self._set_status(f"Import: {added} übernommen, {skipped} Duplikate übersprungen (noch nicht gespeichert).")

        ttk.Button(dlg, text="Importieren", command=do_import).pack(pady=8)

    # ---------------------------------------------------------- Export
    def on_export_csv(self) -> None:
        if not self.rows:
            messagebox.showinfo("CSV-Export", "Keine Daten zum Exportieren.")
            return
        selected = sorted(self.selected)
        dlg = tk.Toplevel(self)
        dlg.title("CSV-Export (Serienmails/-briefe)")
        dlg.geometry("560x520")
        dlg.transient(self)
        dlg.grab_set()

        ttk.Label(dlg, text="Empfänger:").pack(anchor=tk.W, padx=10, pady=(10, 2))
        scope = tk.StringVar(value="filtered")
        ttk.Radiobutton(dlg, text=f"Alle gefilterten ({len(self.filtered)})",
                        variable=scope, value="filtered").pack(anchor=tk.W, padx=20)
        ttk.Radiobutton(dlg, text=f"Nur markierte ({len(selected)})",
                        variable=scope, value="selected").pack(anchor=tk.W, padx=20)
        ttk.Radiobutton(dlg, text=f"Alle ({len(self.rows)})",
                        variable=scope, value="all").pack(anchor=tk.W, padx=20)

        ttk.Label(dlg, text="Zu exportierende Felder:").pack(anchor=tk.W, padx=10, pady=(10, 2))
        frame = ttk.Frame(dlg)
        frame.pack(fill=tk.BOTH, expand=True, padx=10)
        canvas = tk.Canvas(frame, highlightthickness=0)
        sb = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor=tk.NW)
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        col_vars = []
        for h in self.headers:
            v = tk.BooleanVar(value=True)
            col_vars.append(v)
            ttk.Checkbutton(inner, text=h, variable=v).pack(anchor=tk.W)

        opt = ttk.Frame(dlg)
        opt.pack(fill=tk.X, padx=10, pady=6)
        ttk.Label(opt, text="Trennzeichen:").pack(side=tk.LEFT)
        delim = tk.StringVar(value=";")
        ttk.Radiobutton(opt, text="; (Semikolon)", variable=delim, value=";").pack(side=tk.LEFT, padx=4)
        ttk.Radiobutton(opt, text=", (Komma)", variable=delim, value=",").pack(side=tk.LEFT, padx=4)
        bom = tk.BooleanVar(value=True)
        ttk.Checkbutton(dlg, text="UTF-8-BOM (Umlaute in Word/Excel korrekt)",
                        variable=bom).pack(anchor=tk.W, padx=10)

        def do_export() -> None:
            cols = [i for i, v in enumerate(col_vars) if v.get()]
            if not cols:
                messagebox.showwarning("CSV-Export", "Mindestens ein Feld auswählen.")
                return
            s = scope.get()
            if s == "selected" and not selected:
                messagebox.showwarning("CSV-Export", "Keine Zeilen markiert.")
                return
            idxs = selected if s == "selected" else (self.filtered if s == "filtered" else list(range(len(self.rows))))
            path = filedialog.asksaveasfilename(
                title="CSV exportieren", defaultextension=".csv",
                initialfile="serienbrief.csv",
                filetypes=[("CSV-Dateien", "*.csv"), ("Alle Dateien", "*.*")])
            if not path:
                return
            rows = [self.rows[i] for i in idxs]
            n = crm_core.export_csv(path, self.headers, rows, columns=cols,
                                    delimiter=delim.get(), bom=bom.get())
            dlg.destroy()
            messagebox.showinfo("CSV-Export", f"{n} Datensaetze exportiert nach:\n{path}")

        ttk.Button(dlg, text="CSV-Datei erzeugen", command=do_export).pack(pady=8)

    # ---------------------------------------------------------- misc
    def _set_status(self, text: str) -> None:
        self.status.config(text=text)


def main() -> None:
    CrmApp().mainloop()


if __name__ == "__main__":
    main()
