#!/usr/bin/env python3
"""Mini-CRM-App fuer Windows (Tkinter + openpyxl).

Aufgaben:
- CRM-XLSX-Datei laden und bearbeiten (Blatt "Kontakte" bzw. "Anfragen")
- Zeilen hinzufuegen/loeschen, Zellen bearbeiten
- Zusaetzliche Felder (Spalten) ergaenzen
- Ausgewaehlte/gefilterte Datensaetze als CSV exportieren (Serienmails/-briefe)

Start unter Windows: Doppelklick auf start.bat oder
    python crm_app.py
Voraussetzung: Python 3.10+ mit `pip install openpyxl`.
"""

from __future__ import annotations

import os
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

import crm_core

APP_TITLE = "Mini-CRM (Off Road Kids)"


class CrmApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1200x640")
        self.minsize(900, 480)

        self.file_path: str | None = None
        self.sheet_names: list[str] = []
        self.headers: list[str] = []
        self.rows: list[list[str]] = []          # alle Datenzeilen
        self.filtered: list[int] = []            # Indizes sichtbarer Zeilen
        self.header_row = 1
        self.dirty = False

        self._build_widgets()
        self._bind_shortcuts()

    # ---------------------------------------------------------- Aufbau
    def _build_widgets(self) -> None:
        top = ttk.Frame(self, padding=6)
        top.pack(side=tk.TOP, fill=tk.X)

        ttk.Button(top, text="Datei oeffnen...", command=self.on_open).pack(side=tk.LEFT)
        ttk.Button(top, text="Speichern", command=self.on_save).pack(side=tk.LEFT, padx=(4, 0))
        ttk.Button(top, text="Speichern unter...", command=self.on_save_as).pack(side=tk.LEFT, padx=(4, 0))
        ttk.Separator(top, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=8)
        ttk.Label(top, text="Blatt:").pack(side=tk.LEFT)
        self.sheet_var = tk.StringVar()
        self.sheet_box = ttk.Combobox(top, textvariable=self.sheet_var, state="readonly", width=14)
        self.sheet_box.pack(side=tk.LEFT, padx=(4, 8))
        self.sheet_box.bind("<<ComboboxSelected>>", lambda e: self.on_sheet_change())

        ttk.Label(top, text="Suche:").pack(side=tk.LEFT)
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *a: self.apply_filter())
        ttk.Entry(top, textvariable=self.search_var, width=28).pack(side=tk.LEFT, padx=(4, 8))
        ttk.Button(top, text="Filter zuruecksetzen", command=self.on_reset_filter).pack(side=tk.LEFT)

        mid = ttk.Frame(self, padding=(6, 0, 6, 0))
        mid.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(mid, show="headings", selectmode="extended")
        vsb = ttk.Scrollbar(mid, orient=tk.VERTICAL, command=self.tree.yview)
        hsb = ttk.Scrollbar(mid, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        mid.rowconfigure(0, weight=1)
        mid.columnconfigure(0, weight=1)
        self.tree.bind("<Double-1>", self.on_double_click)

        bottom = ttk.Frame(self, padding=6)
        bottom.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Button(bottom, text="Zeile hinzufuegen", command=self.on_add_row).pack(side=tk.LEFT)
        ttk.Button(bottom, text="Zeile loeschen", command=self.on_delete_row).pack(side=tk.LEFT, padx=4)
        ttk.Separator(bottom, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=8)
        ttk.Button(bottom, text="Feld hinzufuegen...", command=self.on_add_column).pack(side=tk.LEFT)
        ttk.Button(bottom, text="Feld entfernen", command=self.on_remove_column).pack(side=tk.LEFT, padx=4)
        ttk.Separator(bottom, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=8)
        ttk.Button(bottom, text="CSV-Export...", command=self.on_export_csv).pack(side=tk.LEFT)
        self.status = ttk.Label(bottom, text="Keine Datei geladen.", anchor=tk.E)
        self.status.pack(side=tk.RIGHT)

    def _bind_shortcuts(self) -> None:
        self.bind("<Control-s>", lambda e: self.on_save())
        self.bind("<Control-o>", lambda e: self.on_open())
        self.bind("<Delete>", lambda e: self.on_delete_row())

    # ---------------------------------------------------------- Datei
    def on_open(self) -> None:
        path = filedialog.askopenfilename(
            title="CRM-Datei oeffnen",
            filetypes=[("Excel-Dateien", "*.xlsx"), ("Alle Dateien", "*.*")],
        )
        if not path:
            return
        try:
            from openpyxl import load_workbook
            wb = load_workbook(path, read_only=True)
            self.sheet_names = list(wb.sheetnames)
            wb.close()
        except Exception as exc:
            messagebox.showerror("Fehler", f"Datei kann nicht gelesen werden:\n{exc}")
            return
        self.file_path = path
        self.sheet_box["values"] = self.sheet_names
        sheet = "Kontakte" if "Kontakte" in self.sheet_names else self.sheet_names[0]
        self.sheet_var.set(sheet)
        self.load_sheet(sheet)

    def on_save(self) -> None:
        if not self.file_path:
            self.on_save_as()
            return
        self._write_backup()
        crm_core.save_sheet(self.file_path, self.sheet_var.get(), self.headers, self.rows,
                            header_row=self.header_row,
                            title="Mini-CRM" if self.header_row > 1 else None)
        self.dirty = False
        self._set_status(f"Gespeichert: {self.file_path}")

    def on_save_as(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Speichern unter",
            defaultextension=".xlsx",
            initialfile=os.path.basename(self.file_path or "crm.xlsx"),
            filetypes=[("Excel-Dateien", "*.xlsx")],
        )
        if not path:
            return
        self.file_path = path
        self.on_save()

    def _write_backup(self) -> None:
        if self.file_path and os.path.exists(self.file_path):
            import shutil
            bak = self.file_path + ".bak"
            try:
                shutil.copy2(self.file_path, bak)
            except OSError:
                pass

    # ---------------------------------------------------------- Blatt
    def load_sheet(self, sheet: str) -> None:
        if not self.file_path:
            return
        try:
            data = crm_core.load_sheet(self.file_path, sheet)
        except Exception as exc:
            messagebox.showerror("Fehler", str(exc))
            return
        self.headers = data["headers"]
        self.rows = data["rows"]
        self.header_row = data["header_row"]
        self.dirty = False
        self.search_var.set("")
        self.apply_filter()
        self._set_status(f"{len(self.rows)} Datensaetze geladen ({sheet}). Doppelklick zum Bearbeiten.")

    def on_sheet_change(self) -> None:
        if self.dirty and not messagebox.askyesno(
                "Aenderungen verwerfen?", "Ungespeicherte Aenderungen gehen verloren. Trotzdem wechseln?"):
            return
        self.load_sheet(self.sheet_var.get())

    # ---------------------------------------------------------- Anzeige
    def apply_filter(self) -> None:
        term = self.search_var.get().strip().lower()
        if not term:
            self.filtered = list(range(len(self.rows)))
        else:
            self.filtered = [
                i for i, row in enumerate(self.rows)
                if any(term in cell.lower() for cell in row)
            ]
        self.refresh_tree()

    def refresh_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        for c in self.tree["columns"]:
            self.tree.heading(c, text="")
        cols = [f"c{i}" for i in range(len(self.headers))]
        self.tree["columns"] = cols
        for i, h in enumerate(self.headers):
            self.tree.heading(f"c{i}", text=h)
            self.tree.column(f"c{i}", width=max(90, min(320, len(h) * 9)), stretch=True)
        for idx in self.filtered:
            self.tree.insert("", tk.END, iid=str(idx), values=self.rows[idx])

    # ---------------------------------------------------------- Bearbeiten
    def on_double_click(self, event) -> None:
        region = self.tree.identify("region", event.x, event.y)
        if region != "cell":
            return
        col_id = self.tree.identify_column(event.x)
        row_id = self.tree.identify_row(event.y)
        if not row_id or not col_id:
            return
        col_index = int(col_id[1:]) - 1
        bbox = self.tree.bbox(row_id, col_id)
        if not bbox:
            return
        x, y, w, h = bbox
        value = self.rows[int(row_id)][col_index]
        editor = ttk.Entry(self.tree)
        editor.place(x=x, y=y, width=w, height=h)
        editor.insert(0, value)
        editor.select_range(0, tk.END)
        editor.focus_set()

        def commit(_event=None) -> None:
            self.rows[int(row_id)][col_index] = editor.get()
            editor.destroy()
            self.dirty = True
            self.refresh_tree()

        editor.bind("<Return>", commit)
        editor.bind("<FocusOut>", commit)

    def on_add_row(self) -> None:
        self.rows.append([""] * len(self.headers))
        self.dirty = True
        self.apply_filter()
        self.tree.see(self.tree.get_children()[-1])

    def on_delete_row(self) -> None:
        selected = self.tree.selection()
        if not selected:
            messagebox.showinfo("Zeile loeschen", "Bitte zuerst Zeilen in der Tabelle markieren.")
            return
        if not messagebox.askyesno("Zeile loeschen", f"{len(selected)} markierte Zeile(n) wirklich loeschen?"):
            return
        for iid in selected:
            del self.rows[int(iid)]
        self.dirty = True
        self.apply_filter()

    def on_add_column(self) -> None:
        name = simpledialog.askstring("Feld hinzufuegen", "Name des neuen Feldes:", parent=self)
        if not name or not name.strip():
            return
        name = name.strip()
        if name in self.headers:
            messagebox.showwarning("Feld existiert", f"Ein Feld namens '{name}' gibt es bereits.")
            return
        self.headers.append(name)
        for row in self.rows:
            row.append("")
        self.dirty = True
        self.refresh_tree()

    def on_remove_column(self) -> None:
        col = simpledialog.askstring(
            "Feld entfernen",
            "Name des zu entfernenden Feldes:\n(vorhanden: " + ", ".join(self.headers) + ")",
            parent=self)
        if not col or col.strip() not in self.headers:
            return
        idx = self.headers.index(col.strip())
        if not messagebox.askyesno("Feld entfernen", f"Feld '{col.strip()}' inkl. aller Inhalte entfernen?"):
            return
        del self.headers[idx]
        for row in self.rows:
            if idx < len(row):
                del row[idx]
        self.dirty = True
        self.refresh_tree()

    # ---------------------------------------------------------- Export
    def on_export_csv(self) -> None:
        if not self.rows:
            messagebox.showinfo("CSV-Export", "Keine Daten zum Exportieren.")
            return
        selected = [int(iid) for iid in self.tree.selection()]
        use_rows = selected if selected else self.filtered
        if not use_rows:
            messagebox.showinfo("CSV-Export", "Keine Zeilen sichtbar (Filter?).")
            return

        dlg = tk.Toplevel(self)
        dlg.title("CSV-Export (Serienmails/-briefe)")
        dlg.geometry("560x480")
        dlg.transient(self)
        dlg.grab_set()

        ttk.Label(dlg, text=f"{len(use_rows)} Datensaetze ausgewaehlt "
                           f"({'markierte' if selected else 'alle sichtbaren'} Zeilen).").pack(anchor=tk.W, padx=10, pady=(10, 4))
        ttk.Label(dlg, text="Zu exportierende Felder (Haken setzen):").pack(anchor=tk.W, padx=10)
        frame = ttk.Frame(dlg)
        frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=4)
        vars_ = []
        canvas = tk.Canvas(frame, highlightthickness=0)
        sb = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor=tk.NW)
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        for i, h in enumerate(self.headers):
            v = tk.BooleanVar(value=True)
            vars_.append(v)
            ttk.Checkbutton(inner, text=h, variable=v).pack(anchor=tk.W)

        opt = ttk.Frame(dlg)
        opt.pack(fill=tk.X, padx=10, pady=6)
        ttk.Label(opt, text="Trennzeichen:").pack(side=tk.LEFT)
        delim_var = tk.StringVar(value=";")
        ttk.Radiobutton(opt, text="; (Semikolon, deutsches Word/Excel)", variable=delim_var, value=";").pack(side=tk.LEFT, padx=4)
        ttk.Radiobutton(opt, text=", (Komma)", variable=delim_var, value=",").pack(side=tk.LEFT, padx=4)
        bom_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(dlg, text="UTF-8-BOM (damit Umlaute in Word/Excel korrekt sind)", variable=bom_var).pack(anchor=tk.W, padx=10)

        def do_export() -> None:
            cols = [i for i, v in enumerate(vars_) if v.get()]
            if not cols:
                messagebox.showwarning("CSV-Export", "Mindestens ein Feld auswaehlen.")
                return
            path = filedialog.asksaveasfilename(
                title="CSV exportieren",
                defaultextension=".csv",
                initialfile="serienbrief.csv",
                filetypes=[("CSV-Dateien", "*.csv"), ("Alle Dateien", "*.*")],
            )
            if not path:
                return
            rows = [self.rows[i] for i in use_rows]
            n = crm_core.export_csv(path, self.headers, rows, columns=cols,
                                    delimiter=delim_var.get(), bom=bom_var.get())
            dlg.destroy()
            messagebox.showinfo("CSV-Export", f"{n} Datensaetze exportiert nach:\n{path}")
            self._set_status(f"CSV exportiert: {path} ({n} Zeilen)")

        ttk.Button(dlg, text="CSV-Datei erzeugen", command=do_export).pack(pady=8)

    # ---------------------------------------------------------- misc
    def on_reset_filter(self) -> None:
        self.search_var.set("")

    def _set_status(self, text: str) -> None:
        self.status.config(text=text)


def main() -> None:
    app = CrmApp()
    app.mainloop()


if __name__ == "__main__":
    main()
