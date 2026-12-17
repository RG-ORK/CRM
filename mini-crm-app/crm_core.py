"""Kernlogik der Mini-CRM-App: Laden/Speichern der XLSX-Datei und CSV-Export.

Dieses Modul enthaelt bewusst keine GUI-Abhaengigkeiten, damit es auch
unabhaengig vom Tkinter-Fenster getestet werden kann.
"""

from __future__ import annotations

import csv
import os
from typing import Dict, List, Optional, Sequence

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

DEFAULT_SHEET = "Kontakte"
HEADER_HINTS = ("name", "e-mail", "mail", "medium", "telefon", "adresse", "status",
                "firma", "organisation", "titel", "vorname", "nachname", "anrede")


def find_header_row(ws, max_scan: int = 30) -> int:
    """Findet die Kopfzeile: erste Zeile mit mind. zwei Header-Hinweisen (Teilstring, case-insensitive).

    Fallback: erste Zeile mit mind. drei belegten Zellen.
    """
    fallback = None
    for row in ws.iter_rows(min_row=1, max_row=min(max_scan, ws.max_row)):
        values = [str(c.value).strip().lower() if c.value is not None else "" for c in row]
        nonempty = sum(1 for v in values if v)
        hits = sum(1 for hint in HEADER_HINTS if any(hint in v for v in values))
        if hits >= 2:
            return row[0].row
        if fallback is None and nonempty >= 3:
            fallback = row[0].row
    if fallback is not None:
        return fallback
    raise ValueError("Keine Kopfzeile gefunden (erwartet z. B. Spalten 'Name' und 'E-Mail').")


def load_sheet(path: str, sheet: str = DEFAULT_SHEET) -> Dict:
    """Laedt ein Blatt der CRM-Datei. Rueckgabe: {headers, rows, header_row, sheet}."""
    wb = load_workbook(path, data_only=True)
    if sheet not in wb.sheetnames:
        wb.close()
        raise ValueError(f"Blatt '{sheet}' nicht gefunden. Vorhanden: {', '.join(wb.sheetnames)}")
    ws = wb[sheet]
    header_row = find_header_row(ws)
    # Auf tatsaechlich belegte Spalten begrenzen (Header oder Datenzellen)
    first_col, last_col = None, 1
    for r in range(header_row, ws.max_row + 1):
        for c in ws[r]:
            if c.value is not None and str(c.value).strip() != "":
                if first_col is None or c.column < first_col:
                    first_col = c.column
                last_col = max(last_col, c.column)
    if first_col is None:
        first_col = 1
    headers = [
        str(ws.cell(row=header_row, column=col).value).strip()
        if ws.cell(row=header_row, column=col).value is not None
        else f"Spalte {get_column_letter(col)}"
        for col in range(first_col, last_col + 1)
    ]
    rows: List[List[str]] = []
    for r in range(header_row + 1, ws.max_row + 1):
        values = []
        empty = True
        for col in range(first_col, last_col + 1):
            v = ws.cell(row=r, column=col).value
            if v is not None and str(v).strip() != "":
                empty = False
            values.append("" if v is None else str(v))
        if not empty:
            rows.append(values)
    wb.close()
    return {"headers": headers, "rows": rows, "header_row": header_row, "sheet": sheet}


def save_sheet(path: str, sheet: str, headers: Sequence[str], rows: Sequence[Sequence[str]],
               header_row: int = 1, title: Optional[str] = None) -> None:
    """Schreibt Kopfzeile und Daten in ein Blatt (legt die Datei ggf. neu an)."""
    if os.path.exists(path):
        wb = load_workbook(path)
        if sheet in wb.sheetnames:
            del wb[sheet]
        ws = wb.create_sheet(sheet)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = sheet
    start = header_row if header_row > 1 else 1
    if title and start > 1:
        ws.cell(row=1, column=1, value=title)
    for col, h in enumerate(headers, start=1):
        ws.cell(row=start, column=col, value=h)
    for r, row in enumerate(rows, start=start + 1):
        for col, v in enumerate(row, start=1):
            if v != "":
                ws.cell(row=r, column=col, value=v)
    for col, h in enumerate(headers, start=1):
        ws.column_dimensions[get_column_letter(col)].width = max(12, min(50, len(str(h)) + 4))
    wb.save(path)
    wb.close()


DEFAULT_FIELD_CONFIG = {
    "Anrede": {"type": "dropdown", "values": ["Frau", "Herr", "Divers", "keine Anrede"]},
    "Titel": {"type": "text", "values": []},
    "Kategorie": {"type": "dropdown", "values": ["A", "B"]},
    "Gattung": {"type": "dropdown", "values": ["Print", "Radio", "TV/Film", "Online/Games", "Podcast",
                                                 "Medien-Event", "Medienhaus", "Creator", "CSR/Wirtschaft",
                                                 "Sport", "Politik", "Bildung/Wissenschaft", "Kultur",
                                                 "Netzwerk", "Fachverband", "Fachmedium", "Fachstelle",
                                                 "Dienstleister", "Agentur", "Messe", "Verein"]},
    "Status": {"type": "dropdown", "values": ["aktiv", "einmalig", "prüfen"]},
    "Kontaktweg": {"type": "dropdown", "values": ["direkt", "interne Weiterleitung", "zitiert"]},
    "Telefon": {"type": "phone", "values": []},
    "Mobil": {"type": "phone", "values": []},
    "E-Mail": {"type": "email", "values": []},
}

FIELD_CONFIG_FILE = "feldconfig.json"


import re

_PHONE_HINT = re.compile(r"(?:Tel\.?|Telefon|Mobil|Mobile|Fon|Fax)[.:\s]*([+0-9][0-9\s\-()/\.]{5,20})", re.IGNORECASE)
_PHONE_GENERIC = re.compile(r"(?<![\w])([+]49|0)[0-9][0-9\s\-()/\.]{6,20}")
_PLZ_ORT = re.compile(r"(?m)^\s*(\d{5})\s+([A-ZÄÖÜ][A-Za-zÄÖÜäöüß\-\. ]{1,40})\s*$")
_STREET = re.compile(r"(?m)^\s*([A-ZÄÖÜ][A-Za-zÄÖÜäöüß\-\. ]{2,40}\s+\d{1,4}[a-zA-Z]?)\s*$")


def extract_phone(text: str) -> str:
    """Erkennt eine Telefonnummer im Mailtext (bevorzugt mit Tel./Mobil-Hinweis)."""
    m = _PHONE_HINT.search(text)
    if m:
        return m.group(1).strip()
    m = _PHONE_GENERIC.search(text)
    return m.group(0).strip() if m else ""


def extract_address(text: str) -> dict:
    """Erkennt PLZ/Ort (und ggf. Straße) im Mailtext. Nur wenn PLZ+Ort sicher gefunden."""
    out = {"straße": "", "plz": "", "ort": ""}
    m = _PLZ_ORT.search(text)
    if not m:
        return out
    out["plz"], out["ort"] = m.group(1), m.group(2).strip()
    s = _STREET.search(text)
    if s:
        out["straße"] = s.group(1).strip()
    return out


def parse_date(s: str):
    """Parst dd.mm.yyyy / yyyy-mm-dd / dd.mm.yy zu einem date (oder None)."""
    from datetime import date, datetime
    s = (s or "").strip()
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d.%m.%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def load_field_config(path: str) -> dict:
    """Laedt die Feld-Konfiguration; unbekannte Felder bekommen den Default."""
    import json
    cfg = {k: dict(v) for k, v in DEFAULT_FIELD_CONFIG.items()}
    try:
        with open(path, encoding="utf-8") as f:
            user = json.load(f)
        for k, v in user.items():
            cfg[k] = {"type": v.get("type", "text"), "values": list(v.get("values", []))}
    except (OSError, ValueError):
        pass
    return cfg


def save_field_config(path: str, cfg: dict) -> None:
    import json
    with open(path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def export_csv(path: str, headers: Sequence[str], rows: Sequence[Sequence[str]],
               columns: Optional[Sequence[int]] = None,
               delimiter: str = ";", bom: bool = True) -> int:
    """Exportiert ausgewaehlte Spalten/Zeilen als CSV fuer Serienmails/-briefe.

    columns: Indizes (0-basiert) der zu exportierenden Spalten; None = alle.
    Rueckgabe: Anzahl der geschriebenen Datensaetze.
    """
    cols = list(columns) if columns is not None else list(range(len(headers)))
    encoding = "utf-8-sig" if bom else "utf-8"
    with open(path, "w", newline="", encoding=encoding) as f:
        writer = csv.writer(f, delimiter=delimiter, quoting=csv.QUOTE_MINIMAL)
        writer.writerow([headers[i] for i in cols])
        count = 0
        for row in rows:
            writer.writerow([row[i] if i < len(row) else "" for i in cols])
            count += 1
    return count
