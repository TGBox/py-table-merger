"""Prüfprotokoll zum Lemniscus-Export: listet je Eintrag auf, wo Fehler aufgetreten sind,
Werte angepasst oder Einträge nicht übernommen wurden – als Grundlage für die manuelle Prüfung.

Blatt "Prüfliste":     alles, was jemand ansehen sollte.
Blatt "Räume":         welcher Raum in Lemniscus zu welchem Therapeuten gehört.
Blatt "Parallele Termine": alle zeitgleichen/überlappenden Termine je Therapeut und was damit geschah.
Blatt "Zur Kenntnis":  planmäßige Umwandlungen (z. B. Telefonformat), normalerweise ohne Handlungsbedarf.
"""
import datetime
import os
from typing import NamedTuple, Optional

import pandas as pd

from src.patient_record import patient_record_export as pr

ERROR = "Fehler"
ADJUSTED = "Anpassung"
SKIPPED = "Nicht übernommen"

SHEET_REVIEW = "Prüfliste"
SHEET_ROOMS = "Räume"
SHEET_PARALLEL = "Parallele Termine"
SHEET_INFO = "Zur Kenntnis"
ROOM_COLUMNS = ["Raum", "Therapeut", "Anzahl Termine", "Hinweis"]
PARALLEL_COLUMNS = [
    "Gruppe", "Therapeut", "Akte Nummer", "Nachname", "Vorname", "Beginn", "Ende", "Terminbezeichnung", "Abgesagt",
    "Raum des Therapeuten", "Raum im Export", "Excel-Zeile", "Lösung", "Erklärung", "Quell-ID",
]
COLUMNS = [
    "Art", "Blatt", "Excel-Zeile", "Akte Nummer", "Nachname", "Vorname", "Geburtsdatum",
    "Eintrag", "Feld", "Hinweis", "Originalwert", "Wert im Export", "Quelle", "Quell-ID",
]
# Lange Texte (Dokumentation) nur anreißen; der volle Text steht in der Quelle
MAX_VALUE_LEN = 500

LEGEND = [
    ("Art „Fehler“", "Wert fehlt, ist nicht lesbar oder verletzt eine Importregel."),
    ("Art „Anpassung“", "Der Export hat einen Wert geändert, ersetzt oder nur teilweise übernommen."),
    ("Art „Nicht übernommen“", "Der Eintrag fehlt in der Lemniscus-Datei."),
    ("Excel-Zeile", "Zeile im genannten Blatt der Lemniscus-Datei; gilt nur, solange dort nicht umsortiert wurde."),
    ("Quelle / Quell-ID", "CSV-Tabelle und Datensatz-ID, um den Eintrag im Ursprungsexport wiederzufinden."),
    ("Blatt „Räume“", "Zuordnung Raum \u2192 Therapeut, alphabetisch nach Therapeut."),
    ("Blatt „Parallele Termine“", "Lemniscus erlaubt je Raum nur einen Termin zur selben Zeit. Termine mit derselben "
                                  "Gruppe lagen beim selben Therapeuten gleichzeitig oder überschnitten sich."),
    ("Für alle Einträge fest gesetzt", "Akten-Typ „Patient“, Status „Aktiv“, Firmenkontakt „nein“, Land „DE“ "
                                       "(sobald eine Anschrift vorhanden ist)."),
    ("Generell nicht enthalten", "Dokumente/Dateien, Rechnungen und Markierungen im Körperschema."),
]


class Source(NamedTuple):
    """Herkunft eines Eintrags; (table, index) ist je Quellzeile eindeutig."""
    table: str
    index: object
    id: object
    number: Optional[int]  # Akte Nummer (None = keinem Patienten zugeordnet)
    label: Optional[str] = None  # lesbare Bezeichnung, z. B. "05.01.2026 10:20 KG"


def protocol_path(out_path: str) -> str:
    """"Export.xlsx" -> "Export_Protokoll.xlsx" (gleicher Ordner)."""
    return os.path.splitext(out_path)[0] + "_Protokoll.xlsx"


def _display(value):
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return None
    if isinstance(value, datetime.datetime):
        return f"{value:%d.%m.%Y %H:%M}" if value.hour or value.minute else f"{value:%d.%m.%Y}"
    text = str(value)
    return text if len(text) <= MAX_VALUE_LEN else text[:MAX_VALUE_LEN] + " […]"


class Protocol:
    def __init__(self):
        self._entries = []  # (info, kind, sheet, Source, field, note, old, new)
        self._rows = {}     # (Blatt, Tabelle, Index) -> Excel-Zeile
        self._sources = {}  # (Blatt, Excel-Zeile) -> Source
        self._merged = {}   # wie _rows: zusammengefasster Eintrag -> Schlüssel des verbleibenden
        self._parallel = []
        self.room_names = {}  # Raum -> Therapeut(en)
        self._room_counts = {}
        self._room_guests = {}  # Raum -> Termine, die eigentlich zu einem anderen Therapeuten gehören
        self._errors = set()  # (Blatt, Tabelle, Index, Feld) mit Art "Fehler"

    def copy(self) -> "Protocol":
        """Unabhängige Kopie, um für jede Export-Variante getrennt weiterzuschreiben."""
        other = Protocol()
        for name, value in vars(self).items():
            setattr(other, name, value.copy())
        return other

    def add(self, sheet, source, kind, field, note, old=None, new=None, info=False):
        self._entries.append((info, kind, sheet, source, field, note, _display(old), _display(new)))
        if kind == ERROR:
            self._errors.add((sheet, source.table, source.index, field))

    def set_rows(self, sheet, sources):
        """Endgültige Reihenfolge eines Blatts; Zeile 1 ist die Kopfzeile."""
        for row, source in enumerate(sources, start=2):
            self._rows[(sheet, source.table, source.index)] = row
            self._sources[(sheet, row)] = source

    def merge_row(self, sheet, source, into):
        """source ist in der Exportzeile von into aufgegangen."""
        self._merged[(sheet, source.table, source.index)] = (sheet, into.table, into.index)

    def _row_of(self, sheet, source):
        key = (sheet, source.table, source.index)
        return self._rows.get(self._merged.get(key, key))

    def set_rooms(self, names: dict, counts: dict, guests: dict):
        self.room_names, self._room_counts, self._room_guests = names, counts, guests

    def add_parallel(self, group, source, therapist, start, end, title, cancelled, own_room, room, solution, reason):
        self._parallel.append((group, source, therapist, start, end, title, cancelled, own_room, room,
                               solution, reason))

    def variant_event_count(self) -> int:
        """Exportzeilen (zusammengefasste zählen einmal), mit denen die Varianten verschieden umgehen."""
        found = set()
        for entry in self._parallel:
            source, solution = entry[1], entry[9]
            if "Nicht exportiert" in solution or "Raum eines anderen" in solution:
                key = ("Termine", source.table, source.index)
                found.add(self._merged.get(key, key))
        return len(found)

    def has_variant_solutions(self) -> bool:
        return self.variant_event_count() > 0

    def _parallel_frame(self, patients: dict) -> pd.DataFrame:
        rows = []
        for group, src, therapist, start, end, title, cancelled, own, room, solution, reason in self._parallel:
            last_name, first_name, _ = patients.get(src.number, (None, None, None))
            rows.append((group, therapist, src.number, last_name, first_name, start, end, title,
                         "Ja" if cancelled else "Nein", own, room, self._row_of("Termine", src),
                         solution, reason, src.id))
        return pd.DataFrame(rows, columns=PARALLEL_COLUMNS)

    def _room_frame(self) -> pd.DataFrame:
        rows = []
        for room in sorted(set(self.room_names) | set(self._room_counts)):
            name = self.room_names.get(room)
            hint = None if name else "Gehört keinem Therapeuten, siehe Blatt „Parallele Termine“."
            if room in self._room_guests:
                hint = f"davon {self._room_guests[room]} Termine anderer Therapeuten, siehe Blatt „Parallele Termine“."
            rows.append((room, name or "Ausweichraum", self._room_counts.get(room, 0), hint))
        return pd.DataFrame(rows, columns=ROOM_COLUMNS)

    def add_for_row(self, sheet, row, kind, field, note, old=None, new=None):
        """Wie add(), für Prüfungen auf dem fertigen Blatt."""
        self.add(sheet, self._sources[(sheet, row)], kind, field, note, old, new)

    def has_error(self, sheet, row, field) -> bool:
        source = self._sources[(sheet, row)]
        return (sheet, source.table, source.index, field) in self._errors

    def _frame(self, info: bool, patients: dict, sheet_order: list) -> pd.DataFrame:
        rows = []
        for is_info, kind, sheet, src, field, note, old, new in self._entries:
            if is_info != info:
                continue
            row = None if kind == SKIPPED else self._row_of(sheet, src)
            name = patients.get(src.number, (None, None, None))
            rows.append((kind, sheet, row, src.number, *name, src.label, field, note, old, new,
                         f"{src.table}.csv", src.id))
        # nach Akte, dann in Blatt-Reihenfolge; Einträge ohne Akte am Ende
        rows.sort(key=lambda r: (r[3] is None, r[3] or 0, sheet_order.index(r[1]), r[2] or 0))
        return pd.DataFrame(rows, columns=COLUMNS).astype({"Excel-Zeile": "Int64", "Akte Nummer": "Int64"})

    def frames(self, patients: dict, sheet_order: list) -> dict:
        """Blattname -> DataFrame. patients: Akte Nummer -> (Nachname, Vorname, Geburtsdatum)."""
        return {SHEET_REVIEW: self._frame(False, patients, sheet_order),
                SHEET_ROOMS: self._room_frame(),
                SHEET_PARALLEL: self._parallel_frame(patients),
                SHEET_INFO: self._frame(True, patients, sheet_order)}


def write_protocol(frames: dict, path: str, export_path: str, folder: str, missing: list,
                   info=()) -> None:
    notes = [("Gehört zu", os.path.basename(export_path)), *info] + LEGEND
    overview = pr.build_overview(frames, missing, os.path.basename(os.path.normpath(folder)), notes)
    pr.write_workbook(frames, overview, path)
